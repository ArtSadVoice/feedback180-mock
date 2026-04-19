"""
send_report.py — ส่ง Word report ผ่าน Email และ/หรือ Slack
Usage:
    python scripts/send_report.py                        # ส่ง report ล่าสุดใน output/
    python scripts/send_report.py output/Report.docx     # ระบุไฟล์
    python scripts/send_report.py --channel slack        # ส่งเฉพาะ Slack
    python scripts/send_report.py --channel email        # ส่งเฉพาะ Email
    python scripts/send_report.py --channel both         # ส่งทั้งคู่ (default)
"""

import sys, json, smtplib, argparse, requests
from pathlib import Path
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
from datetime import datetime

BASE_DIR   = Path(__file__).resolve().parent.parent
DIST_FILE  = BASE_DIR / "docs" / "distribution.json"
HIST_FILE  = BASE_DIR.parent / "feedback180-hub" / "run_history.json"
BUGS_DIR   = BASE_DIR.parent / "feedback180-hub" / "bugs"
OUTPUT_DIR = BASE_DIR / "output"
LOGS_DIR   = BASE_DIR / "logs"


# ── Data loaders ──────────────────────────────────────────────────────────────

def load_config():
    if not DIST_FILE.exists():
        print("❌ ไม่พบ docs/distribution.json")
        sys.exit(1)
    return json.loads(DIST_FILE.read_text(encoding="utf-8"))


def find_latest_report():
    reports = sorted(OUTPUT_DIR.glob("*.docx"), key=lambda f: f.stat().st_mtime, reverse=True)
    if not reports:
        print("❌ ไม่พบ .docx ใน output/ — รัน /report ก่อน")
        sys.exit(1)
    return reports[0]


def load_run_summary(project_id: str) -> list:
    """Playwright: ดึง run history ล่าสุด 5 รายการ"""
    try:
        hist = json.loads(HIST_FILE.read_text(encoding="utf-8"))
        runs = [r for r in hist if r.get("project_id") == project_id
                and (r.get("pass", 0) + r.get("fail", 0)) > 0]
        return sorted(runs, key=lambda r: r.get("ts", ""))[-5:]
    except Exception:
        return []


def load_tcm_summary(project_id: str) -> dict:
    """Manual: อ่านสรุปจาก logs/ba_output_*.json"""
    result = {"suites": [], "total": 0, "pass": 0, "fail": 0, "not_start": 0, "block": 0}
    try:
        logs = sorted(LOGS_DIR.glob("ba_output_*.json"), key=lambda f: f.stat().st_mtime, reverse=True)
        if not logs:
            return result
        data = json.loads(logs[0].read_text(encoding="utf-8"))
        ts_data  = data.get("ts_data", {})
        ts_order = data.get("ts_order", list(ts_data.keys()))
        for tsid in ts_order:
            ts = ts_data.get(tsid, {})
            c  = ts.get("counts", {})
            p  = c.get("pass", 0)
            f  = c.get("fail", 0)
            ns = c.get("not-start", c.get("not_start", 0))
            bl = c.get("block", 0)
            total = p + f + ns + bl
            rate  = round(p / (p + f) * 100) if (p + f) > 0 else None
            result["suites"].append({
                "id": tsid, "desc": ts.get("desc", tsid),
                "total": total, "pass": p, "fail": f,
                "not_start": ns, "block": bl, "rate": rate,
            })
            result["total"]     += total
            result["pass"]      += p
            result["fail"]      += f
            result["not_start"] += ns
            result["block"]     += bl
        return result
    except Exception:
        return result


def load_failed_tcs(project_id: str) -> list:
    """Manual: ดึง test cases ที่ fail จาก ba_output"""
    failed = []
    try:
        logs = sorted(LOGS_DIR.glob("ba_output_*.json"), key=lambda f: f.stat().st_mtime, reverse=True)
        if not logs:
            return failed
        data    = json.loads(logs[0].read_text(encoding="utf-8"))
        ts_data = data.get("ts_data", {})
        for tsid, ts in ts_data.items():
            for tc in ts.get("test_cases", []):
                if tc.get("status", "").lower() in ("fail", "failed", "f"):
                    failed.append({
                        "id":   tc.get("id", "—"),
                        "name": tc.get("name", tc.get("description", "—")),
                        "tsid": tsid,
                    })
    except Exception:
        pass
    return failed


def load_open_bugs(project_id: str) -> list:
    """ดึง open bugs จาก Hub bugs/<project_id>.json"""
    try:
        bug_file = BUGS_DIR / f"{project_id}.json"
        if not bug_file.exists():
            return []
        bugs = json.loads(bug_file.read_text(encoding="utf-8"))
        return [b for b in bugs if b.get("status", "Open") == "Open"]
    except Exception:
        return []


# ── Subject builder ──────────────────────────────────────────────────────────

def build_subject(cfg: dict, project_type: str, runs: list, tcm: dict) -> str:
    project = cfg.get("project", "Project")
    tmpl    = cfg.get("email", {}).get("subject_template",
              "[{result}] UAT Report — {project} | {date} | Pass Rate {pass_rate}%")
    if project_type == "manual-testing":
        total     = tcm["pass"] + tcm["fail"]
        pass_rate = round(tcm["pass"] / total * 100) if total else 0
        result    = "✅ PASSED" if tcm["fail"] == 0 and tcm["not_start"] == 0 else \
                    ("⚠️ PARTIAL" if tcm["not_start"] > 0 else "❌ FAILED")
    else:
        last      = runs[-1] if runs else {}
        total     = last.get("pass", 0) + last.get("fail", 0)
        pass_rate = round(last.get("pass", 0) / total * 100) if total else 0
        result    = "✅ PASSED" if last.get("rc", 1) == 0 else "❌ FAILED"
    return tmpl.format(
        result=result, project=project,
        date=datetime.now().strftime("%d %b %Y"), pass_rate=pass_rate,
    )


# ── HTML builders ─────────────────────────────────────────────────────────────

def _header(project: str, project_type: str) -> str:
    type_label = "Manual Testing" if project_type == "manual-testing" else \
                 "Playwright Automation" if project_type == "playwright-only" else "Full Pipeline"
    return f"""
    <tr><td style="background:#1A2332;padding:28px 32px">
      <p style="margin:0;font-size:11px;color:rgba(255,255,255,.5);letter-spacing:.08em;text-transform:uppercase">F180 QA HUB &nbsp;·&nbsp; {type_label}</p>
      <h1 style="margin:6px 0 0;font-size:22px;font-weight:700;color:#fff">{project}</h1>
      <p style="margin:6px 0 0;font-size:13px;color:rgba(255,255,255,.55)">UAT Test Report &nbsp;·&nbsp; {datetime.now().strftime("%d %B %Y")}</p>
    </td></tr>"""


def _bugs_section(open_bugs: list) -> str:
    if not open_bugs:
        return ""
    sev_color = {"Critical": "#B71C1C", "High": "#E65100", "Medium": "#F57F17", "Low": "#2E7D32"}
    sev_bg    = {"Critical": "#FFEBEE", "High": "#FFF3E0", "Medium": "#FFFDE7", "Low": "#E8F5E9"}
    rows = ""
    for b in open_bugs[:10]:
        sev = b.get("severity", "Medium")
        c   = sev_color.get(sev, "#6B7C93")
        bg  = sev_bg.get(sev, "#F5F5F5")
        rows += f"""
        <tr>
          <td style="padding:7px 10px;border-bottom:1px solid #F0F4F8;font-size:12px;font-weight:700;color:#1A2332">{b.get('id','—')}</td>
          <td style="padding:7px 10px;border-bottom:1px solid #F0F4F8;font-size:12px;color:#4A5568">{b.get('title','—')}</td>
          <td style="padding:7px 10px;border-bottom:1px solid #F0F4F8;text-align:center">
            <span style="background:{bg};color:{c};font-size:10px;font-weight:700;padding:2px 7px;border-radius:8px">{sev}</span>
          </td>
        </tr>"""
    return f"""
      <h3 style="margin:24px 0 8px;font-size:12px;font-weight:700;color:#1A2332;text-transform:uppercase;letter-spacing:.05em">🐛 Open Bugs ({len(open_bugs)})</h3>
      <table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;margin-bottom:8px">
        <thead><tr style="background:#FFF5F5">
          <th style="padding:7px 10px;text-align:left;font-size:11px;color:#B71C1C;font-weight:700;border-bottom:2px solid #FFCDD2;width:90px">Bug ID</th>
          <th style="padding:7px 10px;text-align:left;font-size:11px;color:#B71C1C;font-weight:700;border-bottom:2px solid #FFCDD2">Title</th>
          <th style="padding:7px 10px;text-align:center;font-size:11px;color:#B71C1C;font-weight:700;border-bottom:2px solid #FFCDD2;width:80px">Severity</th>
        </tr></thead>
        <tbody>{rows}</tbody>
      </table>
      {"<p style='font-size:11px;color:#6B7C93;margin:0'>... และอีก " + str(len(open_bugs)-10) + " รายการ</p>" if len(open_bugs) > 10 else ""}"""


def build_html_manual(report_path: Path, cfg: dict, tcm: dict, failed_tcs: list, open_bugs: list) -> str:
    project   = cfg.get("project", "Project")
    total     = tcm["pass"] + tcm["fail"]
    pass_rate = round(tcm["pass"] / total * 100) if total else 0
    result_ok = tcm["fail"] == 0 and tcm["not_start"] == 0
    partial   = tcm["not_start"] > 0 and tcm["fail"] == 0
    banner_color = "#1B5E20" if result_ok else ("#E65100" if partial else "#B71C1C")
    banner_bg    = "#E8F5E9" if result_ok else ("#FFF3E0" if partial else "#FFEBEE")
    icon         = "✅" if result_ok else ("⚠️" if partial else "❌")
    result_label = "PASSED" if result_ok else ("PARTIAL" if partial else "FAILED")

    to_list        = cfg.get("email", {}).get("to", [])
    recipient_names = ", ".join(r.get("name", r.get("email", "")) for r in to_list) or "Team"

    # Suite rows
    suite_rows = ""
    for s in tcm["suites"]:
        rate_color = "#2E7D32" if (s["rate"] or 0) >= 80 else "#E65100"
        tint = ' style="background:#FFFDE7"' if s["fail"] > 0 else ""
        suite_rows += f"""
        <tr{tint}>
          <td style="padding:8px 10px;border-bottom:1px solid #F0F4F8;font-size:12px;font-weight:700;color:#1A2332">{s['id']}</td>
          <td style="padding:8px 10px;border-bottom:1px solid #F0F4F8;font-size:12px;color:#4A5568">{s['desc']}</td>
          <td style="padding:8px 10px;border-bottom:1px solid #F0F4F8;font-size:12px;text-align:center;font-weight:700">{s['total']}</td>
          <td style="padding:8px 10px;border-bottom:1px solid #F0F4F8;font-size:12px;text-align:center;color:#2E7D32;font-weight:700">{s['pass']}</td>
          <td style="padding:8px 10px;border-bottom:1px solid #F0F4F8;font-size:12px;text-align:center;color:#C62828;font-weight:700">{s['fail'] or '—'}</td>
          <td style="padding:8px 10px;border-bottom:1px solid #F0F4F8;font-size:12px;text-align:center;color:#F57F17">{s['not_start'] or '—'}</td>
          <td style="padding:8px 10px;border-bottom:1px solid #F0F4F8;font-size:12px;text-align:center;font-weight:700;color:{rate_color}">{f"{s['rate']}%" if s['rate'] is not None else '—'}</td>
        </tr>"""

    if not suite_rows:
        suite_rows = '<tr><td colspan="7" style="padding:14px;text-align:center;color:#6B7C93;font-size:12px">ไม่มีข้อมูล Test Suite — รัน Stage 2 (BA Agent) ก่อน</td></tr>'

    # Total row
    suite_rows += f"""
        <tr style="background:#F7FAFF">
          <td colspan="2" style="padding:9px 10px;font-size:12px;font-weight:700;color:#1A2332">Total</td>
          <td style="padding:9px 10px;font-size:12px;font-weight:700;text-align:center">{tcm['total']}</td>
          <td style="padding:9px 10px;font-size:12px;font-weight:700;text-align:center;color:#2E7D32">{tcm['pass']}</td>
          <td style="padding:9px 10px;font-size:12px;font-weight:700;text-align:center;color:#C62828">{tcm['fail'] or '—'}</td>
          <td style="padding:9px 10px;font-size:12px;font-weight:700;text-align:center;color:#F57F17">{tcm['not_start'] or '—'}</td>
          <td style="padding:9px 10px;font-size:12px;font-weight:700;text-align:center;color:{'#2E7D32' if pass_rate>=80 else '#E65100'}">{pass_rate}%</td>
        </tr>"""

    # Failed TCs box
    failed_box = ""
    if failed_tcs:
        tc_rows = "".join(
            f'<tr><td style="font-size:12px;color:#4A5568;padding:3px 0"><b>{t["id"]}</b> &nbsp;·&nbsp; {t["name"]}</td>'
            f'<td style="font-size:11px;color:#B71C1C;text-align:right;white-space:nowrap">{t["tsid"]}</td></tr>'
            for t in failed_tcs[:10]
        )
        more = f"<p style='margin:8px 0 0;font-size:11px;color:#6B7C93'>... และอีก {len(failed_tcs)-10} รายการ</p>" if len(failed_tcs) > 10 else ""
        failed_box = f"""
      <div style="background:#FFF5F5;border:1px solid #FFCDD2;border-radius:8px;padding:14px 16px;margin-bottom:20px">
        <p style="margin:0 0 8px;font-size:12px;font-weight:700;color:#B71C1C">🔴 Failed Test Cases ({len(failed_tcs)})</p>
        <table width="100%" cellpadding="0" cellspacing="0">{tc_rows}</table>
        {more}
      </div>"""

    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"></head>
<body style="margin:0;padding:0;background:#F0F4F8;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif">
<table width="100%" cellpadding="0" cellspacing="0" style="background:#F0F4F8;padding:32px 0">
<tr><td align="center">
<table width="600" cellpadding="0" cellspacing="0" style="background:#fff;border-radius:12px;overflow:hidden;box-shadow:0 2px 16px rgba(0,0,0,.08)">
  {_header(project, 'manual-testing')}
  <tr><td style="background:{banner_bg};padding:16px 32px;border-bottom:3px solid {banner_color}">
    <p style="margin:0;font-size:19px;font-weight:800;color:{banner_color}">{icon} &nbsp;{result_label}</p>
    <p style="margin:4px 0 0;font-size:13px;color:{banner_color}">
      Pass Rate: <b>{pass_rate}%</b> &nbsp;·&nbsp; {tcm['pass']} passed &nbsp;·&nbsp; {tcm['fail']} failed &nbsp;·&nbsp; {tcm['not_start']} not started
    </p>
  </td></tr>
  <tr><td style="padding:28px 32px">
    <p style="margin:0 0 6px;font-size:14px;color:#1A2332">เรียน คุณ{recipient_names},</p>
    <p style="margin:0 0 24px;font-size:14px;color:#4A5568;line-height:1.7">
      ขอส่ง UAT Test Report <b>Manual Testing</b> สำหรับโปรเจค <b>{project}</b>
      ประจำวันที่ {datetime.now().strftime("%d %B %Y")} กรุณาตรวจสอบผลในตารางด้านล่างและไฟล์แนบ
    </p>
    <table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:28px">
      <tr>
        <td style="padding:14px 8px;background:#F7FAFF;border-radius:8px;text-align:center">
          <p style="margin:0;font-size:26px;font-weight:800;color:#1A2332">{tcm['total']}</p>
          <p style="margin:4px 0 0;font-size:10px;color:#6B7C93;font-weight:700;text-transform:uppercase">Total TCs</p>
        </td><td width="6"></td>
        <td style="padding:14px 8px;background:#E8F5E9;border-radius:8px;text-align:center">
          <p style="margin:0;font-size:26px;font-weight:800;color:#2E7D32">{tcm['pass']}</p>
          <p style="margin:4px 0 0;font-size:10px;color:#2E7D32;font-weight:700;text-transform:uppercase">Pass</p>
        </td><td width="6"></td>
        <td style="padding:14px 8px;background:#FFEBEE;border-radius:8px;text-align:center">
          <p style="margin:0;font-size:26px;font-weight:800;color:#C62828">{tcm['fail']}</p>
          <p style="margin:4px 0 0;font-size:10px;color:#C62828;font-weight:700;text-transform:uppercase">Fail</p>
        </td><td width="6"></td>
        <td style="padding:14px 8px;background:#FFF8E1;border-radius:8px;text-align:center">
          <p style="margin:0;font-size:26px;font-weight:800;color:#F57F17">{tcm['not_start']}</p>
          <p style="margin:4px 0 0;font-size:10px;color:#F57F17;font-weight:700;text-transform:uppercase">Not Start</p>
        </td><td width="6"></td>
        <td style="padding:14px 8px;background:{'#E8F5E9' if pass_rate>=80 else '#FFF3E0'};border-radius:8px;text-align:center">
          <p style="margin:0;font-size:26px;font-weight:800;color:{'#2E7D32' if pass_rate>=80 else '#E65100'}">{pass_rate}%</p>
          <p style="margin:4px 0 0;font-size:10px;color:{'#2E7D32' if pass_rate>=80 else '#E65100'};font-weight:700;text-transform:uppercase">Pass Rate</p>
        </td>
      </tr>
    </table>
    <h3 style="margin:0 0 8px;font-size:12px;font-weight:700;color:#1A2332;text-transform:uppercase;letter-spacing:.05em">📋 Test Suite Summary</h3>
    <table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;margin-bottom:24px">
      <thead><tr style="background:#F7FAFF">
        <th style="padding:8px 10px;text-align:left;font-size:11px;color:#6B7C93;font-weight:700;border-bottom:2px solid #DDE3EC;width:70px">Suite</th>
        <th style="padding:8px 10px;text-align:left;font-size:11px;color:#6B7C93;font-weight:700;border-bottom:2px solid #DDE3EC">Description</th>
        <th style="padding:8px 10px;text-align:center;font-size:11px;color:#6B7C93;font-weight:700;border-bottom:2px solid #DDE3EC;width:45px">Total</th>
        <th style="padding:8px 10px;text-align:center;font-size:11px;color:#2E7D32;font-weight:700;border-bottom:2px solid #DDE3EC;width:45px">Pass</th>
        <th style="padding:8px 10px;text-align:center;font-size:11px;color:#C62828;font-weight:700;border-bottom:2px solid #DDE3EC;width:45px">Fail</th>
        <th style="padding:8px 10px;text-align:center;font-size:11px;color:#F57F17;font-weight:700;border-bottom:2px solid #DDE3EC;width:45px">N/S</th>
        <th style="padding:8px 10px;text-align:center;font-size:11px;color:#6B7C93;font-weight:700;border-bottom:2px solid #DDE3EC;width:55px">Rate</th>
      </tr></thead>
      <tbody>{suite_rows}</tbody>
    </table>
    {failed_box}
    {_bugs_section(open_bugs)}
    <div style="margin-top:24px;padding:14px 18px;background:#F7FAFF;border-left:4px solid #2E75B6;border-radius:0 8px 8px 0">
      <p style="margin:0;font-size:13px;color:#1A2332">📎 <b>ไฟล์แนบ:</b> {report_path.name}</p>
      <p style="margin:4px 0 0;font-size:12px;color:#6B7C93">Word report พร้อม test case รายละเอียดแบบ manual</p>
    </div>
  </td></tr>
  <tr><td style="background:#F7FAFF;padding:18px 32px;border-top:1px solid #DDE3EC">
    <p style="margin:0;font-size:11px;color:#6B7C93">ส่งอัตโนมัติโดย <b>F180 QA Hub</b> &nbsp;·&nbsp; {datetime.now().strftime("%d %b %Y %H:%M")} &nbsp;·&nbsp; Manual Testing</p>
    <p style="margin:4px 0 0;font-size:11px;color:#6B7C93">หากมีข้อสงสัยกรุณาติดต่อ QA Lead โดยตรง</p>
  </td></tr>
</table>
</td></tr>
</table>
</body></html>"""


def build_html_playwright(report_path: Path, cfg: dict, runs: list, open_bugs: list) -> str:
    project   = cfg.get("project", "Project")
    last      = runs[-1] if runs else {}
    total     = last.get("pass", 0) + last.get("fail", 0)
    pass_rate = round(last.get("pass", 0) / total * 100) if total else 0
    result_ok = last.get("rc", 1) == 0
    banner_color = "#1B5E20" if result_ok else "#B71C1C"
    banner_bg    = "#E8F5E9" if result_ok else "#FFEBEE"
    icon         = "✅" if result_ok else "❌"

    to_list        = cfg.get("email", {}).get("to", [])
    recipient_names = ", ".join(r.get("name", r.get("email", "")) for r in to_list) or "Team"

    trend_rows = ""
    for r in reversed(runs):
        t   = r.get("pass", 0) + r.get("fail", 0)
        pct = round(r.get("pass", 0) / t * 100) if t else 0
        dot = "🟢" if r.get("rc", 1) == 0 else "🔴"
        tag = r.get("tag") or "all"
        env = (r.get("env") or "uat").upper()
        trend_rows += f"""
        <tr>
          <td style="padding:7px 12px;border-bottom:1px solid #F0F4F8;font-size:12px;color:#6B7C93">{r.get('ts','')[:16]}</td>
          <td style="padding:7px 12px;border-bottom:1px solid #F0F4F8;font-size:12px">@{tag} · {env}</td>
          <td style="padding:7px 12px;border-bottom:1px solid #F0F4F8;font-size:12px;text-align:center;color:#2E7D32;font-weight:700">{r.get('pass',0)}</td>
          <td style="padding:7px 12px;border-bottom:1px solid #F0F4F8;font-size:12px;text-align:center;color:#C62828;font-weight:700">{r.get('fail',0)}</td>
          <td style="padding:7px 12px;border-bottom:1px solid #F0F4F8;font-size:12px;text-align:center;font-weight:700;color:{'#2E7D32' if pct>=80 else '#E65100'}">{pct}%</td>
          <td style="padding:7px 12px;border-bottom:1px solid #F0F4F8;font-size:13px;text-align:center">{dot}</td>
        </tr>"""

    if not trend_rows:
        trend_rows = '<tr><td colspan="6" style="padding:14px;text-align:center;color:#6B7C93;font-size:12px">ไม่มี run history</td></tr>'

    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"></head>
<body style="margin:0;padding:0;background:#F0F4F8;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif">
<table width="100%" cellpadding="0" cellspacing="0" style="background:#F0F4F8;padding:32px 0">
<tr><td align="center">
<table width="600" cellpadding="0" cellspacing="0" style="background:#fff;border-radius:12px;overflow:hidden;box-shadow:0 2px 16px rgba(0,0,0,.08)">
  {_header(project, 'playwright-only')}
  <tr><td style="background:{banner_bg};padding:16px 32px;border-bottom:3px solid {banner_color}">
    <p style="margin:0;font-size:19px;font-weight:800;color:{banner_color}">{icon} &nbsp;{'PASSED' if result_ok else 'FAILED'}</p>
    <p style="margin:4px 0 0;font-size:13px;color:{banner_color}">Pass Rate: <b>{pass_rate}%</b> &nbsp;·&nbsp; {last.get('pass',0)} passed &nbsp;·&nbsp; {last.get('fail',0)} failed</p>
  </td></tr>
  <tr><td style="padding:28px 32px">
    <p style="margin:0 0 6px;font-size:14px;color:#1A2332">เรียน คุณ{recipient_names},</p>
    <p style="margin:0 0 24px;font-size:14px;color:#4A5568;line-height:1.7">
      ขอส่ง UAT Test Report สำหรับโปรเจค <b>{project}</b> ประจำวันที่ {datetime.now().strftime("%d %B %Y")}
    </p>
    <table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:28px">
      <tr>
        <td style="padding:14px;background:#F7FAFF;border-radius:8px;text-align:center">
          <p style="margin:0;font-size:26px;font-weight:800;color:#1A2332">{total}</p>
          <p style="margin:4px 0 0;font-size:10px;color:#6B7C93;font-weight:700;text-transform:uppercase">Total TCs</p>
        </td><td width="8"></td>
        <td style="padding:14px;background:#E8F5E9;border-radius:8px;text-align:center">
          <p style="margin:0;font-size:26px;font-weight:800;color:#2E7D32">{last.get('pass',0)}</p>
          <p style="margin:4px 0 0;font-size:10px;color:#2E7D32;font-weight:700;text-transform:uppercase">Pass</p>
        </td><td width="8"></td>
        <td style="padding:14px;background:#FFEBEE;border-radius:8px;text-align:center">
          <p style="margin:0;font-size:26px;font-weight:800;color:#C62828">{last.get('fail',0)}</p>
          <p style="margin:4px 0 0;font-size:10px;color:#C62828;font-weight:700;text-transform:uppercase">Fail</p>
        </td><td width="8"></td>
        <td style="padding:14px;background:{'#E8F5E9' if pass_rate>=80 else '#FFF3E0'};border-radius:8px;text-align:center">
          <p style="margin:0;font-size:26px;font-weight:800;color:{'#2E7D32' if pass_rate>=80 else '#E65100'}">{pass_rate}%</p>
          <p style="margin:4px 0 0;font-size:10px;color:{'#2E7D32' if pass_rate>=80 else '#E65100'};font-weight:700;text-transform:uppercase">Pass Rate</p>
        </td>
      </tr>
    </table>
    <h3 style="margin:0 0 8px;font-size:12px;font-weight:700;color:#1A2332;text-transform:uppercase;letter-spacing:.05em">Run History (ล่าสุด)</h3>
    <table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;margin-bottom:24px">
      <thead><tr style="background:#F7FAFF">
        <th style="padding:8px 12px;text-align:left;font-size:11px;color:#6B7C93;font-weight:700;border-bottom:2px solid #DDE3EC">Timestamp</th>
        <th style="padding:8px 12px;text-align:left;font-size:11px;color:#6B7C93;font-weight:700;border-bottom:2px solid #DDE3EC">Scope</th>
        <th style="padding:8px 12px;text-align:center;font-size:11px;color:#6B7C93;font-weight:700;border-bottom:2px solid #DDE3EC">Pass</th>
        <th style="padding:8px 12px;text-align:center;font-size:11px;color:#6B7C93;font-weight:700;border-bottom:2px solid #DDE3EC">Fail</th>
        <th style="padding:8px 12px;text-align:center;font-size:11px;color:#6B7C93;font-weight:700;border-bottom:2px solid #DDE3EC">Rate</th>
        <th style="padding:8px 12px;text-align:center;font-size:11px;color:#6B7C93;font-weight:700;border-bottom:2px solid #DDE3EC">Result</th>
      </tr></thead>
      <tbody>{trend_rows}</tbody>
    </table>
    {_bugs_section(open_bugs)}
    <div style="margin-top:24px;padding:14px 18px;background:#F7FAFF;border-left:4px solid #2E75B6;border-radius:0 8px 8px 0">
      <p style="margin:0;font-size:13px;color:#1A2332">📎 <b>ไฟล์แนบ:</b> {report_path.name}</p>
    </div>
  </td></tr>
  <tr><td style="background:#F7FAFF;padding:18px 32px;border-top:1px solid #DDE3EC">
    <p style="margin:0;font-size:11px;color:#6B7C93">ส่งอัตโนมัติโดย <b>F180 QA Hub</b> &nbsp;·&nbsp; {datetime.now().strftime("%d %b %Y %H:%M")}</p>
  </td></tr>
</table>
</td></tr>
</table>
</body></html>"""


# ── Email sender ──────────────────────────────────────────────────────────────

def send_email(report_path: Path, cfg: dict, project_type: str,
               runs: list, tcm: dict, failed_tcs: list, open_bugs: list):
    smtp_cfg = cfg.get("smtp", {})
    host, port = smtp_cfg.get("host", ""), smtp_cfg.get("port", 587)
    user, password = smtp_cfg.get("user", ""), smtp_cfg.get("password", "")

    email_cfg   = cfg.get("email", {})
    to_list     = email_cfg.get("to", []) or [{"email": e} for e in cfg.get("report_recipients", [])]
    cc_list     = email_cfg.get("cc", [])
    sender_name = email_cfg.get("sender_name", "F180 QA Hub")

    if not host or not user or not password:
        print("⚠️  Email: SMTP ยังไม่ได้ตั้งค่า — ข้าม"); return False
    if not to_list:
        print("⚠️  Email: ไม่มี email.to — ข้าม"); return False

    to_addrs = [r["email"] for r in to_list]
    cc_addrs = [r["email"] for r in cc_list]

    if project_type == "manual-testing":
        html = build_html_manual(report_path, cfg, tcm, failed_tcs, open_bugs)
    else:
        html = build_html_playwright(report_path, cfg, runs, open_bugs)

    plain = f"UAT Report — {cfg.get('project','')}\nDate: {datetime.now().strftime('%d %B %Y')}\nSee attached."

    alt = MIMEMultipart("alternative")
    alt.attach(MIMEText(plain, "plain", "utf-8"))
    alt.attach(MIMEText(html, "html", "utf-8"))

    msg = MIMEMultipart("mixed")
    msg["From"]    = f"{sender_name} <{user}>"
    msg["To"]      = ", ".join(f"{r.get('name',r['email'])} <{r['email']}>" for r in to_list)
    msg["Subject"] = build_subject(cfg, project_type, runs, tcm)
    if cc_addrs:
        msg["Cc"] = ", ".join(f"{r.get('name',r['email'])} <{r['email']}>" for r in cc_list)
    msg.attach(alt)

    with open(report_path, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f'attachment; filename="{report_path.name}"')
    msg.attach(part)

    try:
        with smtplib.SMTP(host, port) as s:
            s.starttls(); s.login(user, password)
            s.sendmail(user, to_addrs + cc_addrs, msg.as_string())
        print(f"✅ Email ส่งถึง: {', '.join(to_addrs)}")
        if cc_addrs: print(f"   CC: {', '.join(cc_addrs)}")
        return True
    except Exception as e:
        print(f"❌ Email error: {e}"); return False


def send_slack(report_path: Path, cfg: dict, project_type: str,
               runs: list, tcm: dict, open_bugs: list):
    webhook = cfg.get("slack_webhook", "")
    if not webhook:
        print("⚠️  Slack: slack_webhook ยังไม่ได้ตั้งค่า — ข้าม"); return False

    project = cfg.get("project", "Project")
    if project_type == "manual-testing":
        total     = tcm["pass"] + tcm["fail"]
        pass_rate = round(tcm["pass"] / total * 100) if total else 0
        result    = "✅ PASSED" if tcm["fail"] == 0 else "❌ FAILED"
        stats     = f"Pass: *{tcm['pass']}* · Fail: *{tcm['fail']}* · N/S: *{tcm['not_start']}* · Rate: *{pass_rate}%*"
    else:
        last      = runs[-1] if runs else {}
        total     = last.get("pass", 0) + last.get("fail", 0)
        pass_rate = round(last.get("pass", 0) / total * 100) if total else 0
        result    = "✅ PASSED" if last.get("rc", 1) == 0 else "❌ FAILED"
        stats     = f"Pass: *{last.get('pass',0)}* · Fail: *{last.get('fail',0)}* · Rate: *{pass_rate}%*"

    bug_note = f"\n🐛 Open Bugs: *{len(open_bugs)}* รายการ" if open_bugs else ""
    text = f"{result} *UAT Report — {project}*\n{stats}{bug_note}\nไฟล์: `{report_path.name}`"

    try:
        resp = requests.post(webhook, json={"text": text}, timeout=10)
        if resp.status_code == 200:
            print(f"✅ Slack ส่งแล้ว"); return True
        print(f"❌ Slack error: HTTP {resp.status_code}"); return False
    except Exception as e:
        print(f"❌ Slack error: {e}"); return False


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("report", nargs="?")
    parser.add_argument("--channel", choices=["email", "slack", "both"], default="both")
    args = parser.parse_args()

    cfg          = load_config()
    project_type = cfg.get("project_type", "full-pipeline")
    project_id   = cfg.get("project_id") or BASE_DIR.name
    report_path  = Path(args.report) if args.report else find_latest_report()

    if not report_path.exists():
        print(f"❌ ไม่พบไฟล์: {report_path}"); sys.exit(1)

    runs      = load_run_summary(project_id)
    tcm       = load_tcm_summary(project_id)
    failed_tcs = load_failed_tcs(project_id)
    open_bugs  = load_open_bugs(project_id)

    print(f"\n📤 ส่ง report: {report_path.name}")
    print(f"   Project type: {project_type}")
    print(f"   Channel: {args.channel}")
    print(f"   Run history: {len(runs)} | Open bugs: {len(open_bugs)} | Failed TCs: {len(failed_tcs)}\n")

    results = {}
    if args.channel in ("email", "both"):
        results["email"] = send_email(report_path, cfg, project_type, runs, tcm, failed_tcs, open_bugs)
    if args.channel in ("slack", "both"):
        results["slack"] = send_slack(report_path, cfg, project_type, runs, tcm, open_bugs)

    ok = all(v for v in results.values())
    print(f"\n{'✅ ส่งสำเร็จ' if ok else '⚠️  ส่งบางส่วน'}")


if __name__ == "__main__":
    main()

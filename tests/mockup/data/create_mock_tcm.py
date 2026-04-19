"""สร้าง mock TCM Excel — รองรับ 4 scenarios
Usage:
    python create_mock_tcm.py --scenario manual-pass
    python create_mock_tcm.py --scenario manual-fail
    python create_mock_tcm.py --scenario e2e-pass
    python create_mock_tcm.py --scenario e2e-fail
"""
import sys, argparse
from pathlib import Path
from datetime import date

try:
    import openpyxl
except ImportError:
    print("pip install openpyxl"); sys.exit(1)

ROOT    = Path(__file__).resolve().parent.parent.parent.parent
TODAY   = date(2026, 4, 20)

SCENARIOS = {
    "manual-pass": {
        "name":    "MOCK — Manual Pass (100%)",
        "sprint":  "Sprint Mock-Manual",
        "signoff": "F180 QA Hub",
        "suites": [
            ("TS_01", "Login & Authentication", [
                ("TC-001", "Login with valid credentials",    "Logged in successfully",    "P", "Pass",      TODAY),
                ("TC-002", "Login with invalid password",     "Error message shown",       "N", "Pass",      TODAY),
                ("TC-003", "Logout successfully",            "Redirected to login page",   "P", "Pass",      TODAY),
                ("TC-004", "Session timeout redirect",       "Auto logout after timeout",  "P", "Pass",      TODAY),
            ]),
            ("TS_02", "Survey Flow", [
                ("TC-005", "Open survey page",               "Survey Q1 visible",          "P", "Pass",      TODAY),
                ("TC-006", "Answer all questions",           "All answers accepted",       "P", "Pass",      TODAY),
                ("TC-007", "Submit and see Thank You page",  "Thank You page shown",       "P", "Pass",      TODAY),
            ]),
            ("TS_03", "Report Export", [
                ("TC-008", "Export PDF report",              "PDF downloaded",             "P", "Pass",      TODAY),
                ("TC-009", "Export Excel summary",           "Excel file downloaded",      "P", "Pass",      TODAY),
                ("TC-010", "Download link works",            "File opens correctly",       "P", "Pass",      TODAY),
            ]),
        ]
    },
    "manual-fail": {
        "name":    "MOCK — Manual Fail (67%)",
        "sprint":  "Sprint Mock-Manual",
        "signoff": "F180 QA Hub",
        "suites": [
            ("TS_01", "Login & Authentication", [
                ("TC-001", "Login with valid credentials",       "Logged in successfully",     "P", "Pass",      TODAY),
                ("TC-002", "Login with invalid password",        "Error message shown",        "N", "Pass",      TODAY),
                ("TC-003", "Logout successfully",               "Redirected to login page",    "P", "Pass",      TODAY),
                ("TC-004", "Session timeout redirect",          "Auto logout after timeout",   "P", "Pass",      TODAY),
            ]),
            ("TS_02", "Data Masking Rules", [
                ("TC-005", "Mask national ID (13 digits)",      "ID masked as ***-**-1234",   "P", "Pass",      TODAY),
                ("TC-006", "Mask phone number",                 "Phone masked as 08x-xxx-xx00","P", "Pass",      TODAY),
                ("TC-007", "Mask SSN with special characters",  "SSN masked correctly",       "N", "Fail",      TODAY),
                ("TC-008", "Partial mask on numeric fields",    "Partial mask applied",       "N", "Fail",      TODAY),
            ]),
            ("TS_03", "Report Export", [
                ("TC-009", "Export PDF report",                 "PDF downloaded",             "P", "Pass",      TODAY),
                ("TC-010", "Export Excel summary",              "Excel file downloaded",      "P", "Pass",      TODAY),
                ("TC-011", "Masked fields hidden in export",    "Fields hidden in export",    "N", "Fail",      TODAY),
                ("TC-012", "Bulk export performance test",      "Export < 5 seconds",         "P", "Not Start", None),
            ]),
        ]
    },
    "e2e-pass": {
        "name":    "MOCK — E2E Pass (95%)",
        "sprint":  "Sprint Mock-E2E",
        "signoff": "F180 QA Hub",
        "suites": [
            ("TS_01", "Smoke Tests", [
                ("TC-001", "Homepage loads",                    "Page loads < 2s",            "P", "Pass",      TODAY),
                ("TC-002", "Login flow",                        "Auth token received",        "P", "Pass",      TODAY),
                ("TC-003", "API health check",                  "Status 200",                 "P", "Pass",      TODAY),
            ]),
            ("TS_02", "Core User Journey", [
                ("TC-004", "Start survey",                      "Q1 displayed",               "P", "Pass",      TODAY),
                ("TC-005", "Answer Q1–Q5",                      "Progress bar advances",      "P", "Pass",      TODAY),
                ("TC-006", "Submit survey",                     "Thank You page shown",       "P", "Pass",      TODAY),
                ("TC-007", "Verify data saved",                 "Record in DB confirmed",     "P", "Pass",      TODAY),
            ]),
            ("TS_03", "Edge Cases", [
                ("TC-008", "Back button mid-survey",            "Returns to prev question",   "P", "Pass",      TODAY),
                ("TC-009", "Refresh mid-survey",                "Progress preserved",         "P", "Pass",      TODAY),
                ("TC-010", "Mobile viewport test",              "Layout responsive",          "N", "Pass",      TODAY),
            ]),
        ]
    },
    "e2e-fail": {
        "name":    "MOCK — E2E Fail (60%)",
        "sprint":  "Sprint Mock-E2E",
        "signoff": "F180 QA Hub",
        "suites": [
            ("TS_01", "Smoke Tests", [
                ("TC-001", "Homepage loads",                    "Page loads < 2s",            "P", "Pass",      TODAY),
                ("TC-002", "Login flow",                        "Auth token received",        "P", "Pass",      TODAY),
                ("TC-003", "API health check",                  "Status 200",                 "P", "Pass",      TODAY),
            ]),
            ("TS_02", "Core User Journey", [
                ("TC-004", "Start survey",                      "Q1 displayed",               "P", "Pass",      TODAY),
                ("TC-005", "Answer Q1–Q5",                      "Progress bar advances",      "P", "Fail",      TODAY),
                ("TC-006", "Submit survey",                     "Thank You page shown",       "P", "Fail",      TODAY),
                ("TC-007", "Verify data saved",                 "Record in DB confirmed",     "P", "Fail",      TODAY),
            ]),
            ("TS_03", "Edge Cases", [
                ("TC-008", "Back button mid-survey",            "Returns to prev question",   "P", "Pass",      TODAY),
                ("TC-009", "Refresh mid-survey",                "Progress preserved",         "P", "Fail",      TODAY),
                ("TC-010", "Mobile viewport test",              "Layout responsive",          "N", "Fail",      TODAY),
            ]),
        ]
    },
}

def build_excel(scenario: str):
    cfg = SCENARIOS[scenario]
    out = ROOT / "input" / f"TCM_MOCK_{scenario}.xlsx"

    wb = openpyxl.Workbook()

    # ── PROJECT_INFO ──────────────────────────────────────────────────────────
    ws = wb.active
    ws.title = "PROJECT_INFO"
    for row in [
        (None, "* Project Name",    cfg["name"]),
        (None, "* Sprint",          cfg["sprint"]),
        (None, "* UAT Environment", "https://mock.feedback180.com"),
        (None, "* Prepared Date",   TODAY),
        (None, "* Prepared By",     "QA Team"),
        (None, "* Version",         "1.0"),
    ]:
        ws.append(row)
    ws.append([])
    ws.append([None, "SIGN-OFF PERSONS"])
    ws.append([None, "Role",    "Name",          "Position", "Company",       "Date"])
    ws.append([None, "QA Lead", "Wanaphong P.",  "QA Lead",  cfg["signoff"],  TODAY])

    # ── TCM ───────────────────────────────────────────────────────────────────
    ws2 = wb.create_sheet("TCM")
    ws2.append(["TSID","Suite Desc","TCID","","","TC Description","","Expected Result","P/N","Status","Exec Date"])

    total = pass_ = fail = ns = 0
    for tsid, desc, tcs in cfg["suites"]:
        first = True
        for tc in tcs:
            tcid, tc_desc, expected, pn, status, exec_date = tc
            row_tsid = tsid if first else ""
            row_desc = desc if first else ""
            ws2.append([row_tsid, row_desc, tcid, "", "", tc_desc, "", expected, pn, status, exec_date])
            first = False
            total += 1
            s = status.lower()
            if s == "pass":       pass_ += 1
            elif s == "fail":     fail  += 1
            elif "not" in s:      ns    += 1

    rate = round(pass_ / (pass_ + fail) * 100) if (pass_ + fail) > 0 else 0
    wb.save(out)
    print(f"✅ TCM_MOCK_{scenario}.xlsx → input/")
    print(f"   {len(cfg['suites'])} suites | {total} TCs | Pass={pass_}  Fail={fail}  N/S={ns}  Rate={rate}%")

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--scenario", required=True, choices=list(SCENARIOS.keys()))
    args = parser.parse_args()
    build_excel(args.scenario)

"""
generate_tcm.py — Generate TCM Excel from embedded BA Output

Strategy: shutil.copy2 from templates/Test_Case_Template.xlsx then
overwrite data cells — preserves all template formatting, conditional
formatting, data validation, borders, fonts, colors, row heights, etc.

Usage:
  python scripts/generate_tcm.py
"""

import re
import shutil
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# ── Embedded BA Output ────────────────────────────────────────────────────
BA_OUTPUT = {
    "meta": {
        "feature_id": "F-001",
        "feature_name": "Survey Flow — VoCSurvey Respondent Journey",
        "module": "Survey",
        "priority": "must",
        "actors": ["Survey Respondent"],
        "input_format_detected": "FORMAT_A",
        "confidence_score": 0.91,
        "analysis_notes": (
            "Structured doc with full question catalog, conditional logic table, "
            "and validation rules. Gaps: exact EN inline error text, Thank You page "
            "EN text, language toggle lock behavior on Back-to-Q1, Q4 conditional "
            "block ordering. All conditional branches mapped."
        ),
    },
    "preconditions": [
        "Survey URL is accessible with valid token",
        "Actor requires no login",
        "Browser starts fresh session (no prior answer cache)",
        "Default language is EN on first load",
    ],
    "acceptance_criteria": [
        {
            "scenario_id": "SC-001",
            "scenario_name": "Open survey URL — EN default language",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent opens the survey URL for the first time",
            "when": "Page loads",
            "then": {
                "url": "/xzdzot09mo",
                "visible_text": [
                    "How likely are you to recommend Feedback180 to a friend or colleague?",
                    "TH",
                    "EN",
                ],
                "hidden_text": [],
                "state_changes": [
                    "Language toggle EN and TH visible on Q1",
                    "EN active",
                    "NPS scale 0–10 rendered",
                ],
            },
            "tsid": "TS_01",
            "tcid": "TS_01_01",
        },
        {
            "scenario_id": "SC-002",
            "scenario_name": "Switch language to TH on Q1",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent is on Q1 with EN active",
            "when": "Respondent clicks TH button",
            "then": {
                "url": None,
                "visible_text": [
                    "จากประสบการณ์การใช้บริการครั้งล่าสุด ท่านมีแนวโน้มที่จะแนะนำ Feedback180 ให้กับเพื่อนและครอบครัวมากน้อยเพียงใด?"
                ],
                "hidden_text": [],
                "state_changes": [
                    "All Q1 text switches to TH",
                    "Language toggle still visible on Q1",
                ],
            },
            "tsid": "TS_01",
            "tcid": "TS_01_02",
        },
        {
            "scenario_id": "SC-003",
            "scenario_name": "Language locks after Next from Q1",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent on Q1 with TH selected and NPS score chosen",
            "when": "Respondent clicks Next",
            "then": {
                "url": None,
                "visible_text": ["ท่านได้ให้คะแนนในระดับ"],
                "hidden_text": [],
                "state_changes": [
                    "Language toggle (TH/EN) absent on Q2 and all subsequent pages",
                    "All text renders in TH",
                ],
            },
            "tsid": "TS_01",
            "tcid": "TS_01_03",
        },
        {
            "scenario_id": "SC-004",
            "scenario_name": "Q1 NPS required — Next without selection",
            "type": "unhappy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent on Q1 with no NPS score selected",
            "when": "Respondent clicks Next",
            "then": {
                "url": None,
                "visible_text": ["กรุณาตอบคำถามนี้"],
                "hidden_text": [],
                "state_changes": [
                    "Inline error appears below Q1",
                    "Page does not advance to Q2",
                ],
            },
            "tsid": "TS_01",
            "tcid": "TS_01_04",
        },
        {
            "scenario_id": "SC-005",
            "scenario_name": "Q1 score interpolated into Q2 text",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent on Q1 (EN)",
            "when": "Respondent selects score 7 and clicks Next",
            "then": {
                "url": None,
                "visible_text": ["You gave us 7. What made you choose that score?"],
                "hidden_text": [],
                "state_changes": [
                    "Q2 shown",
                    "Score 7 interpolated into Q2 text",
                    "Back button visible on Q2",
                ],
            },
            "tsid": "TS_02",
            "tcid": "TS_02_01",
        },
        {
            "scenario_id": "SC-006",
            "scenario_name": "Q2 open-ended — optional, skip without answering",
            "type": "happy_path",
            "priority": "P2",
            "actor": "Survey Respondent",
            "given": "Respondent on Q2 with text area empty",
            "when": "Respondent clicks Next",
            "then": {
                "url": None,
                "visible_text": [
                    "Overall, how satisfied are you with your experience today?"
                ],
                "hidden_text": [],
                "state_changes": ["Advances to Q3", "No validation error"],
            },
            "tsid": "TS_02",
            "tcid": "TS_02_02",
        },
        {
            "scenario_id": "SC-007",
            "scenario_name": "Q3 Rating required — Next without selection",
            "type": "unhappy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent on Q3 with no rating selected",
            "when": "Respondent clicks Next",
            "then": {
                "url": None,
                "visible_text": ["กรุณาตอบคำถามนี้"],
                "hidden_text": [],
                "state_changes": [
                    "Inline error shown below Q3",
                    "Does not advance to Q4",
                ],
            },
            "tsid": "TS_02",
            "tcid": "TS_02_03",
        },
        {
            "scenario_id": "SC-008",
            "scenario_name": "Q4 multi-select — select exactly 3 areas disables remaining",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent on Q4",
            "when": "Respondent checks 3 checkboxes",
            "then": {
                "url": None,
                "visible_text": [],
                "hidden_text": [],
                "state_changes": [
                    "3 checked",
                    "All remaining unchecked checkboxes disabled",
                ],
            },
            "tsid": "TS_02",
            "tcid": "TS_02_04",
        },
        {
            "scenario_id": "SC-009",
            "scenario_name": "Q4 — 4th checkbox click has no effect when 3 already selected",
            "type": "edge_case",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent on Q4 with 3 areas already selected",
            "when": "Respondent clicks a 4th unchecked checkbox",
            "then": {
                "url": None,
                "visible_text": [],
                "hidden_text": [],
                "state_changes": [
                    "4th checkbox click is inert (disabled)",
                    "Total selected count remains 3",
                ],
            },
            "tsid": "TS_02",
            "tcid": "TS_02_05",
        },
        {
            "scenario_id": "SC-010",
            "scenario_name": "Q4 = 0 areas — skip Q5–Q34, go directly to Q35",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent on Q4 with no areas selected",
            "when": "Respondent clicks Next",
            "then": {
                "url": None,
                "visible_text": [
                    "Anything else on your mind? We'd love to hear it."
                ],
                "hidden_text": [],
                "state_changes": [
                    "Q5–Q34 entirely skipped",
                    "Navigation goes to Q35",
                ],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_01",
        },
        {
            "scenario_id": "SC-011",
            "scenario_name": "Q4 selects Member Rewards → Q5 rating shown (required)",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent selects only 'Member Rewards' in Q4",
            "when": "Next clicked and conditional block loads",
            "then": {
                "url": None,
                "visible_text": ["How satisfied are you with Member Rewards?"],
                "hidden_text": [],
                "state_changes": [
                    "Q5 Rating 1–5 displayed",
                    "Q5 is required",
                ],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_02",
        },
        {
            "scenario_id": "SC-012",
            "scenario_name": "Q5 score 4–5 → Q6 skipped, advance to Q35",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent on Q5 (Member Rewards), 1 area selected",
            "when": "Score 5 selected, Next clicked",
            "then": {
                "url": None,
                "visible_text": [
                    "Anything else on your mind? We'd love to hear it."
                ],
                "hidden_text": [],
                "state_changes": [
                    "Q6 improvement skipped",
                    "Advances to Q35",
                ],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_03",
        },
        {
            "scenario_id": "SC-013",
            "scenario_name": "Q5 score 1–3 → Q6 improvement shown",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent on Q5 (Member Rewards)",
            "when": "Score 2 selected, Next clicked",
            "then": {
                "url": None,
                "visible_text": [
                    "What would you most like us to improve about Member Rewards?"
                ],
                "hidden_text": [],
                "state_changes": [
                    "Q6 multi-select shown",
                    "Q6 is optional",
                ],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_04",
        },
        {
            "scenario_id": "SC-014",
            "scenario_name": "Q6 selects Others → Q6-1 open field appears",
            "type": "happy_path",
            "priority": "P2",
            "actor": "Survey Respondent",
            "given": "Respondent on Q6 (Member Rewards improvement)",
            "when": "Respondent checks 'Others'",
            "then": {
                "url": None,
                "visible_text": ["Something else — please specify"],
                "hidden_text": [],
                "state_changes": [
                    "Q6-1 open text field appears",
                    "Q6-1 is optional",
                ],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_05",
        },
        {
            "scenario_id": "SC-015",
            "scenario_name": "Team & Staff — Q11 channel question shown before Q12",
            "type": "happy_path",
            "priority": "P2",
            "actor": "Survey Respondent",
            "given": "Respondent selects 'Team & Staff' in Q4 and enters that block",
            "when": "Block loads",
            "then": {
                "url": None,
                "visible_text": [
                    "Referring to Team & Staff, How did you reach our team? (Phone call / In person)"
                ],
                "hidden_text": [],
                "state_changes": [
                    "Q11 multi-select shown before Q12 rating",
                    "Q11 is optional",
                ],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_06",
        },
        {
            "scenario_id": "SC-016",
            "scenario_name": "Team & Staff — Q11=In-person AND Q12 score 1–3 → Q14 on-site improvement shown",
            "type": "edge_case",
            "priority": "P2",
            "actor": "Survey Respondent",
            "given": "Respondent selected In-person in Q11 and scores Q12 at 2",
            "when": "Both dual conditions met, Next clicked",
            "then": {
                "url": None,
                "visible_text": ["What should on-site staff improve the most?"],
                "hidden_text": [],
                "state_changes": ["Q14 shown in addition to Q13"],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_07",
        },
        {
            "scenario_id": "SC-017",
            "scenario_name": "3 areas selected — all 3 conditional blocks shown sequentially before Q35",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent selects 3 areas in Q4 (Member Rewards, Overall Quality, Speed & Timing)",
            "when": "Respondent navigates through each block with score 4–5",
            "then": {
                "url": None,
                "visible_text": [
                    "Anything else on your mind? We'd love to hear it."
                ],
                "hidden_text": [],
                "state_changes": [
                    "Q5, Q7, Q15 shown in sequence",
                    "All improvement questions skipped",
                    "After 3 blocks → Q35",
                ],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_08",
        },
        {
            "scenario_id": "SC-018",
            "scenario_name": "Digital Experience — Q20 search function option → Q20-1 keyword field",
            "type": "edge_case",
            "priority": "P2",
            "actor": "Survey Respondent",
            "given": "Respondent scores Q19=1–3 and opens Q20",
            "when": "Selects 'Offer a better search function'",
            "then": {
                "url": None,
                "visible_text": [
                    "Which keyword did you search for but couldn't find?"
                ],
                "hidden_text": [],
                "state_changes": ["Q20-1 open field appears, optional"],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_09",
        },
        {
            "scenario_id": "SC-019",
            "scenario_name": "Service Availability — Q10 all-locations option → Q10-1 shown",
            "type": "edge_case",
            "priority": "P2",
            "actor": "Survey Respondent",
            "given": "Respondent scores Q9=1–3 and opens Q10",
            "when": "Selects 'Make services available at all locations'",
            "then": {
                "url": None,
                "visible_text": [
                    "Which service is most often unavailable in your area?"
                ],
                "hidden_text": [],
                "state_changes": ["Q10-1 open field appears, optional"],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_10",
        },
        {
            "scenario_id": "SC-020",
            "scenario_name": "Conditional rating required — no answer when area selected",
            "type": "unhappy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent selected Member Rewards in Q4, on Q5 with no rating",
            "when": "Respondent clicks Next",
            "then": {
                "url": None,
                "visible_text": ["กรุณาตอบคำถามนี้"],
                "hidden_text": [],
                "state_changes": [
                    "Inline error below Q5",
                    "Navigation blocked",
                ],
            },
            "tsid": "TS_03",
            "tcid": "TS_03_11",
        },
        {
            "scenario_id": "SC-021",
            "scenario_name": "Back navigation from Q2 — Q1 answer preserved",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent answered Q1=8 and is on Q2",
            "when": "Respondent clicks Back",
            "then": {
                "url": None,
                "visible_text": [
                    "How likely are you to recommend Feedback180 to a friend or colleague?"
                ],
                "hidden_text": [],
                "state_changes": [
                    "Q1 shown",
                    "Score 8 still selected",
                    "Back button absent on Q1",
                ],
            },
            "tsid": "TS_04",
            "tcid": "TS_04_01",
        },
        {
            "scenario_id": "SC-022",
            "scenario_name": "Back navigation from Q5 — Q4 selections preserved",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent selected 2 areas in Q4 and is on Q5",
            "when": "Respondent clicks Back",
            "then": {
                "url": None,
                "visible_text": [
                    "Which areas mattered most in your experience? (Select up to 3)"
                ],
                "hidden_text": [],
                "state_changes": ["Q4 shown with 2 areas still checked"],
            },
            "tsid": "TS_04",
            "tcid": "TS_04_02",
        },
        {
            "scenario_id": "SC-023",
            "scenario_name": "Q1 has no Back button",
            "type": "edge_case",
            "priority": "P2",
            "actor": "Survey Respondent",
            "given": "Respondent is on Q1",
            "when": "Page is rendered",
            "then": {
                "url": None,
                "visible_text": [],
                "hidden_text": [],
                "state_changes": [
                    "Back button is absent on Q1",
                    "Only Next button present",
                ],
            },
            "tsid": "TS_04",
            "tcid": "TS_04_03",
        },
        {
            "scenario_id": "SC-024",
            "scenario_name": "Q35 optional — submit shows Thank You page",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "Respondent on Q35 (TH) with text area empty",
            "when": "Respondent clicks Submit",
            "then": {
                "url": None,
                "visible_text": [
                    "เราขอขอบคุณที่คุณสละเวลา และให้ความคิดเห็นแก่เรา",
                    "ขอบคุณที่ช่วยให้เราพัฒนาประสบการณ์การใช้บริการของคุณให้ดียิ่งขึ้น!",
                ],
                "hidden_text": [],
                "state_changes": [
                    "Thank You page shown",
                    "No further navigation",
                ],
            },
            "tsid": "TS_05",
            "tcid": "TS_05_01",
        },
        {
            "scenario_id": "SC-025",
            "scenario_name": "Full EN happy path — 0 areas, end-to-end",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": "EN survey, Q1=9, skip Q2, Q3=5, 0 areas in Q4",
            "when": "Skip Q35 and submit",
            "then": {
                "url": None,
                "visible_text": ["เราขอขอบคุณที่คุณสละเวลา"],
                "hidden_text": [],
                "state_changes": ["Thank You page displayed"],
            },
            "tsid": "TS_05",
            "tcid": "TS_05_02",
        },
        {
            "scenario_id": "SC-026",
            "scenario_name": "Full TH happy path — 1 area, score 1–3, Others filled",
            "type": "happy_path",
            "priority": "P1",
            "actor": "Survey Respondent",
            "given": (
                "Switch to TH, Q1=3, skip Q2, Q3=4, select Member Rewards, "
                "Q5=2, Q6 with Others, fill Q6-1"
            ),
            "when": "Reach Q35, enter comment, submit",
            "then": {
                "url": None,
                "visible_text": [
                    "เราขอขอบคุณที่คุณสละเวลา และให้ความคิดเห็นแก่เรา",
                    "ขอบคุณที่ช่วยให้เราพัฒนาประสบการณ์การใช้บริการของคุณให้ดียิ่งขึ้น!",
                ],
                "hidden_text": [],
                "state_changes": [
                    "All TH text throughout",
                    "Thank You page in TH",
                ],
            },
            "tsid": "TS_05",
            "tcid": "TS_05_03",
        },
    ],
}

# ── Paths ─────────────────────────────────────────────────────────────────
PROJECT_ROOT = Path(__file__).parent.parent
TEMPLATE_PATH = PROJECT_ROOT / "templates" / "Test_Case_Template.xlsx"


# ── Helpers ───────────────────────────────────────────────────────────────

def build_test_steps(ac):
    steps = []
    step_num = 1
    steps.append(f"{step_num}. {ac['given']}")
    step_num += 1
    when_parts = [p.strip() for p in ac["when"].replace(", ", "\n").split("\n") if p.strip()]
    for part in when_parts:
        steps.append(f"{step_num}. {part}")
        step_num += 1
    return "\n".join(steps)


def build_expected_result(ac):
    parts = []
    then = ac["then"]
    for txt in then.get("visible_text", []):
        parts.append(f'- Display: "{txt}"')
    for txt in then.get("hidden_text", []):
        parts.append(f'- NOT displayed: "{txt}"')
    for sc in then.get("state_changes", []):
        parts.append(f"- {sc}")
    if then.get("url"):
        parts.append(f"- Navigate to: {then['url']}")
    return "\n".join(parts)


def extract_test_data(ac):
    matches = re.findall(r"(?:Q\d+[=\-]\d+|score\s+\d+|'[^']+?'|\"[^\"]+?\")", ac["when"])
    return ", ".join(matches) if matches else ""


def get_pn(ac):
    return "P" if ac["type"] == "happy_path" else "N"


# ── Main ──────────────────────────────────────────────────────────────────

def main():
    meta = BA_OUTPUT["meta"]
    criteria = BA_OUTPUT["acceptance_criteria"]

    feature_name = meta.get("feature_name", "Project")
    safe_name = re.sub(
        r"[^A-Za-z0-9_]", "",
        feature_name.replace(" ", "_").replace("—", "_").replace("–", "_"),
    )
    safe_name = re.sub(r"_+", "_", safe_name).strip("_")
    output_path = PROJECT_ROOT / "input" / f"{safe_name}_TestCase.xlsx"

    if not TEMPLATE_PATH.exists():
        print(f"ERROR: template not found: {TEMPLATE_PATH}")
        raise SystemExit(1)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(str(TEMPLATE_PATH), str(output_path))
    print(f"Copied template → {output_path}")

    wb = load_workbook(str(output_path))
    ws_info = wb["PROJECT_INFO"]
    ws_sum = wb["SUMMARY"]
    ws_tcm = wb["TCM"]

    # ── PROJECT_INFO ──────────────────────────────────────────────────────
    today = datetime.now().strftime("%d %b %Y")
    project_fields = {
        5: meta.get("feature_id", "F-001"),
        6: meta.get("feature_name", ""),
        7: f"{meta.get('module', '')} UAT",
        8: "Central",
        9: "",
        10: today,
        11: "Sprint 1",
        12: f"{safe_name}_TestResult.pdf",
    }
    for row_num, val in project_fields.items():
        ws_info.cell(row=row_num, column=3, value=val)

    # ── Collect unique TSIDs ──────────────────────────────────────────────
    seen_tsids = []
    tsid_descriptions = {}
    for ac in criteria:
        tsid = ac["tsid"]
        if tsid not in seen_tsids:
            seen_tsids.append(tsid)
            tsid_descriptions[tsid] = ac.get("scenario_name", tsid)

    # ── SUMMARY sheet ─────────────────────────────────────────────────────
    merges_to_remove = [m for m in list(ws_sum.merged_cells.ranges) if m.min_row >= 5]
    for m in merges_to_remove:
        ws_sum.unmerge_cells(str(m))

    for r in range(5, 30):
        for c in range(2, 13):
            ws_sum.cell(row=r, column=c).value = None

    for i, tsid in enumerate(seen_tsids):
        row = 5 + i
        ws_sum.cell(row=row, column=2, value=tsid)
        ws_sum.cell(row=row, column=3, value=tsid_descriptions[tsid])
        ws_sum.cell(row=row, column=4).value = f'=COUNTIFS(TCM!A:A,B{row},TCM!C:C,"<>")'
        ws_sum.cell(row=row, column=5).value = f'=COUNTIFS(TCM!A:A,B{row},TCM!J:J,"Pass")'
        ws_sum.cell(row=row, column=6).value = f'=COUNTIFS(TCM!A:A,B{row},TCM!J:J,"Fail")'
        ws_sum.cell(row=row, column=7).value = f'=COUNTIFS(TCM!A:A,B{row},TCM!J:J,"In-Progress")'
        ws_sum.cell(row=row, column=8).value = f'=COUNTIFS(TCM!A:A,B{row},TCM!J:J,"Block")'
        ws_sum.cell(row=row, column=9).value = f'=COUNTIFS(TCM!A:A,B{row},TCM!J:J,"Cancel")'
        ws_sum.cell(row=row, column=10).value = f'=IFERROR((E{row}/(D{row}-I{row}))*100,"-")'

    total_row = 5 + len(seen_tsids)
    ws_sum.cell(row=total_row, column=2, value="TOTAL")
    for col_idx in [4, 5, 6, 7, 8, 9]:
        col_letter = get_column_letter(col_idx)
        ws_sum.cell(row=total_row, column=col_idx).value = (
            f"=SUM({col_letter}5:{col_letter}{total_row - 1})"
        )
    ws_sum.cell(row=total_row, column=10).value = (
        f'=IFERROR((E{total_row}/(D{total_row}-I{total_row}))*100,"-")'
    )

    crit_row = total_row + 2
    ws_sum.cell(row=crit_row, column=2, value="SIT EXIT CRITERIA")
    ws_sum.cell(row=crit_row + 1, column=2, value="• Execution 100% complete")
    ws_sum.cell(row=crit_row + 2, column=2, value="• SIT pass at 90% of Test Case")
    ws_sum.cell(row=crit_row + 3, column=2, value="• Critical/High Severity Defect are 0%")

    # ── TCM sheet ─────────────────────────────────────────────────────────
    merges_to_remove = [
        m for m in list(ws_tcm.merged_cells.ranges) if 5 <= m.min_row < 45
    ]
    for m in merges_to_remove:
        ws_tcm.unmerge_cells(str(m))

    for r in range(5, 45):
        for c in range(1, 13):
            ws_tcm.cell(row=r, column=c).value = None

    ref_styles = {}
    for c in range(1, 13):
        ref_cell = ws_tcm.cell(row=5, column=c)
        ref_styles[c] = {
            "font": copy(ref_cell.font) if ref_cell.font else None,
            "border": copy(ref_cell.border) if ref_cell.border else None,
            "alignment": copy(ref_cell.alignment) if ref_cell.alignment else None,
        }

    odd_fill = copy(ws_tcm.cell(row=5, column=1).fill)
    even_fill = copy(ws_tcm.cell(row=6, column=1).fill)

    prev_tsid = None
    for idx, ac in enumerate(criteria):
        row = 5 + idx
        tsid = ac["tsid"]

        ws_tcm.cell(row=row, column=1, value=tsid)
        if tsid != prev_tsid:
            ws_tcm.cell(row=row, column=2, value=tsid_descriptions.get(tsid, ""))
            prev_tsid = tsid

        ws_tcm.cell(row=row, column=3, value=ac["tcid"])
        ws_tcm.cell(row=row, column=4, value=ac["given"])
        ws_tcm.cell(row=row, column=5, value=extract_test_data(ac))
        ws_tcm.cell(row=row, column=6, value=ac["scenario_name"])
        ws_tcm.cell(row=row, column=7, value=build_test_steps(ac))
        ws_tcm.cell(row=row, column=8, value=build_expected_result(ac))
        ws_tcm.cell(row=row, column=9, value=get_pn(ac))
        ws_tcm.cell(row=row, column=10, value="Not Start")

        row_fill = odd_fill if (idx % 2 == 0) else even_fill
        for c in range(1, 13):
            cell = ws_tcm.cell(row=row, column=c)
            if ref_styles[c]["font"]:
                cell.font = ref_styles[c]["font"]
            if ref_styles[c]["border"]:
                cell.border = ref_styles[c]["border"]
            if ref_styles[c]["alignment"]:
                cell.alignment = ref_styles[c]["alignment"]
            cell.fill = row_fill

    for r in range(5, 5 + len(criteria)):
        ws_tcm.row_dimensions[r].height = 42 if r <= 10 else 37.95

    wb.save(str(output_path))
    print(f"TCM generated: {output_path}")
    print(f"Total test cases: {len(criteria)}")
    print(f"TSIDs: {', '.join(seen_tsids)}")


if __name__ == "__main__":
    main()
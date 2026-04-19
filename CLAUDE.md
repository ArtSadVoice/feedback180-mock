# MOCK — Demo Pipeline

## Purpose
โปรเจคนี้ใช้สำหรับ **ทดสอบ full pipeline แบบ end-to-end** โดยไม่กระทบ project จริง
ข้อมูลทั้งหมดเป็น mock — ห้ามใช้เป็น production report

## Project info
- **Project ID**: mock-demo
- **Cloned from**: BAY — VoCSurvey
- **Hub path**: `feedback180-mock` (registered ใน Hub `config.json`)

## Quick Run — 4 Scenarios

```bash
# Manual Testing — ผ่านทั้งหมด (100%)
./tests/mockup/run_mock.sh --scenario manual-pass

# Manual Testing — มี fail + not-start (67%)
./tests/mockup/run_mock.sh --scenario manual-fail

# Full Pipeline (Playwright) — ผ่าน (95%)
./tests/mockup/run_mock.sh --scenario e2e-pass

# Full Pipeline (Playwright) — มี fail (50%)
./tests/mockup/run_mock.sh --scenario e2e-fail
```

### Options เสริม
```bash
--no-send   # generate report เท่านั้น ไม่ส่ง email
--clean     # ลบ output + mock logs ก่อนรัน
```

## Scenarios

| Scenario | Type | TCs | Pass | Fail | N/S | Rate | Email |
|---|---|---|---|---|---|---|---|
| `manual-pass` | manual-testing | 10 | 10 | 0 | 0 | 100% | ✅ PASSED |
| `manual-fail` | manual-testing | 12 | 8 | 3 | 1 | 67% | ❌ FAILED + failed TCs |
| `e2e-pass` | full-pipeline | 10 | 10 | 0 | 0 | 95%* | ✅ PASSED |
| `e2e-fail` | full-pipeline | 10 | 5 | 5 | 0 | 50%* | ❌ FAILED |

> \* pass rate ของ e2e คำนวณจาก run_history (Playwright runs) ไม่ใช่ TCM

## Pipeline stages (per scenario)

```
M0  create_mock_tcm.py --scenario <name>  → input/TCM_MOCK_<name>.xlsx
M1  ba_output_mock_*.json                 → logs/
M2  run_history_*.json                    → Hub run_history.json  (e2e only)
M3  distribution.json project_type        → manual-testing | full-pipeline
M4  python scripts/generate_report.py     → output/Project_TestResult_*.docx
M5  python scripts/send_report.py         → Email
```

## Key folders

| Path | หน้าที่ |
|------|---------|
| `input/` | Excel TCM (สร้างโดย create_mock_tcm.py — mock เท่านั้น) |
| `output/` | Word report output |
| `logs/` | ba_output mock JSON |
| `tests/mockup/run_mock.sh` | Entry point หลัก |
| `tests/mockup/data/` | Mock data files + Excel generator |

## Mock data files

| ไฟล์ | ใช้กับ scenario |
|------|----------------|
| `ba_output_manual_pass.json` | manual-pass, e2e-pass |
| `ba_output_manual_fail.json` | manual-fail, e2e-fail |
| `run_history_e2e_pass.json` | e2e-pass |
| `run_history_e2e_fail.json` | e2e-fail |
| `create_mock_tcm.py` | ทุก scenario (รับ `--scenario` flag) |

## ปรับแต่ง mock data

แก้ข้อมูลได้ที่ `tests/mockup/data/create_mock_tcm.py` ในส่วน `SCENARIOS` dict:
- เพิ่ม/ลด TCs ต่อ suite
- เปลี่ยน status (Pass / Fail / Not Start)
- เปลี่ยนชื่อ project, sprint, sign-off

แล้วรัน `run_mock.sh --scenario <name>` ได้เลย

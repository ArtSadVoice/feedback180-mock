#!/usr/bin/env bash
# run_mock.sh — Full pipeline mock สำหรับ feedback180-mock
#
# Usage:
#   ./tests/mockup/run_mock.sh --scenario manual-pass
#   ./tests/mockup/run_mock.sh --scenario manual-fail
#   ./tests/mockup/run_mock.sh --scenario e2e-pass
#   ./tests/mockup/run_mock.sh --scenario e2e-fail
#   ./tests/mockup/run_mock.sh --scenario e2e-pass --no-send
#   ./tests/mockup/run_mock.sh --scenario manual-fail --clean
#
# Scenarios:
#   manual-pass  → Manual Testing, 10 TCs, 100% pass  → Email ✅ PASSED
#   manual-fail  → Manual Testing, 12 TCs, 67%  fail  → Email ❌ FAILED + failed TCs
#   e2e-pass     → Full Pipeline,  10 TCs, 95%  pass  → Email ✅ PASSED
#   e2e-fail     → Full Pipeline,  10 TCs, 60%  fail  → Email ❌ FAILED

set -e
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
MOCK_DIR="$ROOT/tests/mockup/data"
HUB_DIR="$ROOT/../feedback180-hub"
DIST="$ROOT/docs/distribution.json"

SCENARIO=""
SEND=true
CLEAN=false

# ── Parse args ────────────────────────────────────────────────────────────────
while [[ $# -gt 0 ]]; do
  case "$1" in
    --scenario) SCENARIO="$2"; shift 2 ;;
    --no-send)  SEND=false; shift ;;
    --clean)    CLEAN=true; shift ;;
    *) echo "Unknown arg: $1"; shift ;;
  esac
done

if [ -z "$SCENARIO" ]; then
  echo ""
  echo "Usage: ./tests/mockup/run_mock.sh --scenario <scenario>"
  echo ""
  echo "  Scenarios:"
  echo "    manual-pass   Manual Testing — 10 TCs, 100% pass"
  echo "    manual-fail   Manual Testing — 12 TCs,  67% pass (3 fail, 1 not-start)"
  echo "    e2e-pass      Full Pipeline  — 10 TCs,  95% pass"
  echo "    e2e-fail      Full Pipeline  — 10 TCs,  60% pass (4 fail)"
  echo ""
  exit 1
fi

# ── Map scenario → data files + project_type ──────────────────────────────────
case "$SCENARIO" in
  manual-pass)
    PROJECT_TYPE="manual-testing"
    BA_FILE="$MOCK_DIR/ba_output_manual_pass.json"
    RH_FILE=""   # ไม่ใช้ run_history สำหรับ manual
    ;;
  manual-fail)
    PROJECT_TYPE="manual-testing"
    BA_FILE="$MOCK_DIR/ba_output_manual_fail.json"
    RH_FILE=""
    ;;
  e2e-pass)
    PROJECT_TYPE="full-pipeline"
    BA_FILE="$MOCK_DIR/ba_output_manual_pass.json"  # TCM data (suites)
    RH_FILE="$MOCK_DIR/run_history_e2e_pass.json"
    ;;
  e2e-fail)
    PROJECT_TYPE="full-pipeline"
    BA_FILE="$MOCK_DIR/ba_output_manual_fail.json"  # TCM with failures
    RH_FILE="$MOCK_DIR/run_history_e2e_fail.json"
    ;;
  *)
    echo "❌ Unknown scenario: $SCENARIO"
    exit 1
    ;;
esac

# ── Header ────────────────────────────────────────────────────────────────────
echo ""
echo "╔══════════════════════════════════════════╗"
echo "║  MOCK — Demo Pipeline  [$SCENARIO]"
echo "╚══════════════════════════════════════════╝"
echo "   Type : $PROJECT_TYPE"
echo "   Send : $SEND"

# ── Clean (optional) ──────────────────────────────────────────────────────────
if [ "$CLEAN" = true ]; then
  echo ""
  echo "▶ [CLEAN] ลบ output + mock logs"
  rm -f "$ROOT/output/"*.docx
  rm -f "$ROOT/logs/ba_output_mock_"*.json
  echo "   ✅ cleaned"
fi

# ── M0: Generate mock Excel TCM → input/ ─────────────────────────────────────
echo ""
echo "▶ [M0] Generate mock TCM Excel → input/"
python3 "$MOCK_DIR/create_mock_tcm.py" --scenario "$SCENARIO" 2>&1 | sed 's/^/   /'

# ── M1: Inject ba_output → logs/ ─────────────────────────────────────────────
echo ""
echo "▶ [M1] Inject ba_output → logs/"
TS=$(date +%Y%m%d_%H%M%S)
cp "$BA_FILE" "$ROOT/logs/ba_output_mock_${TS}.json"
echo "   ✅ logs/ba_output_mock_${TS}.json"

# ── M2: Inject run_history → Hub (e2e only) ───────────────────────────────────
if [ -n "$RH_FILE" ]; then
  echo ""
  echo "▶ [M2] Inject run_history → Hub"
  HIST="$HUB_DIR/run_history.json"
  python3 - <<EOF
import json
from pathlib import Path

new_runs  = json.loads(Path("$RH_FILE").read_text())
hist_path = Path("$HIST")
existing  = json.loads(hist_path.read_text()) if hist_path.exists() else []
existing  = [r for r in existing if not (r.get("project_id")=="mock-demo" and r.get("trigger")=="mock-run")]
merged    = existing + new_runs
hist_path.write_text(json.dumps(merged, ensure_ascii=False, indent=2))
print(f"   ✅ run_history.json — {len(new_runs)} mock runs injected ({len(merged)} total)")
EOF
else
  echo ""
  echo "⏭  [M2] Skip run_history (manual-testing)"
fi

# ── M3: Set project_type ──────────────────────────────────────────────────────
echo ""
echo "▶ [M3] Set project_type → $PROJECT_TYPE"
python3 -c "
import json; from pathlib import Path
d = json.loads(Path('$DIST').read_text())
d['project_type'] = '$PROJECT_TYPE'
Path('$DIST').write_text(json.dumps(d, ensure_ascii=False, indent=2))
print('   ✅ distribution.json updated')
"

# ── M4: Generate Word Report ──────────────────────────────────────────────────
echo ""
echo "▶ [M4] Generate Word report"
cd "$ROOT"
python3 scripts/generate_report.py 2>&1 | sed 's/^/   /'

# ── M5: Send Report ───────────────────────────────────────────────────────────
if [ "$SEND" = true ]; then
  echo ""
  echo "▶ [M5] Send report → email"
  python3 scripts/send_report.py --channel email 2>&1 | sed 's/^/   /'
else
  echo ""
  echo "⏭  [M5] Skip send (--no-send)"
fi

echo ""
echo "╔══════════════════════════════════════════╗"
echo "║  ✅ Mock [$SCENARIO] complete             ║"
echo "╚══════════════════════════════════════════╝"
echo ""

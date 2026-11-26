"""
Tracer Summary - optional COMMAND-LINE mode.
The normal way to use the tool is run.bat, which opens the web interface.

    python cli.py "TRACER.MCH.NADA.NOV.26.xlsx"  --out "TRACER SUMMARY.xlsx"

Reads ONE workbook, finds every Nursing Tracer worksheet in it, and fills the
internal template  templates/tracer_summary_template.xlsx  (never modified).
"""
import argparse
import hashlib
import os
import sys
from pathlib import Path

from core import duplicate_units, write_and_validate
from excel_utils import fmt_pct
from summary_writer import LAYOUT_PER_UNIT
from tracer_processor import process_workbook

TEMPLATE_PATH = Path(__file__).resolve().parent / "templates" / "tracer_summary_template.xlsx"


def _sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def run_cli(argv):
    try:  # Windows consoles may not support the check-mark characters
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="Export a Tracer Summary from one multi-worksheet tracer workbook")
    ap.add_argument("workbook")
    ap.add_argument("--out", default="TRACER SUMMARY.xlsx")
    a = ap.parse_args(argv)

    if os.path.abspath(a.out) in (os.path.abspath(a.workbook), os.path.abspath(TEMPLATE_PATH)):
        print("ERROR: the output file must not overwrite the workbook or the template.")
        return 2
    before = _sha256(TEMPLATE_PATH)
    wb = process_workbook(a.workbook)
    if wb.error:
        print("ERROR:", wb.error)
        return 1
    for name, why in wb.skipped:
        print("Skipped worksheet '%s' — %s" % (name, why))
    ok, failed = [], []
    for i, res in enumerate(wb.tracers, 1):
        print("Processing %d of %d — worksheet '%s'" % (i, len(wb.tracers), res.sheet_name))
        for w in res.warnings:
            print("  WARNING:", w)
        if not res.ok:
            for e in res.errors:
                print("  ERROR:", e)
            failed.append(res)
            continue
        print("  ✓ Unit: %s · Final score: %s · %d findings" % (res.unit, fmt_pct(res.final_score), len(res.findings)))
        ok.append(res)
    for unit, rs in duplicate_units(ok).items():
        print("WARNING: unit '%s' appears in several worksheets: %s" % (unit, ", ".join(r.sheet_name for r in rs)))
    if not ok:
        print("No tracer worksheet could be processed.")
        return 1
    _, checks = write_and_validate(str(TEMPLATE_PATH), ok, a.out, layout=LAYOUT_PER_UNIT, log=print)
    same = _sha256(TEMPLATE_PATH) == before
    print(("  ✓ " if same else "  ✗ FAILED: ") + "Internal template unchanged")
    passed = sum(1 for p, _ in checks if p) + (1 if same else 0)
    print("\n%d units exported, %d worksheet(s) with errors, %d skipped. Checks: %d/%d passed. Output: %s"
          % (len(ok), len(failed), len(wb.skipped), passed, len(checks) + 1, a.out))
    return 0 if not failed and passed == len(checks) + 1 else 1


if __name__ == "__main__":
    sys.exit(run_cli(sys.argv[1:]))

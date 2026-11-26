"""
Tracer Summary - optional COMMAND-LINE mode.
The normal way to use the tool is run.bat, which opens the web interface.

    python cli.py "TRACER.NOV.26.xlsx" "TRACER.DEC.26.xlsx"  --out "TRACER SUMMARY.xlsx"

Reads one or more workbooks, finds every Nursing Tracer worksheet in each, and fills ONE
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
    ap = argparse.ArgumentParser(description="Export ONE Tracer Summary from one or more multi-worksheet tracer workbooks")
    ap.add_argument("workbooks", nargs="+")
    ap.add_argument("--out", default="TRACER SUMMARY.xlsx")
    a = ap.parse_args(argv)

    if os.path.abspath(a.out) in [os.path.abspath(w) for w in a.workbooks] + [os.path.abspath(TEMPLATE_PATH)]:
        print("ERROR: the output file must not overwrite a workbook or the template.")
        return 2
    before = _sha256(TEMPLATE_PATH)
    ok, failed, n_skipped, opened = [], [], 0, 0
    for path in a.workbooks:
        name = os.path.basename(path)
        wb = process_workbook(path)
        if wb.error:
            print("ERROR: %s — %s" % (name, wb.error))
            failed.append(name)
            continue
        opened += 1
        print("Workbook: %s — %d tracer worksheet(s), %d skipped" % (name, len(wb.tracers), len(wb.skipped)))
        for sheet, why in wb.skipped:
            print("  Skipped worksheet '%s' — %s" % (sheet, why))
        n_skipped += len(wb.skipped)
        for res in wb.tracers:
            print("  Worksheet '%s'" % res.sheet_name)
            for w in res.warnings:
                print("    WARNING:", w)
            if not res.ok:
                for e in res.errors:
                    print("    ERROR:", e)
                failed.append("%s › %s" % (name, res.sheet_name))
                continue
            print("    ✓ Unit: %s · Final score: %s · %d findings" % (res.unit, fmt_pct(res.final_score), len(res.findings)))
            ok.append(res)
    for unit, rs in duplicate_units(ok).items():
        print("NOTE: unit '%s' appears in several worksheets: %s" % (unit, ", ".join(r.sheet_name for r in rs)))
    if not ok:
        print("No tracer worksheet could be processed.")
        return 1
    _, checks = write_and_validate(str(TEMPLATE_PATH), ok, a.out, layout=LAYOUT_PER_UNIT, log=print)
    same = _sha256(TEMPLATE_PATH) == before
    print(("  ✓ " if same else "  ✗ FAILED: ") + "Internal template unchanged")
    passed = sum(1 for p, _ in checks if p) + (1 if same else 0)
    print("\n%d file(s), %d workbook(s) processed, %d units exported, %d error(s), %d non-tracer worksheet(s) skipped. "
          "Checks: %d/%d passed. Output: %s"
          % (len(a.workbooks), opened, len(ok), len(failed), n_skipped, passed, len(checks) + 1, a.out))
    return 0 if not failed and passed == len(checks) + 1 else 1


if __name__ == "__main__":
    sys.exit(run_cli(sys.argv[1:]))

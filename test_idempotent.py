"""Run: python test_idempotent.py <tracker.xlsx> <daily_export.xlsx> [export_sheet]
Runs the update twice on the same export; the 2nd run must add and change nothing."""
import sys, tempfile, os
from update_tracker import run_update

tracker, export = sys.argv[1], sys.argv[2]
sheet = sys.argv[3] if len(sys.argv) > 3 else None
with tempfile.TemporaryDirectory() as d:
    r1 = run_update(tracker, export, os.path.join(d, "a"), "2026-12-18", export_sheet=sheet)
    r2 = run_update(r1["out_tracker"], export, os.path.join(d, "b"), "2026-12-18", export_sheet=sheet)
    print("run 1:", r1["stats"]); print("run 2:", r2["stats"])
    assert r2["stats"]["new"] == 0 and r2["stats"]["status_changed"] == 0, "NOT idempotent"
    print("OK - second run added and changed nothing")

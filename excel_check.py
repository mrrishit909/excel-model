"""Step 4: open the workbook in real Microsoft Excel (macOS, via AppleScript) and compare its answers.

    ./venv/bin/python excel_check.py

verify.py uses `formulas`, a Python re-implementation of Excel. This asks Excel itself: it opens a copy,
switches the scenario 1 -> 2 -> 3, recalculates, reads the outputs, and closes the copy without saving.
Writes results/excel_check.json. Needs Microsoft Excel for Mac; skip it anywhere else.
"""
import json
import shutil
import subprocess
import tempfile
from pathlib import Path

HERE = Path(__file__).parent
CELLS = {"per_share": ("DCF", "C17"), "enterprise_value": ("DCF", "C11"), "fy2030_revenue": ("Forecast", "H6"),
         "fy2030_fcf": ("Forecast", "H16"), "checks": ("Checks", "C3")}


def ask_excel(path):
    reads = "\n".join(f'set out to out & "{k}=" & (value of range "{ref}" of worksheet "{sheet}" of wb) & "|"'
                      for k, (sheet, ref) in CELLS.items())
    script = f'''
tell application "Microsoft Excel"
    open POSIX file "{path}"
    delay 3
    set wb to active workbook
    set out to ""
    repeat with s in {{1, 2, 3}}
        set value of range "C4" of worksheet "Inputs" of wb to s
        calculate full
        {reads}
        set out to out & linefeed
    end repeat
    close wb saving no
    return out
end tell'''
    return subprocess.run(["osascript", "-e", script], capture_output=True, text=True, check=True).stdout


def main():
    expected = json.loads((HERE / "results" / "verify.json").read_text())["scenarios"]
    with tempfile.TemporaryDirectory() as tmp:
        copy = Path(tmp) / "costco_model_check.xlsx"
        shutil.copy(HERE / "costco_model.xlsx", copy)
        raw = ask_excel(copy)
    out = {}
    for name, line in zip(["Base", "Upside", "Downside"], raw.strip().splitlines()):
        got = dict(part.split("=", 1) for part in line.strip("|").split("|"))
        assert got["checks"] == "ALL CHECKS PASS", (name, got["checks"])
        for k in ["per_share", "enterprise_value", "fy2030_revenue", "fy2030_fcf"]:
            v = float(got[k])
            assert abs(v - expected[name][k]) <= 1e-9 * abs(expected[name][k]), (name, k, v, expected[name][k])
        out[name] = {k: (float(v) if k != "checks" else v) for k, v in got.items()}
    (HERE / "results" / "excel_check.json").write_text(json.dumps(out, indent=2) + "\n")
    print("OK: Microsoft Excel agrees with verify.py in all 3 scenarios: " +
          ", ".join(f"{k} ${v['per_share']:.2f}" for k, v in out.items()))


if __name__ == "__main__":
    main()

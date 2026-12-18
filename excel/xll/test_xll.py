"""Excel test of the XLL add-in (`excel/xll/`) against the shared table of formulas.

Usage, on Windows, with the flake's `packages.x86_64-windows.env` (for pywin32) and `xll`:

    python excel\\xll\\test_xll.py XLL OUTDIR

XLL is `spreadsheet-torch.xll` (in the `xll` package's output). Needs desktop Excel, activated,
and nothing else: no VBA, no Trust Center setting. Starts its own Excel through COM, loads the
add-in with `Application.RegisterXLL`, then, like excel/xlwings/test_xlwings.py: writes the
table's data and formulas, recalculates, saves to OUTDIR (where Excel lets it), and checks every
result, and Excel's own FORECAST and RSQ beside them; and that a Python exception gives #VALUE!, with its message from
`TORCH_ERROR()` (the add-in's last error).

Exit status: 0 all as expected, 1 a formula gave the wrong result, 2 Excel could not be used
(not installed, not activated, the add-in not loadable, or no answer within the time limit).
"""

import os
import sys
import threading
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tests"))
from formulas import TABLE, check  # noqa: E402

TIMEOUT = int(os.environ.get("EXCEL_TEST_TIMEOUT", "300"))
# #VALUE! as COM gives a cell's error value
XL_VALUE_ERROR = -2146826273


class ExcelUnusable(Exception):
    pass


def report_unusable(why):
    print(f"EXCEL NOT USABLE: {why}", file=sys.stderr)
    sys.stderr.flush()


def timed_out():
    # From the timer's thread, with the main one stuck in a COM call: no unwinding.
    report_unusable(f"no answer from Excel in {TIMEOUT}s")
    os._exit(2)


def formula(function, args):
    return f"={function}({','.join(args)})"


def main(xll, outdir):
    xll = Path(xll).resolve()
    outdir = Path(outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    timer = threading.Timer(TIMEOUT, timed_out)
    timer.daemon = True
    timer.start()

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    try:
        # A new Excel of our own, not one the user has open.
        app = win32com.client.DispatchEx("Excel.Application")
    except Exception as e:
        raise ExcelUnusable(f"cannot start Excel through COM: {e}")
    failures = []
    try:
        app.Visible = False
        app.DisplayAlerts = False
        try:
            book = app.Workbooks.Add()
        except Exception as e:
            raise ExcelUnusable(f"Excel would not make a workbook (not activated?): {e}")
        if not app.RegisterXLL(str(xll)):
            raise ExcelUnusable(f"Excel would not load {xll}")
        sheet = book.Worksheets(1)

        for col, values in TABLE["data"].items():
            for row, v in enumerate(values, start=1):
                sheet.Range(f"{col}{row}").Value = v
        for i, case in enumerate(TABLE["cases"], start=1):
            sheet.Range(f"G{i}").Formula = formula(case["function"], case["args"])
            if "builtin" in case:
                sheet.Range(f"H{i}").Formula = formula(case["builtin"], case["args"])
        sheet.Range("J1").Formula = "=TORCH_ERROR()"
        # A Python exception: #VALUE! in the cell, its message from TORCH_ERROR()
        bad = "=TORCH_COSSIM(A1:A5,A1:A4)"
        sheet.Range("G20").Formula = bad
        app.CalculateFull()

        for i, case in enumerate(TABLE["cases"], start=1):
            got = sheet.Range(f"G{i}").Value
            line = f"{sheet.Range(f'G{i}').Formula:40} = {got!r}"
            if (why := check(case, got)):
                failures.append(why)
            if "builtin" in case:
                builtin = sheet.Range(f"H{i}").Value
                line += f"   ({case['builtin']}: {builtin!r})"
                if (why := check(case, builtin)):
                    failures.append(f"built-in {why}")
            print(line)
        # TORCH_ERROR() is volatile: recalculated after the bad formula, it shows its error
        sheet.Range("G20").Calculate()
        sheet.Range("J1").Calculate()
        got, error = sheet.Range("G20").Value, sheet.Range("J1").Value
        print(f"{bad:40} = {got!r}   (TORCH_ERROR(): {error!r})")
        if got != XL_VALUE_ERROR or "ranges differ in size" not in str(error):
            failures.append(f"{bad}: expected #VALUE! and TORCH_ERROR() saying why")
        try:
            # .xlsx: the functions are the add-in's, no macros to keep
            book.SaveAs(str(outdir / "formulas-xll.xlsx"), FileFormat=51)
        except Exception as e:
            print(f"(could not save the workbook: {e})")
        book.Close(SaveChanges=False)
    finally:
        app.Quit()
        timer.cancel()

    if failures:
        print("FAILED:", *failures, sep="\n  ")
        sys.exit(1)
    print(f"all {len(TABLE['cases'])} formulas as expected")


if __name__ == "__main__":
    try:
        main(*sys.argv[1:])
    except ExcelUnusable as e:
        report_unusable(e)
        sys.exit(2)

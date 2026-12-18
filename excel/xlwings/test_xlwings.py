"""Excel test of the xlwings UDFs against the shared table of formulas.

Usage, on Windows, with the flake's `packages.x86_64-windows.env`:

    python excel\\xlwings\\test_xlwings.py OUTDIR

Needs desktop Excel, activated, with "Trust access to the VBA project object model" on
(xlwings writes the UDFs' VBA wrappers). Makes a workbook with `xlwings quickstart` in OUTDIR,
points its `xlwings.conf` sheet at spreadsheet_torch_xl and this Python, imports the UDFs, then,
like calc/test_calc.py: writes the table's data and formulas, saves, recalculates, and checks
every result, and Excel's own FORECAST and RSQ beside them.

Exit status: 0 all as expected, 1 a formula gave the wrong result, 2 Excel could not be used
(not installed, not activated, VBA access not trusted, or no answer within the time limit;
unactivated, Excel starts but opens no workbook).
"""

import os
import subprocess
import sys
import threading
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tests"))
from formulas import TABLE, check  # noqa: E402

# Excel unactivated may sit at a dialog no one sees: give up rather than hang.
TIMEOUT = int(os.environ.get("EXCEL_TEST_TIMEOUT", "300"))


class ExcelUnusable(Exception):
    pass


def report_unusable(why):
    print(
        f"EXCEL NOT USABLE: {why}\n"
        "This test needs desktop Excel, installed and activated, with Trust Center > Macro "
        "Settings > 'Trust access to the VBA project object model' on. Until then this failure "
        "is expected; it says nothing about the UDFs.",
        file=sys.stderr,
    )
    sys.stderr.flush()


def excel_unusable(why):
    # Raised, so that the `finally` below quits the Excel it started.
    raise ExcelUnusable(why)


def timed_out():
    # From the timer's thread, with the main one stuck in a COM call: no unwinding.
    report_unusable(f"no answer from Excel in {TIMEOUT}s")
    os._exit(2)


def formula(function, args):
    # Range.Formula is in English syntax, arguments separated by ','.
    return f"={function}({','.join(args)})"


def main(outdir):
    outdir = Path(outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    timer = threading.Timer(TIMEOUT, timed_out)
    timer.daemon = True
    timer.start()

    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        win32com.client.Dispatch("Excel.Application").Quit()
    except Exception as e:
        excel_unusable(f"cannot start Excel through COM: {e}")

    import xlwings as xw

    project = outdir / "demo"
    if not project.exists():
        subprocess.run(
            [sys.executable, "-c", "from xlwings.cli import main; main()", "quickstart", "demo"],
            cwd=outdir,
            check=True,
        )

    app = xw.App(visible=False, add_book=False)
    failures = []
    try:
        try:
            book = app.books.open(str(project / "demo.xlsm"))
        except Exception as e:
            # What unactivated Excel answers: "cannot access the file", for any file.
            excel_unusable(f"Excel would not open {project / 'demo.xlsm'}: {e}")
        names = [s.name for s in book.sheets]
        conf = book.sheets["xlwings.conf"] if "xlwings.conf" in names else book.sheets.add("xlwings.conf")
        conf.range("A1").value = [
            ["Interpreter_Win", sys.executable],
            ["UDF Modules", "spreadsheet_torch_xl"],
        ]
        sheet = book.sheets[0]
        try:
            # What the add-in's "Import Functions" button does.
            app.api.Run("ImportPythonUDFs")
        except Exception as e:
            excel_unusable(f"importing the UDFs failed (VBA access not trusted?): {e}")

        for col, values in TABLE["data"].items():
            sheet.range(f"{col}1").options(transpose=True).value = values
        for i, case in enumerate(TABLE["cases"], start=1):
            sheet.range(f"G{i}").formula = formula(case["function"], case["args"])
            if "builtin" in case:
                sheet.range(f"H{i}").formula = formula(case["builtin"], case["args"])
        app.calculate()
        book.save(str(outdir / "formulas.xlsm"))

        for i, case in enumerate(TABLE["cases"], start=1):
            got = sheet.range(f"G{i}").value
            line = f"{sheet.range(f'G{i}').formula:40} = {got!r}"
            if (why := check(case, got)):
                failures.append(why)
            if "builtin" in case:
                builtin = sheet.range(f"H{i}").value
                line += f"   ({case['builtin']}: {builtin!r})"
                if (why := check(case, builtin)):
                    failures.append(f"built-in {why}")
            print(line)
        book.close()
    finally:
        app.quit()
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

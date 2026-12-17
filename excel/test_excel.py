"""Excel test of the xlwings UDFs against the shared table of formulas. NOT YET RUN.

Usage (on Windows, with desktop Excel activated and the xlwings add-in installed, see
README.md): python test_excel.py WORKBOOK.xlsm OUTDIR

WORKBOOK.xlsm is one made by `xlwings quickstart` (it carries the xlwings VBA module), with
UDF_MODULES set to spreadsheet_torch_xl. Like calc/test_calc.py: imports the UDFs, writes the
table's data and formulas, saves to OUTDIR, recalculates, and checks every result.
"""

import sys
from pathlib import Path

import xlwings as xw

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tests"))
from formulas import TABLE, check  # noqa: E402


def formula(function, args):
    # Range.Formula is in English syntax, arguments separated by ','.
    return f"={function}({','.join(args)})"


def main(workbook, outdir):
    outdir = Path(outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    app = xw.App(visible=False, add_book=False)
    try:
        book = app.books.open(workbook)
        # What the add-in's "Import Functions" button does.
        app.api.Run("ImportPythonUDFs")
        sheet = book.sheets[0]
        for col, values in TABLE["data"].items():
            sheet.range(f"{col}1").options(transpose=True).value = values
        for i, case in enumerate(TABLE["cases"], start=1):
            sheet.range(f"G{i}").formula = formula(case["function"], case["args"])
            if "builtin" in case:
                sheet.range(f"H{i}").formula = formula(case["builtin"], case["args"])
        book.save(str(outdir / "formulas.xlsm"))
        app.calculate()

        failures = []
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

    if failures:
        print("FAILED:", *failures, sep="\n  ")
        sys.exit(1)
    print(f"all {len(TABLE['cases'])} formulas as expected")


if __name__ == "__main__":
    main(*sys.argv[1:])

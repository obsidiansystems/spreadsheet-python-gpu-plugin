"""Headless test of the Calc add-in against the shared table of formulas.

Usage: test_calc.py OXT OUTDIR. Installs the extension into a fresh user profile, then
in a headless soffice: writes the table's data and formulas into a new spreadsheet, saves it as
OUTDIR/formulas.ods, closes it, loads it again, recalculates, and checks every result against
the table (and against Calc's own function, where the table names one). Needs LibreOffice's
`soffice` and `unopkg` on PATH, its `program/` directory on PYTHONPATH (for `uno`), and
PyTorch importable by the Python LibreOffice embeds.
"""

import os
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import uno
from com.sun.star.beans import PropertyValue

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tests"))
from formulas import TABLE, check  # noqa: E402


def props(**kw):
    out = []
    for k, v in kw.items():
        p = PropertyValue()
        p.Name, p.Value = k, v
        out.append(p)
    return tuple(out)


def formula(function, args):
    # Calc's API formula syntax separates arguments with ';'.
    return f"={function}({';'.join(args)})"


def main(oxt, outdir):
    outdir = Path(outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    profile = Path(tempfile.mkdtemp(prefix="lo-profile-"))
    env_arg = f"-env:UserInstallation={profile.as_uri()}"

    subprocess.run(["unopkg", "add", "--suppress-license", env_arg, oxt], check=True)
    subprocess.run(["unopkg", "list", env_arg], check=True)

    pipe = f"spreadsheet-torch-{os.getpid()}"
    office = subprocess.Popen(
        ["soffice", env_arg, "--headless", "--invisible", "--norestore", "--nologo",
         f"--accept=pipe,name={pipe};urp;StarOffice.ComponentContext"]
    )
    try:
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", local)
        for _ in range(120):
            try:
                ctx = resolver.resolve(
                    f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
                break
            except Exception:
                if office.poll() is not None:
                    raise SystemExit(f"soffice exited with {office.returncode}")
                time.sleep(0.5)
        else:
            raise SystemExit("soffice did not start listening within a minute")
        desktop = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", ctx)

        ods = outdir / "formulas.ods"
        doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0,
                                           props(Hidden=True))
        sheet = doc.Sheets.getByIndex(0)
        for col, values in TABLE["data"].items():
            for row, v in enumerate(values, start=1):
                sheet.getCellRangeByName(f"{col}{row}").setValue(v)
        for i, case in enumerate(TABLE["cases"], start=1):
            sheet.getCellRangeByName(f"G{i}").setFormula(
                formula(case["function"], case["args"]))
            if "builtin" in case:
                sheet.getCellRangeByName(f"H{i}").setFormula(
                    formula(case["builtin"], case["args"]))
        doc.storeToURL(ods.as_uri(), props(FilterName="calc8"))
        doc.close(True)

        doc = desktop.loadComponentFromURL(ods.as_uri(), "_blank", 0, props(Hidden=True))
        doc.calculateAll()
        sheet = doc.Sheets.getByIndex(0)
        failures = []
        for i, case in enumerate(TABLE["cases"], start=1):
            cell = sheet.getCellRangeByName(f"G{i}")
            got = cell.getString() if case["expected"] is None else cell.getValue()
            err = cell.getError()
            local = cell.getPropertyValue("FormulaLocal")
            line = f"{local:40} = {got!r}"
            if err:
                failures.append(f"{cell.getFormula()}: error {err}")
            elif (why := check(case, got)):
                failures.append(why)
            if "builtin" in case:
                builtin = sheet.getCellRangeByName(f"H{i}").getValue()
                line += f"   ({case['builtin']}: {builtin!r})"
                if (why := check(case, builtin)):
                    failures.append(f"built-in {why}")
            print(line)
        doc.close(True)
    finally:
        try:
            desktop.terminate()
        except Exception:
            pass
        try:
            office.wait(timeout=30)
        except subprocess.TimeoutExpired:
            office.kill()

    if failures:
        print("FAILED:", *failures, sep="\n  ")
        sys.exit(1)
    print(f"all {len(TABLE['cases'])} formulas as expected")


if __name__ == "__main__":
    main(*sys.argv[1:])

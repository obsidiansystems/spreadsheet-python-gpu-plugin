# Excel through xlwings

`spreadsheet_torch_xl.py` makes the core's functions xlwings UDFs, under the same names as in
Calc (`TORCH_DEVICE`, `TORCH_COSSIM`, `TORCH_FORECAST`, `TORCH_RSQ`). xlwings needs desktop
Excel on Windows. Not yet run end to end: Excel 2024 is activated on the Windows machine
(the XLL test passes in it), and the machine now has the VBA access trust setting this
route needs, but the xlwings test itself has not been run there yet.

## Loading it

With the flake's `packages.x86_64-windows.env` (PyTorch, xlwings, the core and this module), or
any Python environment with them:

1. `xlwings addin install` installs the xlwings Excel add-in.
2. In Excel, *Trust Center → Macro Settings → Trust access to the VBA project object model*
   (xlwings writes the UDFs' VBA wrappers).
3. `xlwings quickstart demo` makes `demo/demo.xlsm`; in it, or in the add-in's ribbon tab, set
   `UDF Modules` to `spreadsheet_torch_xl` and `PYTHONPATH` to this directory, and the
   interpreter to that environment's `python.exe`.
4. *Import Functions* on the xlwings ribbon tab. Then `=TORCH_DEVICE()` in a cell.

## Testing it

`python excel\xlwings\test_xlwings.py OUT` makes its own workbook in `OUT` (steps 3 and
4 above, done for it), and checks the UDFs against `tests/formulas.json`, the same table
the Calc check uses.  Only step 2 is needed first. Exit status 2, with `EXCEL NOT USABLE:
...`, means Excel could not be used: not activated (it then starts but opens no workbook),
or VBA access not trusted.

For Excel without VBA, xlwings or any Trust Center setting, see the native add-in, `excel/xll/`.

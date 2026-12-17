# Excel front-end

`spreadsheet_torch_xl.py` makes the core's functions xlwings UDFs, under the same names as in
Calc (`TORCH_DEVICE`, `TORCH_COSSIM`, `TORCH_FORECAST`, `TORCH_RSQ`). xlwings needs desktop
Excel on Windows. Not yet tried: Excel is not activated on the Windows machine yet.

## Loading it

In a Python environment with PyTorch, xlwings, and the core (`pip install ./core`, or the
repkgs-built environment once there is one):

1. `xlwings addin install` installs the xlwings Excel add-in.
2. In Excel, *Trust Center → Macro Settings → Trust access to the VBA project object model*
   (xlwings writes the UDFs' VBA wrappers).
3. `xlwings quickstart demo` makes `demo/demo.xlsm`; in it, or in the add-in's ribbon tab, set
   `UDF Modules` to `spreadsheet_torch_xl` and `PYTHONPATH` to this directory, and the
   interpreter to that environment's `python.exe`.
4. *Import Functions* on the xlwings ribbon tab. Then `=TORCH_DEVICE()` in a cell.

## Testing it

`python test_excel.py demo\demo.xlsm out` checks the UDFs against `../tests/formulas.json`,
the same table the Calc check uses, and keeps the workbook in `out/`.

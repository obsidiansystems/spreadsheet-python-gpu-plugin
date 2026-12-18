# Excel front-end

`spreadsheet_torch_xl.py` makes the core's functions xlwings UDFs, under the same names as in
Calc (`TORCH_DEVICE`, `TORCH_COSSIM`, `TORCH_FORECAST`, `TORCH_RSQ`). xlwings needs desktop
Excel on Windows. Not yet tried: Excel is not activated on the Windows machine yet, and there
the test stops with `EXCEL NOT USABLE`.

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

`python excel\test_excel.py OUT` makes its own workbook in `OUT` (steps 3 and 4 above, done for
it), and checks the UDFs against `tests/formulas.json`, the same table the Calc check uses.
Only step 2 is needed first. Exit status 2, with `EXCEL NOT USABLE: ...`, means Excel could not
be used: not activated (it then starts but opens no workbook), or VBA access not trusted.

## The native add-in (XLL)

`xll/` is the same four functions as an XLL, Excel's native add-in format, which needs neither
VBA nor xlwings nor any Trust Center setting: `spreadsheet-torch.xll` (one C file) registers
the functions when Excel loads it and runs CPython inside Excel's process, importing the core
(and PyTorch) once, at load. Each call converts its arguments (numbers, text, empty cells, a
range as a list of rows, as xlwings hands them) and calls the core; a Python exception gives
`#VALUE!`, and `TORCH_ERROR()` shows the last one (`TORCH_COSSIM: ValueError: ranges differ
in size: 5 and 4`, say), or why Python could not start.

It finds Python through `spreadsheet-torch.ini` beside it, which the Nix build writes: repkgs'
cpython (its `python314.dll` is loaded at run time, through the stable ABI and Python 3.14's
configuration API, so the XLL is built against neither Python's headers nor its import
library) and the site-packages of the core, PyTorch, NumPy and their dependencies. The
functions are registered as not thread-safe: Excel calls them on its main thread only.
Python is never finalized (PyTorch does not survive that), so unloading the add-in and loading
it again reuses the running interpreter.

Loading it, with `nix build .#packages.x86_64-windows.xll` (no `env` needed for this):

- once: *File → Options → Add-ins → Manage: Excel Add-ins → Go → Browse*, and
  `result\spreadsheet-torch.xll`; Excel loads it at every start from then on;
- or through COM, as the test does: `Application.RegisterXLL(path)`, for that session only.

`python excel\test_excel_xll.py result\spreadsheet-torch.xll OUT` checks it against
`tests/formulas.json`, and its error path.

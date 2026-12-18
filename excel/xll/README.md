# Excel through a native add-in (XLL)

`excel/xll/` is the same four functions as an XLL, Excel's native add-in format, which
needs neither VBA nor xlwings nor any Trust Center setting: `spreadsheet-torch.xll` (one C
file) registers the functions when Excel loads it and runs CPython inside Excel's process,
importing the core (and PyTorch) once, at load. Each call converts its arguments (numbers,
text, empty cells, a range as a list of rows, as xlwings hands them) and calls the core;
a Python exception gives `#VALUE!`, and `TORCH_ERROR()` shows the last one (`TORCH_COSSIM:
ValueError: ranges differ in size: 5 and 4`, say), or why Python could not start.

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

`python excel\xll\test_xll.py result\spreadsheet-torch.xll OUT` checks it against
`tests/formulas.json`, and its error path.

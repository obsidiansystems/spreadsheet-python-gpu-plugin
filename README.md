# spreadsheet-python-gpu-plugin

Spreadsheet functions backed by Python and the GPU, the same formula giving the same answer in Excel on Windows and in LibreOffice Calc on Windows and Linux, built with Nix, with packages from [repkgs].

This repository is the application only: the functions and their spreadsheet front-ends.
General-purpose software they build on (Python, PyTorch, LibreOffice) is packaged in repkgs, for anything to use, and machines are configured elsewhere (with [WFVM], say), taking this as an input.

For the whole thing end to end, see [example-wfvm-config]: a real Windows machine with an NVIDIA GPU, configured declaratively, which takes this repository as a flake input, installs the Excel add-in and has Excel load it at every start, so `=TORCH_DEVICE()` works in any workbook.

[repkgs]: https://github.com/obsidiansystems/repkgs/tree/windows-slop-fixes
[WFVM]: https://github.com/obsidiansystems/wfvm/tree/repkgs
[example-wfvm-config]: https://github.com/nix-windows/example-wfvm-config

## Layout

- `core/`: the functions themselves, plain Python and PyTorch, independent of any spreadsheet.

- `excel/`: the two Excel front-ends, on Windows (see `excel/README.md`):

  - `excel/xll/`: native, an XLL add-in (C) that runs Python in Excel's own process;
  - `excel/xlwings/`: through xlwings, Python UDFs behind VBA wrappers.

- `calc/`: the LibreOffice Calc front-end, an extension (`.oxt`) in Python over UNO, on Windows and Linux.

- `tests/`: the same formulas in both spreadsheets, compared: `formulas.json`, a table of formulas and the results expected, which the core's tests and every front-end's tests read.

Each front-end has its test beside it (`excel/xll/test_xll.py`, `excel/xlwings/test_xlwings.py`, `calc/test_calc.py`), and the two Excel ones a `README.md`.

## Excel: two front-ends

Both give Excel the same functions under the same names; use one, not both.

- **XLL** (`excel/xll/`, recommended): `spreadsheet-torch.xll`, Excel's own add-in format.
  Excel loads it into its process, and it runs CPython there, calling the core directly.
  No VBA, no xlwings, no Trust Center setting:
  add it under *File → Options → Add-ins* and the functions are there.

- **xlwings** (`excel/xlwings/`): the functions as xlwings UDFs.
  xlwings writes a VBA wrapper for each into the workbook, and the wrapper calls a separate Python process over COM.
  Needs the xlwings add-in and *Trust access to the VBA project object model* turned on, and a macro-enabled workbook;
  each call crosses processes.

## LibreOffice Calc

Calc has one front-end, `calc/`: `spreadsheet-torch.oxt`, a Calc add-in extension.
Like the XLL, it runs in the spreadsheet's own process:
soffice loads its Python component through UNO, in the Python LibreOffice embeds, and that calls the core directly.
It gives Calc the same four functions under the same names, and its test reads the same `tests/formulas.json`.

How it works:

- `calc/src/spreadsheet_torch_calc.py`: the UNO component, a thin wrapper registered as a `com.sun.star.sheet.AddIn` service;
  each method calls the core.

- `calc/idl/XSpreadsheetTorch.idl`: the interface those methods implement, from which Calc learns their argument types (a range arrives as rows of cells).
  LibreOffice's SDK (`unoidl-write`) compiles it, against the office's own types, into `SpreadsheetTorch.rdb`, the type library the extension registers.

- `calc/CalcAddIns.xcu`: each method's worksheet name (`TORCH_DEVICE` and so on), description and parameters, as the Function Wizard shows them.

- The core goes in the extension's `pythonpath/`, which LibreOffice puts on the component's `sys.path`.
  PyTorch does not:
  it must be importable by the Python LibreOffice embeds (on `PYTHONPATH`, say), built for that Python's version.

Building and installing: `nix build .#oxt` gives `result/spreadsheet-torch.oxt`.
Install it with `unopkg add result/spreadsheet-torch.oxt`, or in Calc under *Tools → Extension Manager → Add*, and restart LibreOffice;
the functions are then in the Function Wizard's *Add-In* category.
No macro security setting is involved.

Testing: `nix build .#checks.x86_64-linux.calc` runs `calc/test_calc.py` in a headless soffice.
It installs the extension into a fresh user profile with `unopkg`, writes the table's data and formulas into a new spreadsheet, saves it as `.ods`, closes it, loads it again, recalculates, and checks every result against the table (and against Calc's own function, where the table names one).
`result/results.txt` has the results, `result/formulas.ods` the spreadsheet.

Status per platform:

- Linux: working, with repkgs' LibreOffice, its SDK, and the repkgs CPython it embeds.
  PyTorch still comes from nixpkgs, built for the same Python version (3.14), until repkgs has it for Linux.

- Windows: waits for repkgs' LibreOffice for Windows, in progress.

## The functions

| Formula | Computes | Like |
| --- | --- | --- |
| `TORCH_DEVICE()` | where PyTorch computes: `cpu`, or `cuda: ` and the GPU's name | |
| `TORCH_COSSIM(a, b)` | cosine similarity of two ranges as vectors | |
| `TORCH_FORECAST(x, known_ys, known_xs)` | least-squares linear prediction at `x` | `FORECAST` |
| `TORCH_RSQ(known_ys, known_xs)` | coefficient of determination of that fit | `RSQ` |

Why these: cosine similarity is the everyday operation on embeddings, the thing one would actually want PyTorch in a spreadsheet for, and the regression (`torch.linalg.lstsq`) has a built-in twin in both spreadsheets, so every result can be checked against the spreadsheet's own.
All are deterministic: float64, results rounded to 12 significant digits so the CPU and GPU agree.
CUDA is used when available (`SPREADSHEET_TORCH_DEVICE=cpu` forces the CPU), and `TORCH_DEVICE()` shows which.
Names use `_`, not `.`, because xlwings makes VBA functions.

## Building and testing

On Windows, with Nix there (`x86_64-windows`), from repkgs (branch `windows-slop-fixes`, pinned):

- `nix build .#packages.x86_64-windows.env`: `bin\python.exe` with the core, PyTorch with CUDA, NumPy, pytest, and the xlwings UDFs (`excel/xlwings/`).
  With it:

  - `python -m pytest core\tests`: the core's tests, on CUDA when there is a GPU;

  - `python tests\check_core.py`: the table on the CPU and on CUDA, the two agreeing exactly;

  - `python excel\xlwings\test_xlwings.py OUTDIR`: the table in Excel through xlwings (see `excel/xlwings/README.md`);
    exits 2 with `EXCEL NOT USABLE: ...` while Excel is not activated.

- `nix build .#packages.x86_64-windows.xll`: `spreadsheet-torch.xll`, the native add-in (`excel/xll/`), with the `.ini` beside it naming the Python and packages it runs.
  With the `env` (for pywin32): `python excel\xll\test_xll.py result\spreadsheet-torch.xll OUTDIR`, the table in Excel through the XLL;
  needs nothing of Excel but that it is activated.

- `nix build .#packages.x86_64-windows.core`: the core alone, built by repkgs' Python builder from `core/repkgs/package.nix`.

On Linux, for now:

- `nix build .#core`: the core, its tests run.

- `nix build .#oxt`: `result/spreadsheet-torch.oxt`, its type library compiled by LibreOffice's SDK (`unoidl-write`).

- `nix build .#checks.x86_64-linux.calc`: a headless soffice with the extension installed computes the table's formulas, in a spreadsheet saved as `.ods` and loaded again;
  `result/results.txt` has the results, `result/formulas.ods` the spreadsheet.

- `nix develop`: repkgs' Python (the one LibreOffice embeds, so `uno` imports) with PyTorch and pytest, and repkgs' LibreOffice: `soffice`, `unopkg` and the SDK's `unoidl-write` on PATH.

The extension carries the core (in its `pythonpath/`) but not PyTorch, which must be importable by the Python LibreOffice runs (put it on `PYTHONPATH`).

On Linux, LibreOffice (with its SDK) and the Python it embeds come from repkgs, through the flake's `repkgs` input, as on Windows;
building the extension and the checks takes a Nix with `ca-derivations`, as repkgs' builds are content-addressed.
PyTorch still comes from nixpkgs (the `dev` input), built for the same Python version, until repkgs has it for Linux.
Calc on Windows waits for repkgs' LibreOffice there.

## Status

The native Excel add-in (`excel/xll/`) working on Windows in Excel 2024, on the A10G:
the table through it gives the expected results, in Excel's own process (`excel/xll/test_xll.py`).
Core working on Windows on an NVIDIA A10G (CUDA, results identical to the CPU's) and on Linux (CPU), its pytest suite passing on both;
Calc extension working on Linux.
The xlwings front-end (`excel/xlwings/`) written, untested:
its test is ready; see `excel/xlwings/README.md`.

## License

Licensed under either of the [Apache License, Version 2.0] or the [MIT license], at your option.
Unless you explicitly state otherwise, any contribution intentionally submitted for inclusion in this work, as defined in the Apache-2.0 license, shall be dual licensed as above, without any additional terms or conditions.

[Apache License, Version 2.0]: LICENSE-APACHE
[MIT license]: LICENSE-MIT

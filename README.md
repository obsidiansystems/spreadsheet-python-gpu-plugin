# spreadsheet-python-gpu-demo

Spreadsheet functions backed by Python and the GPU, the same formula giving the same answer in
Excel on Windows and in LibreOffice Calc on Windows and Linux, built with Nix, with packages
from [repkgs](https://github.com/obsidiansystems/repkgs/tree/windows-slop-fixes).

This repository is the application only: the functions and their spreadsheet front-ends.
General-purpose software they build on (Python, PyTorch, LibreOffice) is packaged in repkgs,
for anything to use, and machines are configured elsewhere (with
[WFVM](https://github.com/obsidiansystems/wfvm/tree/repkgs), say), taking this as an input.

## Layout

- `core/`: the functions themselves, plain Python and PyTorch, independent of any spreadsheet.
- `excel/`: the Excel front-end (xlwings UDFs), on Windows, and the tests of both Excel
  front-ends.
- `xll/`: the native Excel front-end, an XLL add-in (C) that runs Python in Excel's own
  process: no VBA, no xlwings.
- `calc/`: the LibreOffice Calc front-end, an extension (`.oxt`) in Python over UNO, on Windows
  and Linux.
- `tests/`: the same formulas in both spreadsheets, compared: `formulas.json`, a table of
  formulas and the results expected, which the core's tests and both front-ends' tests read.

## The functions

| Formula | Computes | Like |
| --- | --- | --- |
| `TORCH_DEVICE()` | where PyTorch computes: `cpu`, or `cuda: ` and the GPU's name | |
| `TORCH_COSSIM(a, b)` | cosine similarity of two ranges as vectors | |
| `TORCH_FORECAST(x, known_ys, known_xs)` | least-squares linear prediction at `x` | `FORECAST` |
| `TORCH_RSQ(known_ys, known_xs)` | coefficient of determination of that fit | `RSQ` |

Why these: cosine similarity is the everyday operation on embeddings, the thing one would
actually want PyTorch in a spreadsheet for, and the regression (`torch.linalg.lstsq`) has a
built-in twin in both spreadsheets, so every result can be checked against the spreadsheet's
own. All are deterministic: float64, results rounded to 12 significant digits so the CPU and
GPU agree. CUDA is used when available (`SPREADSHEET_TORCH_DEVICE=cpu` forces the CPU), and
`TORCH_DEVICE()` shows which. Names use `_`, not `.`, because xlwings makes VBA functions.

## Building and testing

On Windows, with Nix there (`x86_64-windows`), from repkgs (branch `pytorch`, pinned):

- `nix build .#packages.x86_64-windows.env`: `bin\python.exe` with the core, PyTorch with
  CUDA, NumPy, pytest, and the Excel UDFs with xlwings. With it:
  - `python -m pytest core\tests`: the core's tests, on CUDA when there is a GPU;
  - `python tests\check_core.py`: the table on the CPU and on CUDA, the two agreeing exactly;
  - `python excel\test_excel.py OUTDIR`: the table in Excel (see `excel/README.md`); exits 2
    with `EXCEL NOT USABLE: ...` while Excel is not activated.
- `nix build .#packages.x86_64-windows.xll`: `spreadsheet-torch.xll`, the native add-in, with
  the `.ini` beside it naming the Python and packages it runs. With the `env` (for pywin32):
  `python excel\test_excel_xll.py result\spreadsheet-torch.xll OUTDIR`, the table in Excel
  through the XLL; needs nothing of Excel but that it is activated.
- `nix build .#packages.x86_64-windows.core`: the core alone, built by repkgs' Python builder
  from `core/repkgs/package.nix`.

On Linux, for now:

- `nix build .#core`: the core, its tests run.
- `nix build .#oxt`: `result/spreadsheet-torch.oxt`, its type library compiled by LibreOffice's
  SDK (`unoidl-write`).
- `nix build .#checks.x86_64-linux.calc`: a headless soffice with the extension installed
  computes the table's formulas, in a spreadsheet saved as `.ods` and loaded again;
  `result/results.txt` has the results, `result/formulas.ods` the spreadsheet.
- `nix develop`: repkgs' Python (the one LibreOffice embeds, so `uno` imports) with PyTorch and
  pytest, and repkgs' LibreOffice: `soffice`, `unopkg` and the SDK's `unoidl-write` on PATH.

The extension carries the core (in its `pythonpath/`) but not PyTorch, which must be importable
by the Python LibreOffice runs (put it on `PYTHONPATH`).

On Linux, LibreOffice (with its SDK) and the Python it embeds come from repkgs, through the
flake's `repkgs-lo` input (branch `libreoffice-unbundle`, until it is merged); building the
extension and the checks takes a Nix with `ca-derivations`, as repkgs' builds are
content-addressed. PyTorch still comes from nixpkgs (the `dev` input), built for the same Python
version, until repkgs has it for Linux.
Calc on Windows waits for repkgs' LibreOffice there.

## Status

The native Excel add-in (`xll/`) working on Windows in Excel 2024, on the A10G: the table
through it gives the expected results, in Excel's own process (`excel/test_excel_xll.py`).
Core working on Windows on an NVIDIA A10G (CUDA, results identical to the CPU's) and on Linux
(CPU), its pytest suite passing on both; Calc extension working on Linux. Excel front-end
written, untested until Excel is activated on the Windows machine (its test is ready); see
`excel/README.md`.

## License

Licensed under either of the [Apache License, Version 2.0](LICENSE-APACHE) or the
[MIT license](LICENSE-MIT), at your option. Unless you explicitly state otherwise, any
contribution intentionally submitted for inclusion in this work, as defined in the Apache-2.0
license, shall be dual licensed as above, without any additional terms or conditions.

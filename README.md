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
- `excel/`: the Excel front-end (xlwings, or an XLL), on Windows.
- `calc/`: the LibreOffice Calc front-end, an extension (`.oxt`) in Python over UNO, on Windows
  and Linux.
- `tests/`: the same formulas in both spreadsheets, compared.

## Status

Scaffolding only. Prerequisites being built in repkgs: LibreOffice from source (Windows and
Linux); PyTorch next.

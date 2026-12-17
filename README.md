# spreadsheet-python-gpu-demo

**Private.** Spreadsheet functions backed by Python and the GPU, the same formula giving the same
answer in Excel on Windows and in LibreOffice Calc on Windows and Linux, built and deployed with
Nix: packages from [repkgs](https://github.com/obsidiansystems/repkgs/tree/windows-slop-fixes),
machines configured with [WFVM](https://github.com/obsidiansystems/wfvm/tree/repkgs).

Keep what this is for, and anything about who it is for, here and out of the public repos
(repkgs, WFVM, example-wfvm-config): they only get general-purpose packages and features.

## Layout

- `core/`: the functions themselves, plain Python and PyTorch, independent of any spreadsheet.
- `excel/`: the Excel front-end (xlwings, or an XLL), on Windows.
- `calc/`: the LibreOffice Calc front-end, an extension (`.oxt`) in Python over UNO, on Windows
  and Linux.
- `machines/`: WFVM configurations of the test machines (a Windows machine with an NVIDIA GPU,
  where Excel is installed by hand, once).
- `tests/`: the same formulas in both spreadsheets, compared.

## Status

Scaffolding only. Prerequisites being built in repkgs: LibreOffice from source (Windows and
Linux); PyTorch next.

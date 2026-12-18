# Excel front-ends

Two ways to give Excel (desktop, on Windows) the core's functions, under the same names; use one, not both.

- `xll/` (recommended): `spreadsheet-torch.xll`, an XLL, Excel's native add-in format, in C.
  Excel loads it into its own process, and it runs CPython there, calling the core directly.
  Needs no VBA, no xlwings and no Trust Center setting.
  Flake output: `packages.x86_64-windows.xll`.

- `xlwings/`: the functions as xlwings UDFs.
  xlwings writes a VBA wrapper for each into a macro-enabled workbook, and the wrapper calls a separate Python process over COM.
  Needs the xlwings add-in and *Trust access to the VBA project object model*.
  Part of the flake's `packages.x86_64-windows.env`.

Each has its own `README.md` and its test, run against `tests/formulas.json`.

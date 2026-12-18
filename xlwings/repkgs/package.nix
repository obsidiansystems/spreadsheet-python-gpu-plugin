# The xlwings UDF module as a repkgs package, for the flake's `packages.x86_64-windows.env`
# (as core/repkgs/package.nix).
{ package, pkgs }:
package {
  name = "python-spreadsheet-torch-xl";
  version = "0.1.0";
  platforms.os = [ "windows" ];
  platforms.cpu = [ "x86_64" ];
  platforms.abi = [ "msvc" ];
  uses = [ "python" ];
  python.backend = "flit_core";
  python.module = "spreadsheet_torch_xl";
  source = builtins.path {
    name = "spreadsheet-torch-xl-source";
    path = ../.;
    filter = path: _type: !(builtins.elem (baseNameOf path) [ "repkgs" "test_xlwings.py" "README.md" ]);
  };
  dependencies = [
    pkgs.python-spreadsheet-torch
    pkgs.python-xlwings
  ];
}

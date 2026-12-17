# The core as a repkgs package, for the flake's `packages.x86_64-windows`: passed to repkgs'
# set through its `packages` argument, so it is built like repkgs' own Python packages.
{ package, pkgs }:
package {
  name = "python-spreadsheet-torch";
  version = "0.1.0";
  platforms.os = [ "windows" ];
  platforms.cpu = [ "x86_64" ];
  platforms.abi = [ "msvc" ];
  uses = [ "python" ];
  python.backend = "flit_core";
  python.module = "spreadsheet_torch";
  source = builtins.path {
    name = "spreadsheet-torch-source";
    path = ../.;
    filter = path: _type: baseNameOf path != "repkgs";
  };
  dependencies = [ pkgs.python-torch ];
}

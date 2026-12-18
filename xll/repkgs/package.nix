# The Excel add-in (XLL) as a repkgs package, for the flake's `packages.x86_64-windows.xll`
# (passed to repkgs' set through its `packages` argument, as core/repkgs/package.nix).
#
# `$out/spreadsheet-torch.xll`, with `spreadsheet-torch.ini` beside it: where the XLL finds
# Python (repkgs' cpython) and the directories it puts on sys.path (the core, PyTorch, NumPy,
# and what they propagate), as cpython.withPackages finds them for its launcher. One C file,
# built by `cc` as argon2's msvc build is; nothing to configure.
{ package, pkgs }:
let
  python = pkgs.cpython;
  # NumPy: PyTorch warns at import without it
  roots = [
    pkgs.python-spreadsheet-torch
    pkgs.python-numpy
  ];
  # Single-quoted for nu, which reads a Windows store path's backslashes as escapes otherwise.
  # Named in the phase, not as `dependencies`, as withPackages does
  quote = p: "'${p}'";
in
package {
  name = "spreadsheet-torch-xll";
  version = "0.1.0";
  platforms.os = [ "windows" ];
  platforms.cpu = [ "x86_64" ];
  platforms.abi = [ "msvc" ];
  source = builtins.path {
    name = "spreadsheet-torch-xll-source";
    path = ../.;
    filter = path: _type: !(builtins.elem (baseNameOf path) [ "repkgs" "test_xll.py" "README.md" ]);
  };
  phases = [
    {
      name = "xll";
      # No import library: nothing links against the XLL
      run = ''
        mkdir $c.out
        x cc -O2 -Wall -shared -o $"($c.out)/spreadsheet-torch.xll" $"($c.src)/spreadsheet_torch_xll.c" -Wl,/noimplib
      '';
    }
    {
      name = "ini";
      # The interpreter's DLL is python3XY.dll; python3.dll beside it is the stable ABI's
      # forwarder
      run = ''
        let home = ${quote python}
        let dll = (ls $home | get name | where { ($in | path basename) =~ '^python3\d+\.dll$' } | first)
        let sp = (dep-closure [${builtins.concatStringsSep " " (map quote roots)}] | each {|d| files --dirs $"($d.root)/lib/python3*/site-packages" } | flatten)
        [$"home=($home)" $"dll=($dll)"] ++ ($sp | each { $"path=($in)" }) | str join "\n" | save -f $"($c.out)/spreadsheet-torch.ini"
      '';
    }
  ];
  tests.version = false;
}

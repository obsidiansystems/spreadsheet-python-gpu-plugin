{
  description = "Spreadsheet functions backed by Python and the GPU, in Excel and LibreOffice Calc";

  inputs = {
    # Branch `pytorch` (pinned by the lock), for PyTorch, until it is merged into
    # `windows-slop-fixes`.
    repkgs.url = "github:obsidiansystems/repkgs/pytorch";

    # nixpkgs, for development and testing on Linux only, until repkgs has PyTorch and
    # LibreOffice for Linux. It is repkgs' own nixpkgs, so the lock has a single one.
    dev.follows = "repkgs/nixpkgs";
  };

  outputs =
    { repkgs, dev, ... }:
    let
      # Windows: everything from repkgs, built on Windows (Nix there calls itself
      # x86_64-windows), for the MSVC ABI, which PyTorch's wheel is.
      windows = import repkgs {
        system = "x86_64-windows";
        platform = "x86_64-windows-msvc";
        packages = {
          python-spreadsheet-torch = ./core/repkgs;
          python-spreadsheet-torch-xl = ./excel/repkgs;
          spreadsheet-torch-xll = ./xll/repkgs;
        };
      };

      # Linux: nixpkgs, for now.
      system = "x86_64-linux";
      pkgs = dev.legacyPackages.${system};
      python = pkgs.python3;

      core = python.pkgs.callPackage ./core { };

      oxt = pkgs.callPackage ./calc { inherit core; };
    in
    {
      packages.x86_64-windows = {
        core = windows.python-spreadsheet-torch;
        # spreadsheet-torch.xll: the native Excel add-in, running Python and the core in Excel.
        xll = windows.spreadsheet-torch-xll;
        # bin/python: the core, PyTorch with CUDA, NumPy (for PyTorch, which warns without it),
        # the Excel UDFs with xlwings, and pytest for the core's tests.
        env = windows.cpython.withPackages {
          name = "spreadsheet-torch-env";
          packages = [
            windows.python-spreadsheet-torch
            windows.python-numpy
            windows.python-spreadsheet-torch-xl
            windows.python-pytest
          ];
          platforms.os = [ "windows" ];
        };
      };

      packages.${system} = {
        inherit core oxt;
        default = oxt;
      };

      checks.${system} = {
        inherit core;
        calc = pkgs.callPackage ./calc/check.nix {
          inherit oxt;
          # The Python LibreOffice embeds, which PyTorch must be built for.
          python = pkgs.libreoffice.unwrapped.python.withPackages (ps: [
            ps.torch
            # Else PyTorch warns at import, into the results.
            ps.numpy
          ]);
        };
      };

      devShells.${system}.default = pkgs.mkShell {
        packages = [
          (python.withPackages (ps: [
            ps.torch
            ps.pytest
          ]))
          pkgs.libreoffice
          pkgs.zip
        ];
      };
    };
}

{
  description = "Spreadsheet functions backed by Python and the GPU, in Excel and LibreOffice Calc";

  inputs = {
    # Branch `pytorch` (pinned by the lock), for PyTorch, until it is merged into
    # `windows-slop-fixes`.
    repkgs.url = "github:obsidiansystems/repkgs/pytorch";

    # Branch `libreoffice-unbundle`, for LibreOffice on Linux with its SDK (unoidl-write), until
    # it is merged. Its builds are content-addressed (ca-derivations).
    repkgs-lo.url = "github:obsidiansystems/repkgs/libreoffice-unbundle";
    repkgs-lo.inputs.nixpkgs.follows = "repkgs/nixpkgs";

    # nixpkgs, for development and testing on Linux only, until repkgs has PyTorch and
    # LibreOffice for Linux. It is repkgs' own nixpkgs, so the lock has a single one.
    dev.follows = "repkgs/nixpkgs";
  };

  outputs =
    {
      repkgs,
      repkgs-lo,
      dev,
      ...
    }:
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

      # Linux: LibreOffice (and the Python it embeds) from repkgs; PyTorch and the rest from
      # nixpkgs, for now.
      system = "x86_64-linux";
      pkgs = dev.legacyPackages.${system};
      python = pkgs.python3;
      linux = import repkgs-lo { inherit system; };
      inherit (linux) libreoffice;

      core = python.pkgs.callPackage ./core { };

      oxt = pkgs.callPackage ./calc { inherit core libreoffice; };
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
          inherit oxt libreoffice;
          # runs the test, which imports `uno`: the Python LibreOffice embeds
          python = linux.cpython314;
          # PyTorch for the add-in in soffice: nixpkgs', for the same Python version (3.14), until
          # repkgs has it for Linux
          torch = pkgs.python314.withPackages (ps: [
            ps.torch
            # Else PyTorch warns at import, into the results.
            ps.numpy
          ]);
        };
      };

      devShells.${system}.default =
        let
          program = "${libreoffice}/lib/libreoffice/program";
          # PyTorch and pytest for the Python LibreOffice embeds: nixpkgs', built for the same
          # Python version, as in the Calc check
          site = pkgs.python314.withPackages (ps: [
            ps.torch
            ps.numpy
            ps.pytest
          ]);
        in
        pkgs.mkShell {
          # repkgs' Python is the shell's python3, so that `uno` (built for it) imports; soffice,
          # unopkg and the SDK's unoidl-write are in lib/libreoffice, not bin
          packages = [
            linux.cpython314
            pkgs.zip
          ];
          env = {
            PYTHONPATH = "${program}:${site}/${site.sitePackages}";
            URE_BOOTSTRAP = "vnd.sun.star.pathname:${program}/fundamentalrc";
          };
          # the core, for `pytest core/tests` from the checkout
          shellHook = ''
            export PATH=${program}:${libreoffice}/lib/libreoffice/sdk/bin:$PATH
            export PYTHONPATH=$PWD/core/src:$PYTHONPATH
          '';
        };
    };
}

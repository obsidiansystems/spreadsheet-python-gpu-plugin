{
  description = "Spreadsheet functions backed by Python and the GPU, in Excel and LibreOffice Calc";

  inputs = {
    repkgs.url = "github:obsidiansystems/repkgs/windows-slop-fixes";

    # nixpkgs, for development and testing on Linux only, until repkgs has the pieces: PyTorch
    # (repkgs branch `pytorch`) and LibreOffice (being built). It is repkgs' own nixpkgs, so the
    # lock has a single one. Once repkgs has them, the outputs below take them from repkgs.
    dev.follows = "repkgs/nixpkgs";
  };

  outputs =
    { dev, ... }:
    let
      system = "x86_64-linux";
      pkgs = dev.legacyPackages.${system};
      python = pkgs.python3;

      core = python.pkgs.callPackage ./core { };

      oxt = pkgs.callPackage ./calc { inherit core; };
    in
    {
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

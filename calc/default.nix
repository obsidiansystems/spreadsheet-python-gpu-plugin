{
  lib,
  stdenvNoCC,
  zip,
  core,
}:

# The Calc extension. It carries the core package in pythonpath/, which LibreOffice puts on
# the add-in's `sys.path`; PyTorch it does not carry, but takes from the Python environment.
#
# The type library is the IDL itself: nixpkgs' LibreOffice is built with `--disable-odk`, so
# there is no `unoidl-write` to compile it to binary form, and LibreOffice reads `.idl` files as
# type libraries just the same. With repkgs' LibreOffice, `unoidl-write` replaces the copy.
stdenvNoCC.mkDerivation {
  pname = "spreadsheet-torch-calc";
  inherit (core) version;

  src = lib.fileset.toSource {
    root = ./.;
    fileset = lib.fileset.unions [
      ./description.xml
      ./META-INF
      ./CalcAddIns.xcu
      ./idl
      ./src
    ];
  };

  nativeBuildInputs = [ zip ];

  buildPhase = ''
    runHook preBuild
    mkdir -p ext/pythonpath
    cp -r description.xml META-INF CalcAddIns.xcu src/spreadsheet_torch_calc.py ext/
    cp idl/XSpreadsheetTorch.idl ext/SpreadsheetTorch.idl
    cp -r ${core.src}/core/src/spreadsheet_torch ext/pythonpath/
    # zip stores mtimes, and cannot store any before 1980.
    find ext -exec touch -d 1980-01-02T00:00:00Z {} +
    (cd ext && zip -r -X -D ../spreadsheet-torch.oxt .)
    runHook postBuild
  '';

  installPhase = ''
    runHook preInstall
    install -D -m 644 spreadsheet-torch.oxt $out/spreadsheet-torch.oxt
    runHook postInstall
  '';
}

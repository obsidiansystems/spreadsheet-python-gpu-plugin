{
  lib,
  runCommand,
  makeFontsConf,
  dejavu_fonts,
  libreoffice,
  python,
  torch,
  oxt,
}:

# calc/test_calc.py in a headless soffice: the add-in against tests/formulas.json. The
# results, and the spreadsheet they came from, are kept in $out.
let
  program = "${libreoffice}/lib/libreoffice/program";
in
runCommand "spreadsheet-torch-calc-check"
  {
    src = lib.fileset.toSource {
      root = ../.;
      fileset = lib.fileset.unions [
        ./test_calc.py
        ../tests
      ];
    };
    # soffice and unopkg, and the Python that runs the test
    nativeBuildInputs = [ python ];
    env = {
      # `uno` for the test itself, and PyTorch for the add-in in soffice's Python.
      PYTHONPATH = "${program}:${torch}/${torch.sitePackages}";
      URE_BOOTSTRAP = "vnd.sun.star.pathname:${program}/fundamentalrc";
      # the office looks for fonts through fontconfig; the build has none of the machine's
      FONTCONFIG_FILE = makeFontsConf { fontDirectories = [ dejavu_fonts ]; };
      # Calc's warnings would bury the results.
      SAL_LOG = "-WARN";
    };
  }
  ''
    export HOME=$TMPDIR
    export PATH=${program}:$PATH
    mkdir -p $out
    python3 $src/calc/test_calc.py ${oxt}/spreadsheet-torch.oxt $out | tee $out/results.txt
  ''

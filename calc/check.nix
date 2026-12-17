{
  lib,
  runCommand,
  libreoffice,
  python,
  oxt,
}:

# calc/test_calc.py in a headless soffice: the add-in against tests/formulas.json. The
# results, and the spreadsheet they came from, are kept in $out.
runCommand "spreadsheet-torch-calc-check"
  {
    src = lib.fileset.toSource {
      root = ../.;
      fileset = lib.fileset.unions [
        ./test_calc.py
        ../tests
      ];
    };
    nativeBuildInputs = [
      libreoffice
      python
    ];
    # `uno` for the test itself, and PyTorch for the add-in in soffice's Python.
    env = {
      PYTHONPATH = "${libreoffice.unwrapped}/lib/libreoffice/program:${python}/${python.sitePackages}";
      URE_BOOTSTRAP = "vnd.sun.star.pathname:${libreoffice.unwrapped}/lib/libreoffice/program/fundamentalrc";
      # Calc's warnings would bury the results.
      SAL_LOG = "-WARN";
    };
  }
  ''
    export HOME=$TMPDIR
    mkdir -p $out
    python $src/calc/test_calc.py ${oxt}/spreadsheet-torch.oxt $out | tee $out/results.txt
  ''

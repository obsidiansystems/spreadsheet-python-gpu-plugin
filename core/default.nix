{
  lib,
  buildPythonPackage,
  flit-core,
  torch,
  pytestCheckHook,
}:

buildPythonPackage {
  pname = "spreadsheet-torch";
  version = "0.1.0";
  pyproject = true;

  # The tests read the shared table of formulas in ../tests.
  src = lib.fileset.toSource {
    root = ../.;
    fileset = lib.fileset.unions [
      ./.
      ../tests/formulas.json
    ];
  };
  sourceRoot = "source/core";

  build-system = [ flit-core ];
  dependencies = [ torch ];

  nativeCheckInputs = [ pytestCheckHook ];
  pythonImportsCheck = [ "spreadsheet_torch" ];
}

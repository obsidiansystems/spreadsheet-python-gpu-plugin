{
  description = "Spreadsheet functions backed by Python and the GPU, in Excel and LibreOffice Calc";

  inputs = {
    wfvm.url = "github:obsidiansystems/wfvm/repkgs";
    # WFVM's repkgs, so the machines' configurations and the packages here are one build
    repkgs.follows = "wfvm/repkgs";
  };

  outputs =
    { wfvm, repkgs, ... }:
    {
      # to come: the core (core/), its Excel and Calc front-ends (excel/, calc/), and the test
      # machines' WFVM configurations (machines/), for x86_64-windows and x86_64-linux
    };
}

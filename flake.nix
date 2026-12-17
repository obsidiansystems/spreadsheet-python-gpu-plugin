{
  description = "Spreadsheet functions backed by Python and the GPU, in Excel and LibreOffice Calc";

  inputs = {
    repkgs.url = "github:obsidiansystems/repkgs/windows-slop-fixes";
  };

  outputs =
    { repkgs, ... }:
    {
      # to come: the core (core/) and its Excel and Calc front-ends (excel/, calc/), for
      # x86_64-windows and x86_64-linux
    };
}

"""The Calc add-in: the functions of spreadsheet_torch as worksheet functions.

Their worksheet names, descriptions and parameters are in CalcAddIns.xcu; this is
only the UNO component, a thin wrapper. The core package ships next to it, in the
extension's pythonpath/; PyTorch comes from the Python environment.
"""

import unohelper
from com.sun.star.lang import XServiceInfo
from org.nixwindows.spreadsheettorch import XSpreadsheetTorch

import spreadsheet_torch as st

IMPLEMENTATION_NAME = "org.nixwindows.spreadsheettorch.SpreadsheetTorch"
SERVICE_NAMES = ("com.sun.star.sheet.AddIn",)


class SpreadsheetTorch(unohelper.Base, XSpreadsheetTorch, XServiceInfo):
    def __init__(self, ctx):
        self.ctx = ctx

    # XSpreadsheetTorch: the names are the programmatic ones in CalcAddIns.xcu.

    def device(self):
        return st.DEVICE()

    def cossim(self, a, b):
        return st.COSSIM(a, b)

    def forecast(self, x, knownYs, knownXs):
        return st.FORECAST(x, knownYs, knownXs)

    def rsq(self, knownYs, knownXs):
        return st.RSQ(knownYs, knownXs)

    # XServiceInfo

    def getImplementationName(self):
        return IMPLEMENTATION_NAME

    def supportsService(self, name):
        return name in SERVICE_NAMES

    def getSupportedServiceNames(self):
        return SERVICE_NAMES


g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(SpreadsheetTorch, IMPLEMENTATION_NAME, SERVICE_NAMES)

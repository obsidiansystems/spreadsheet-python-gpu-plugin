"""The Excel front-end: the functions of spreadsheet_torch as xlwings UDFs.

xlwings turns each into a VBA function of the same name (so no dots in names: the
underscores are shared with Calc, for the same formula in both). Ranges arrive as
lists of rows (`ndim=2`), empty cells as `None`, which the core skips.
"""

import xlwings as xw

import spreadsheet_torch as st


@xw.func
def TORCH_DEVICE():
    """Where PyTorch computes: cuda (and the GPU's name) or cpu."""
    return st.DEVICE()


@xw.func
@xw.arg("a", ndim=2, doc="The first vector.")
@xw.arg("b", ndim=2, doc="The second vector, of the same size.")
def TORCH_COSSIM(a, b):
    """Cosine similarity of two ranges taken as vectors."""
    return st.COSSIM(a, b)


@xw.func
@xw.arg("x", doc="Where to predict.")
@xw.arg("known_ys", ndim=2, doc="The observed values.")
@xw.arg("known_xs", ndim=2, doc="Where they were observed.")
def TORCH_FORECAST(x, known_ys, known_xs):
    """Linear-regression prediction at x, fitted by least squares, like FORECAST."""
    return st.FORECAST(x, known_ys, known_xs)


@xw.func
@xw.arg("known_ys", ndim=2, doc="The observed values.")
@xw.arg("known_xs", ndim=2, doc="Where they were observed.")
def TORCH_RSQ(known_ys, known_xs):
    """Coefficient of determination of that fit, like RSQ."""
    return st.RSQ(known_ys, known_xs)

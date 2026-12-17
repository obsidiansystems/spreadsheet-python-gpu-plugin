import json
import math
from pathlib import Path

import pytest

import spreadsheet_torch as st

TABLE = json.loads((Path(__file__).parents[2] / "tests" / "formulas.json").read_text())


def column(ref):
    """The data of a range like ``B1:B5`` in the shared table, as a column of rows."""
    first, last = ref.split(":")
    rows = range(int(first[1:]) - 1, int(last[1:]))
    return [[TABLE["data"][first[0]][r]] for r in rows]


def arg(a):
    return column(a) if ":" in a else float(a)


@pytest.mark.parametrize(
    "case", [c for c in TABLE["cases"] if c["expected"] is not None], ids=lambda c: c["function"]
)
def test_shared_table(case):
    fn = getattr(st, case["function"].removeprefix("TORCH_"))
    got = fn(*map(arg, case["args"]))
    assert math.isclose(got, case["expected"], rel_tol=TABLE["rel_tol"])


def test_device_reported():
    assert st.DEVICE() == "cpu" or st.DEVICE().startswith("cuda: ")


def test_flatten_skips_empty_cells():
    assert st.flatten([[1, None], ["", 2.5], 3]) == [1.0, 2.0 + 0.5, 3.0]


def test_size_mismatch():
    with pytest.raises(ValueError):
        st.COSSIM([1, 2], [1, 2, 3])


def test_forecast_rows_or_columns():
    assert st.FORECAST(3, [[1, 2]], [[1], [2]]) == 3.0

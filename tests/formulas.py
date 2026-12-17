"""The shared table of formulas, ``formulas.json``, for the front-ends' tests."""

import json
import math
from pathlib import Path

TABLE = json.loads((Path(__file__).with_name("formulas.json")).read_text())


def check(case, got) -> str | None:
    """``None`` if ``got`` is what ``case`` expects, else why not."""
    want = case["expected"]
    if want is None:
        return None
    if not isinstance(got, (int, float)) or not math.isclose(got, want, rel_tol=TABLE["rel_tol"]):
        return f"{case['function']}({', '.join(case['args'])}): expected {want!r}, got {got!r}"
    return None

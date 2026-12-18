"""Spreadsheet functions computed with PyTorch.

Every function takes what a spreadsheet hands an add-in -- scalars, and ranges
as lists (of rows, possibly nested) of numbers -- and returns a scalar, so the
front-ends (``calc/``, ``excel/xlwings/``, ``excel/xll/``) are thin wrappers.
Computation is in float64, on CUDA when available and on the CPU otherwise;
results are rounded to 12 significant digits so the CPU and the GPU agree
with each other and with the expected values in ``tests/formulas.json``.
"""

from __future__ import annotations

import math
from typing import Iterable

import torch

__all__ = ["device", "set_device", "DEVICE", "COSSIM", "FORECAST", "RSQ", "flatten"]

_device: torch.device | None = None


def device() -> torch.device:
    """The device computations run on: CUDA if available, else the CPU.

    ``SPREADSHEET_TORCH_DEVICE`` (e.g. ``cpu``) overrides the choice.
    """
    global _device
    if _device is None:
        import os

        forced = os.environ.get("SPREADSHEET_TORCH_DEVICE")
        if forced:
            _device = torch.device(forced)
        elif torch.cuda.is_available():
            _device = torch.device("cuda")
        else:
            _device = torch.device("cpu")
    return _device


def set_device(name: str | None) -> None:
    """Compute on `name` (`cpu`, `cuda`) from now on; `None` chooses again, as at first."""
    global _device
    _device = None if name is None else torch.device(name)


def flatten(values) -> list[float]:
    """A range (scalar, list, or list of rows) as a flat list of numbers.

    Empty cells (``None`` or ``""``) are skipped, as Excel's own statistical
    functions do; anything else must be a number.
    """
    out: list[float] = []

    def go(v):
        if v is None or v == "":
            return
        if isinstance(v, (list, tuple)):
            for x in v:
                go(x)
        elif isinstance(v, bool):
            raise TypeError("booleans are not numbers here")
        else:
            out.append(float(v))

    go(values)
    return out


def _tensor(values) -> torch.Tensor:
    return torch.tensor(flatten(values), dtype=torch.float64, device=device())


def _round(x: float, digits: int = 12) -> float:
    if x == 0 or not math.isfinite(x):
        return x
    return round(x, digits - 1 - math.floor(math.log10(abs(x))))


def _pair(a, b) -> tuple[torch.Tensor, torch.Tensor]:
    ta, tb = _tensor(a), _tensor(b)
    if ta.numel() != tb.numel():
        raise ValueError(f"ranges differ in size: {ta.numel()} and {tb.numel()}")
    if ta.numel() == 0:
        raise ValueError("empty range")
    return ta, tb


def DEVICE() -> str:
    """Where the computation runs, e.g. ``cpu`` or ``cuda: NVIDIA GeForce ...``."""
    d = device()
    if d.type == "cuda":
        return f"cuda: {torch.cuda.get_device_name(d)}"
    return d.type


def COSSIM(a: Iterable, b: Iterable) -> float:
    """Cosine similarity of two ranges taken as vectors (embeddings, say)."""
    ta, tb = _pair(a, b)
    return _round(torch.nn.functional.cosine_similarity(ta, tb, dim=0).item())


def _fit(ys, xs) -> torch.Tensor:
    """Least-squares ``[intercept, slope]`` of ``ys`` against ``xs``."""
    ty, tx = _pair(ys, xs)
    design = torch.stack([torch.ones_like(tx), tx], dim=1)
    return torch.linalg.lstsq(design, ty.unsqueeze(1)).solution.squeeze(1)


def FORECAST(x: float, known_ys: Iterable, known_xs: Iterable) -> float:
    """The linear-regression prediction at ``x``, like the built-in ``FORECAST``."""
    coef = _fit(known_ys, known_xs)
    return _round((coef[0] + coef[1] * float(x)).item())


def RSQ(known_ys: Iterable, known_xs: Iterable) -> float:
    """The coefficient of determination of that fit, like the built-in ``RSQ``."""
    ty, tx = _pair(known_ys, known_xs)
    coef = _fit(known_ys, known_xs)
    resid = ty - (coef[0] + coef[1] * tx)
    ss_res = (resid * resid).sum()
    centred = ty - ty.mean()
    ss_tot = (centred * centred).sum()
    return _round((1 - ss_res / ss_tot).item())

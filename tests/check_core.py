"""The core against the shared table of formulas, on every device there is.

Usage: python check_core.py. Needs only the core and PyTorch (no pytest, no spreadsheet), so it
runs in any environment that has them: on the CPU, and on CUDA when available, where each
result must also equal the CPU's exactly.
"""

import sys

import torch

import spreadsheet_torch as st
from formulas import TABLE, check


def arg(a):
    if ":" not in a:
        return float(a)
    first, last = a.split(":")
    return [[TABLE["data"][first[0]][r]] for r in range(int(first[1:]) - 1, int(last[1:]))]


def run(device):
    st.set_device(device)
    print(f"{device}: TORCH_DEVICE() = {st.DEVICE()!r}")
    results, failures = [], []
    for case in TABLE["cases"]:
        if case["expected"] is None:
            continue
        got = getattr(st, case["function"].removeprefix("TORCH_"))(*map(arg, case["args"]))
        print(f"  {case['function']}({', '.join(case['args'])}) = {got!r}")
        results.append(got)
        if (why := check(case, got)):
            failures.append(f"{device}: {why}")
    return results, failures


def main():
    print(f"torch {torch.__version__}")
    cpu, failures = run("cpu")
    if torch.cuda.is_available():
        cuda, more = run("cuda")
        failures += more
        failures += [f"cuda {g!r} != cpu {c!r}" for c, g in zip(cpu, cuda) if c != g]
    else:
        print("no CUDA")
    st.set_device(None)
    if failures:
        print("FAILED:", *failures, sep="\n  ")
        sys.exit(1)
    print("all as expected" + (", CUDA equal to CPU" if torch.cuda.is_available() else ""))


if __name__ == "__main__":
    main()

"""Offline decision examples for paper 4. No device access or Studio state changes."""

from dataclasses import dataclass
from math import comb, isfinite
from statistics import median


@dataclass(frozen=True)
class Evidence:
    """Upstream checks are explicit inputs. Each pair covers a full independent session."""

    cpu_valid: bool
    gpu_available: bool
    gpu_valid: bool
    fits_budget: bool
    same_contract: bool
    pairs_ms: tuple[tuple[float, float], ...]


def upper_median(ratios):
    """One-sided >=95% nonparametric upper bound, assuming i.i.d. session ratios."""
    n = len(ratios)
    if n < 5:
        raise ValueError("insufficient pairs")
    mass = 0
    for i, value in enumerate(sorted(ratios)):
        mass += comb(n, i)
        if 20 * mass >= 19 * (1 << n):
            return value
    raise ArithmeticError("incomplete binomial sum")


def recommend(data):
    """A conservative research rule for auto mode, subject to an eligible CPU path."""
    if not data.cpu_valid:
        return "review", "no_verified_baseline"
    if not data.gpu_available:
        return "rust", "unavailable"
    if not data.gpu_valid:
        return "rust", "unverified_results"
    if not data.fits_budget:
        return "rust", "budget"
    if not data.same_contract:
        return "rust", "unpaired"
    if len(data.pairs_ms) < 30:
        return "rust", "sample_size"
    ratios = []
    for cpu, gpu in data.pairs_ms:
        if not (isfinite(cpu) and isfinite(gpu) and cpu > 0 and gpu > 0):
            raise ValueError("invalid duration")
        ratios.append(gpu / cpu)
    if median(ratios) > 0.90:
        return "rust", "margin"
    if upper_median(ratios) >= 1:
        return "rust", "uncertainty"
    return "rust_cuda", "paired_advantage"


def examples():
    # Hand-built durations only. Do not combine these with hardware measurements.
    stable = ((100, 80),) * 30
    scattered = ((100, 80),) * 19 + ((100, 105),) * 11
    for flags, pairs, expected in [
        ((False, True, True, True, True), stable, ("review", "no_verified_baseline")),
        ((True, False, True, True, True), stable, ("rust", "unavailable")),
        ((True, True, False, True, True), stable, ("rust", "unverified_results")),
        ((True, True, True, False, True), stable, ("rust", "budget")),
        ((True, True, True, True, False), (), ("rust", "unpaired")),
        ((True,) * 5, stable[:-1], ("rust", "sample_size")),
        ((True,) * 5, ((100, 91),) * 30, ("rust", "margin")),
        ((True,) * 5, scattered, ("rust", "uncertainty")),
        ((True,) * 5, stable, ("rust_cuda", "paired_advantage")),
    ]:
        result = recommend(Evidence(*flags, pairs))
        if result != expected:
            raise AssertionError((expected, result))
        print(*result)


if __name__ == "__main__":
    examples()

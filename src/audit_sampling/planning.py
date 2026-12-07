"""Sample size planning for monetary unit sampling (MUS).

Formula (AICPA Audit Sampling guide approach):

    sampling interval = (TM - EM x EF) / RF
    sample size       = book value / sampling interval   (rounded up)

    TM = tolerable misstatement
    EM = expected misstatement
    EF = expansion factor (table below)
    RF = reliability (confidence) factor for zero errors, from the Poisson
         distribution

This is a planning aid. Always apply your firm's own sampling methodology.
"""

import math

# Expansion factors for expected misstatement, keyed by confidence level (%).
EXPANSION_FACTORS = {80: 1.30, 85: 1.40, 90: 1.50, 95: 1.60, 99: 1.90}

SUPPORTED_CONFIDENCE = sorted(EXPANSION_FACTORS)


def poisson_cdf(k: int, lam: float) -> float:
    """P(X <= k) for a Poisson distribution with mean lam."""
    term = math.exp(-lam)
    total = term
    for i in range(1, k + 1):
        term *= lam / i
        total += term
    return total


def upper_limit_factor(errors: int, confidence: float) -> float:
    """Poisson upper limit factor for a number of errors at a confidence level.

    Finds lam such that P(X <= errors; lam) = 1 - confidence.
    For 0 errors at 95% this is about 3.00; at 90% about 2.31.
    """
    if not 0 < confidence < 100:
        raise ValueError("confidence must be between 0 and 100 (e.g. 95)")
    target = 1 - confidence / 100
    lo, hi = 0.0, errors + 60.0
    for _ in range(200):
        mid = (lo + hi) / 2
        if poisson_cdf(errors, mid) > target:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def mus_sample_size(book_value: float, tolerable: float, expected: float = 0.0,
                    confidence: int = 95) -> dict:
    """Plan a monetary unit sample.

    Returns a dict with sample size, sampling interval and the factors used.
    """
    if confidence not in EXPANSION_FACTORS:
        raise ValueError(f"confidence must be one of {SUPPORTED_CONFIDENCE}")
    if book_value <= 0:
        raise ValueError("book value must be positive")
    if tolerable <= 0:
        raise ValueError("tolerable misstatement must be positive")
    if expected < 0:
        raise ValueError("expected misstatement cannot be negative")

    rf = upper_limit_factor(0, confidence)
    ef = EXPANSION_FACTORS[confidence]
    headroom = tolerable - expected * ef
    if headroom <= 0:
        raise ValueError(
            "Expected misstatement is too high compared with tolerable "
            "misstatement: sampling cannot give the required assurance. "
            "Consider testing 100% or revisiting your materiality.")

    n = math.ceil(book_value * rf / headroom)
    return {
        "sample_size": n,
        "sampling_interval": book_value / n,
        "planned_interval": headroom / rf,
        "reliability_factor": rf,
        "expansion_factor": ef,
        "book_value": book_value,
        "tolerable_misstatement": tolerable,
        "expected_misstatement": expected,
        "confidence": confidence,
    }

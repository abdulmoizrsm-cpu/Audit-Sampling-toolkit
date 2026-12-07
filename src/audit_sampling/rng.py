"""Seeded random number generator (Mulberry32).

The same algorithm is used in the web app (docs/index.html), so the same
seed gives the same sample in Python and in the browser. This lets a
reviewer re-perform a selection exactly, which is what audit
documentation needs.
"""

MASK = 0xFFFFFFFF


class Mulberry32:
    """Small, fast 32-bit PRNG. Returns floats in [0, 1)."""

    def __init__(self, seed: int):
        self.state = int(seed) & MASK

    def random(self) -> float:
        self.state = (self.state + 0x6D2B79F5) & MASK
        a = self.state
        t = ((a ^ (a >> 15)) * (a | 1)) & MASK
        t = ((t + (((t ^ (t >> 7)) * (t | 61)) & MASK)) & MASK) ^ t
        return ((t ^ (t >> 14)) & MASK) / 4294967296

    __call__ = random

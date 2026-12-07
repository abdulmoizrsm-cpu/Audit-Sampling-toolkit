"""Sample selection methods.

All methods take a pandas DataFrame (one row per item in the population)
and return a new DataFrame of selected rows with extra columns:

    Sample no     - running number 1..n in the selection
    Book value    - the amount used for sampling
    Hits          - (MUS only) how many selection points fell in the item
    Selection point - (MUS only) the first monetary unit selected

Selection is reproducible: the same data, settings and seed always give
the same sample, in Python and in the web app.
"""

import pandas as pd

from .rng import Mulberry32


def _check(df: pd.DataFrame, amount_col: str) -> pd.Series:
    if amount_col not in df.columns:
        raise KeyError(f"Column '{amount_col}' not found. Columns are: {list(df.columns)}")
    amounts = pd.to_numeric(df[amount_col], errors="coerce")
    bad = amounts.isna().sum()
    if bad:
        raise ValueError(f"{bad} row(s) in '{amount_col}' are not numbers. Clean them first.")
    return amounts.astype(float)


def split_key_items(df: pd.DataFrame, amount_col: str, threshold: float):
    """Separate items whose absolute amount is at or above `threshold`.

    Key (high-value) items are usually tested 100%; the rest is sampled.
    Returns (key_items, remainder).
    """
    amounts = _check(df, amount_col)
    if threshold is None or threshold <= 0:
        return df.iloc[0:0].copy(), df.copy()
    mask = amounts.abs() >= threshold
    return df[mask].copy(), df[~mask].copy()


def _finish(df: pd.DataFrame, positions, amount_col: str) -> pd.DataFrame:
    out = df.iloc[list(positions)].copy()
    out.insert(0, "Book value", pd.to_numeric(out[amount_col]).astype(float))
    out.insert(0, "Sample no", range(1, len(out) + 1))
    return out


def random_positions(population_size: int, n: int, seed: int):
    """n distinct positions chosen at random (partial Fisher-Yates)."""
    if n > population_size:
        raise ValueError(f"Sample size {n} is larger than the population ({population_size}).")
    rng = Mulberry32(seed)
    idx = list(range(population_size))
    for i in range(n):
        j = i + int(rng() * (population_size - i))
        idx[i], idx[j] = idx[j], idx[i]
    return sorted(idx[:n])


def systematic_positions(population_size: int, n: int, seed: int):
    """Every k-th item from a random start, k = population / n."""
    if n > population_size:
        raise ValueError(f"Sample size {n} is larger than the population ({population_size}).")
    rng = Mulberry32(seed)
    k = population_size / n
    start = rng() * k
    return [min(int(start + i * k), population_size - 1) for i in range(n)]


def select_random(df, amount_col, n, seed):
    _check(df, amount_col)
    return _finish(df, random_positions(len(df), n, seed), amount_col)


def select_systematic(df, amount_col, n, seed):
    _check(df, amount_col)
    return _finish(df, systematic_positions(len(df), n, seed), amount_col)


def select_mus(df, amount_col, n, seed):
    """Monetary unit sampling with a fixed interval and random start.

    Only positive amounts can be selected (each currency unit is a sampling
    unit). Zero and negative items are returned separately so they can be
    tested another way.

    Returns (sample, excluded, info) where info holds the interval and start.
    """
    amounts = _check(df, amount_col)
    positive = amounts > 0
    pop = df[positive]
    excluded = df[~positive].copy()
    values = amounts[positive].tolist()
    if not values:
        raise ValueError("No positive amounts to sample.")
    if n < 1:
        raise ValueError("Sample size must be at least 1.")

    # Plain left-to-right addition (not Python's compensated sum()) so the
    # interval matches the web app to the last digit.
    book_value = 0.0
    for v in values:
        book_value += v
    interval = book_value / n
    rng = Mulberry32(seed)
    start = rng() * interval

    positions, hits, points = [], [], []
    cum = 0.0
    i_point = 0
    point = start
    for pos, amt in enumerate(values):
        cum += amt
        h = 0
        first = None
        while i_point < n and point < cum:
            if first is None:
                first = point
            h += 1
            i_point += 1
            point = start + i_point * interval
        if h:
            positions.append(pos)
            hits.append(h)
            points.append(first)

    sample = _finish(pop, positions, amount_col)
    sample.insert(2, "Hits", hits)
    sample.insert(3, "Selection point", points)
    info = {
        "book_value": book_value,
        "sampling_interval": interval,
        "random_start": start,
        "selection_points": n,
        "items_selected": len(positions),
    }
    return sample, excluded, info

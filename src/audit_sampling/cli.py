"""Command line interface.

Examples
--------
Plan a sample size:
    audit-sampling size --book-value 2500000 --tolerable 125000 --expected 10000 --confidence 95

Select a sample from an Excel ledger:
    audit-sampling select ledger.xlsx --amount Amount --method mus --size 60 --seed 2026 --out sample.xlsx

Evaluate after filling 'Audited value' in the working paper:
    audit-sampling evaluate sample.xlsx
"""

import argparse
import random
import sys

from . import __version__
from .evaluation import evaluate_mus
from .planning import SUPPORTED_CONFIDENCE, mus_sample_size
from .selection import select_mus, select_random, select_systematic, split_key_items
from .workpaper import read_parameters, read_population, read_results, write_workpaper


def _money(x):
    return f"{x:,.2f}"


def cmd_size(a):
    r = mus_sample_size(a.book_value, a.tolerable, a.expected, a.confidence)
    print(f"Sample size:        {r['sample_size']}")
    print(f"Sampling interval:  {_money(r['sampling_interval'])}")
    print(f"Reliability factor: {r['reliability_factor']:.2f}")
    print(f"Expansion factor:   {r['expansion_factor']:.2f}")


def cmd_select(a):
    df = read_population(a.file, a.sheet if a.sheet is not None else 0)
    seed = a.seed if a.seed is not None else random.randint(1, 999_999)
    key, rest = split_key_items(df, a.amount, a.threshold)

    params = {"Source file": a.file, "Amount column": a.amount, "Method": a.method,
              "Seed": seed, "Population items": len(df),
              "Population value": float(df[a.amount].sum()),
              "Key item threshold": a.threshold or "None",
              "Key items (tested 100%)": len(key)}
    excluded = None
    if a.method == "mus":
        sample, excluded, info = select_mus(rest, a.amount, a.size, seed)
        params.update({"Selection points": a.size,
                       "Sampled book value": info["book_value"],
                       "Sampling interval": info["sampling_interval"],
                       "Random start": info["random_start"],
                       "Items selected": info["items_selected"],
                       "Excluded (zero/negative)": len(excluded)})
        if a.confidence:
            params["Confidence (%)"] = a.confidence
        if a.tolerable:
            params["Tolerable misstatement"] = a.tolerable
    elif a.method == "random":
        sample = select_random(rest, a.amount, a.size, seed)
        params["Items selected"] = len(sample)
    else:
        sample = select_systematic(rest, a.amount, a.size, seed)
        params["Items selected"] = len(sample)

    write_workpaper(a.out, params, sample, key, excluded)
    print(f"Selected {len(sample)} item(s) (+{len(key)} key items). Seed {seed}.")
    print(f"Working paper saved to {a.out}")


def cmd_evaluate(a):
    p = read_parameters(a.file)
    interval = a.interval or p.get("Sampling interval")
    confidence = a.confidence or p.get("Confidence (%)") or 95
    tolerable = a.tolerable or p.get("Tolerable misstatement")
    if not interval:
        sys.exit("Sampling interval not found. Pass --interval.")
    r = evaluate_mus(read_results(a.file), float(interval), float(confidence),
                     float(tolerable) if tolerable else None)
    print(f"Errors found (overstatement): {r['errors_found']}")
    print(f"Projected overstatement:      {_money(r['projected_overstatement'])}")
    print(f"Basic precision:              {_money(r['basic_precision'])}")
    print(f"Incremental allowance:        {_money(r['incremental_allowance'])}")
    print(f"Upper misstatement limit:     {_money(r['upper_misstatement_limit'])}")
    print(f"Projected understatement:     {_money(r['projected_understatement'])}")
    if "conclusion" in r:
        print(f"Tolerable misstatement:       {_money(r['tolerable_misstatement'])}")
        print(r["conclusion"])


def main(argv=None):
    ap = argparse.ArgumentParser(prog="audit-sampling", description="Audit sampling toolkit")
    ap.add_argument("--version", action="version", version=__version__)
    sub = ap.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("size", help="plan a monetary unit sample size")
    s.add_argument("--book-value", type=float, required=True)
    s.add_argument("--tolerable", type=float, required=True)
    s.add_argument("--expected", type=float, default=0.0)
    s.add_argument("--confidence", type=int, default=95, choices=SUPPORTED_CONFIDENCE)
    s.set_defaults(func=cmd_size)

    s = sub.add_parser("select", help="select a sample from an Excel/CSV population")
    s.add_argument("file")
    s.add_argument("--amount", required=True, help="name of the amount column")
    s.add_argument("--sheet", default=None, help="sheet name (default: first sheet)")
    s.add_argument("--method", choices=["mus", "random", "systematic"], default="mus")
    s.add_argument("--size", type=int, required=True)
    s.add_argument("--seed", type=int, default=None)
    s.add_argument("--threshold", type=float, default=None,
                   help="test items at or above this amount 100%% as key items")
    s.add_argument("--confidence", type=int, default=None, choices=SUPPORTED_CONFIDENCE)
    s.add_argument("--tolerable", type=float, default=None)
    s.add_argument("--out", default="sample_workpaper.xlsx")
    s.set_defaults(func=cmd_select)

    s = sub.add_parser("evaluate", help="evaluate a completed MUS working paper")
    s.add_argument("file")
    s.add_argument("--interval", type=float, default=None)
    s.add_argument("--confidence", type=float, default=None)
    s.add_argument("--tolerable", type=float, default=None)
    s.set_defaults(func=cmd_evaluate)

    a = ap.parse_args(argv)
    try:
        a.func(a)
    except (ValueError, KeyError) as e:
        sys.exit(f"Error: {e}")


if __name__ == "__main__":
    main()

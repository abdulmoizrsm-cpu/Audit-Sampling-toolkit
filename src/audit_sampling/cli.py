"""Command line interface.

Examples
--------
Plan a sample size:
    audit-sampling size --book-value 2500000 --tolerable 125000 --expected 10000 --confidence 95

With your firm's own factors instead of the defaults:
    audit-sampling size --book-value 2500000 --tolerable 125000 --expected 10000 \\
        --assurance-factor 2.7 --expansion-factor 1.5

Select a sample and write the formatted working paper:
    audit-sampling select ledger.xlsx --amount Amount --id "Invoice No" --method mus \\
        --size 60 --seed 2026 --tolerable 450000 --threshold 100000 \\
        --client "Sample Trading (Pvt) Ltd" --period 30-Jun-2026 --wpref C-410 \\
        --area "Trade receivables" --out sample.xlsx

Evaluate after filling 'Audited value' in the working paper:
    audit-sampling evaluate sample.xlsx
"""

import argparse
import datetime
import random
import sys

import pandas as pd

from . import __version__
from .evaluation import evaluate_mus
from .planning import SUPPORTED_CONFIDENCE, confidence_from_factor, mus_sample_size, upper_limit_factor
from .selection import select_mus, select_random, select_systematic, split_key_items
from .workpaper import (build_workpaper, read_key_item_misstatement, read_parameters,
                        read_population, read_results)


def _money(x):
    return f"{x:,.2f}"


def _factors(a):
    """Assurance factor, expansion factor and confidence (%) from the arguments."""
    if a.assurance_factor:
        rf = a.assurance_factor
        conf = confidence_from_factor(rf)
        ef = a.expansion_factor if a.expansion_factor else None
        return rf, ef, conf, "Firm assurance factor entered by the auditor."
    conf = a.confidence or 95
    plan = mus_sample_size(1, 1, 0, conf)
    ef = a.expansion_factor or plan["expansion_factor"]
    return plan["reliability_factor"], ef, conf, None


def cmd_size(a):
    r = mus_sample_size(a.book_value, a.tolerable, a.expected, a.confidence or 95,
                        reliability_factor=a.assurance_factor, expansion_factor=a.expansion_factor)
    print(f"Sample size:        {r['sample_size']}")
    print(f"Sampling interval:  {_money(r['sampling_interval'])}")
    print(f"Assurance factor:   {r['reliability_factor']:.2f}  (confidence {r['confidence']:.1f}%)")
    print(f"Expansion factor:   {r['expansion_factor']:.2f}")


def cmd_select(a):
    df = read_population(a.file, a.sheet if a.sheet is not None else 0)
    id_col = a.id or df.columns[0]
    if id_col not in df.columns:
        sys.exit(f"Error: ID column '{id_col}' not found.")
    seed = a.seed if a.seed is not None else random.randint(1, 999_999)
    key, rest = split_key_items(df, a.amount, a.threshold)

    def rows(frame):
        return [r for r in frame.to_dict("records")]

    meta = {"client": a.client, "period": a.period, "wpref": a.wpref, "area": a.area,
            "assertion": a.assertion, "preparedBy": a.prepared_by,
            "preparedOn": datetime.date.today().isoformat() if a.prepared_by else None}
    m = {"meta": meta, "method": a.method, "source": a.file, "idCol": id_col, "amountCol": a.amount,
         "nPop": len(df), "popValue": float(pd.to_numeric(df[a.amount]).sum()), "tm": a.tolerable,
         "em": a.expected or 0, "thr": a.threshold if a.threshold and a.threshold > 0 else None,
         "keyValue": float(key[a.amount].sum()) if len(key) else 0.0, "seed": seed,
         "cols": list(df.columns), "excluded": [],
         "key": [{"no": i + 1, "id": r[id_col], "book": float(r[a.amount]), "row": r}
                 for i, r in enumerate(rows(key))]}
    if a.method == "mus":
        sample, excluded, info = select_mus(rest, a.amount, a.size, seed)
        rf, ef, conf, note = _factors(a)
        m.update({"conf": conf / 100, "rf": rf, "ef": ef if ef is not None else 1.0, "factorNote": note,
                  "sampledValue": info["book_value"], "interval": info["sampling_interval"],
                  "start": info["random_start"], "points": a.size,
                  "excluded": [{"row": r} for r in rows(excluded)]})
        m["sample"] = [{"no": i + 1, "id": r[id_col], "book": float(r["Book value"]), "hits": int(r["Hits"]),
                        "point": float(r["Selection point"]),
                        "top": float(r["Book value"]) >= info["sampling_interval"],
                        "row": {c: r[c] for c in df.columns}}
                       for i, r in enumerate(rows(sample))]
    else:
        fn = select_random if a.method == "random" else select_systematic
        sample = fn(rest, a.amount, a.size, seed)
        m.update({"sampledValue": float(pd.to_numeric(rest[a.amount]).sum()), "points": a.size})
        m["sample"] = [{"no": i + 1, "id": r[id_col], "book": float(r["Book value"]),
                        "row": {c: r[c] for c in df.columns}} for i, r in enumerate(rows(sample))]

    build_workpaper(a.out, m)
    print(f"Selected {len(m['sample'])} item(s) (+{len(key)} key items). Seed {seed}.")
    print(f"Working paper saved to {a.out}")


def cmd_evaluate(a):
    p = read_parameters(a.file)
    interval = a.interval or p.get("Sampling interval")
    conf = a.confidence or (float(p["Confidence level"]) * 100 if p.get("Confidence level") else 95)
    tolerable = a.tolerable or p.get("Tolerable misstatement")
    if not interval:
        sys.exit("Sampling interval not found (evaluation is for MUS working papers). Pass --interval.")
    r = evaluate_mus(read_results(a.file), float(interval), float(conf),
                     float(tolerable) if tolerable else None,
                     key_item_overstatement=read_key_item_misstatement(a.file))
    print(f"Confidence level:             {conf:.1f}%  (assurance factor {upper_limit_factor(0, conf):.2f})")
    print(f"Errors found (overstatement): {r['errors_found']}")
    print(f"Projected overstatement:      {_money(r['projected_overstatement'])}")
    print(f"Basic precision:              {_money(r['basic_precision'])}")
    print(f"Incremental allowance:        {_money(r['incremental_allowance'])}")
    print(f"Key items overstatement:      {_money(r['key_item_overstatement'])}")
    print(f"Upper misstatement limit:     {_money(r['upper_misstatement_limit'])}")
    print(f"Projected understatement:     {_money(r['projected_understatement'])}")
    if "conclusion" in r:
        print(f"Tolerable misstatement:       {_money(r['tolerable_misstatement'])}")
        print(r["conclusion"])


def _factor_args(s):
    s.add_argument("--confidence", type=int, default=None, choices=SUPPORTED_CONFIDENCE)
    s.add_argument("--assurance-factor", type=float, default=None,
                   help="your firm's assurance (reliability) factor; replaces --confidence")
    s.add_argument("--expansion-factor", type=float, default=None, help="your firm's expansion factor")


def main(argv=None):
    ap = argparse.ArgumentParser(prog="audit-sampling", description="Audit sampling toolkit")
    ap.add_argument("--version", action="version", version=__version__)
    sub = ap.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("size", help="plan a monetary unit sample size")
    s.add_argument("--book-value", type=float, required=True)
    s.add_argument("--tolerable", type=float, required=True)
    s.add_argument("--expected", type=float, default=0.0)
    _factor_args(s)
    s.set_defaults(func=cmd_size)

    s = sub.add_parser("select", help="select a sample and write the working paper")
    s.add_argument("file")
    s.add_argument("--amount", required=True, help="name of the amount column")
    s.add_argument("--id", default=None, help="name of the item ID column (default: first column)")
    s.add_argument("--sheet", default=None, help="sheet name (default: first sheet)")
    s.add_argument("--method", choices=["mus", "random", "systematic"], default="mus")
    s.add_argument("--size", type=int, required=True)
    s.add_argument("--seed", type=int, default=None)
    s.add_argument("--tolerable", type=float, required=True)
    s.add_argument("--expected", type=float, default=0.0)
    s.add_argument("--threshold", type=float, default=None,
                   help="test items at or above this amount 100%% as key items")
    _factor_args(s)
    for flag in ("client", "period", "wpref", "area", "assertion", "prepared-by"):
        s.add_argument(f"--{flag}", default=None)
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

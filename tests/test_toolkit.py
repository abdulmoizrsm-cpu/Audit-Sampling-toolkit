import math

import pandas as pd
import pytest

from audit_sampling import (evaluate_mus, mus_sample_size, select_mus, select_random,
                            select_systematic, split_key_items, upper_limit_factor)
from audit_sampling.cli import main
from audit_sampling.rng import Mulberry32


def ledger(n=500, seed=7):
    rng = Mulberry32(seed)
    amounts = [round(100 + rng() ** 3 * 90_000, 2) for _ in range(n)]
    return pd.DataFrame({"Invoice": [f"INV-{i:04d}" for i in range(1, n + 1)],
                         "Amount": amounts})


# --- random number generator -------------------------------------------------

def test_rng_reproducible_and_in_range():
    a, b = Mulberry32(42), Mulberry32(42)
    xs = [a() for _ in range(1000)]
    assert xs == [b() for _ in range(1000)]
    assert all(0 <= x < 1 for x in xs)
    assert xs[:3] == pytest.approx(RNG_42_FIRST_THREE)


# Pinned values; the web app's JavaScript generator must give the same numbers.
RNG_42_FIRST_THREE = [0.6011037519201636, 0.44829055899754167, 0.8524657934904099]


# --- planning ----------------------------------------------------------------

@pytest.mark.parametrize("k,conf,expected", [
    (0, 95, 2.9957), (1, 95, 4.7439), (2, 95, 6.2958), (0, 90, 2.3026), (1, 90, 3.8897)])
def test_upper_limit_factors(k, conf, expected):
    assert upper_limit_factor(k, conf) == pytest.approx(expected, abs=1e-4)


def test_sample_size_no_expected_errors():
    r = mus_sample_size(2_500_000, 125_000, 0, 95)
    assert r["sample_size"] == 60


def test_sample_size_with_expected_errors():
    r = mus_sample_size(2_500_000, 125_000, 10_000, 95)
    assert r["sample_size"] == math.ceil(2_500_000 * upper_limit_factor(0, 95) / 109_000) == 69


def test_sample_size_rejects_impossible_plan():
    with pytest.raises(ValueError):
        mus_sample_size(1_000_000, 50_000, 40_000, 95)


# --- selection ---------------------------------------------------------------

def test_random_selection():
    df = ledger()
    s1 = select_random(df, "Amount", 40, seed=1)
    s2 = select_random(df, "Amount", 40, seed=1)
    s3 = select_random(df, "Amount", 40, seed=2)
    assert len(s1) == 40 and s1["Invoice"].is_unique
    assert s1["Invoice"].tolist() == s2["Invoice"].tolist()
    assert s1["Invoice"].tolist() != s3["Invoice"].tolist()
    assert s1["Sample no"].tolist() == list(range(1, 41))


def test_systematic_selection_spacing():
    df = ledger(100)
    s = select_systematic(df, "Amount", 10, seed=3)
    nums = [int(x.split("-")[1]) for x in s["Invoice"]]
    assert len(set(nums)) == 10
    assert all(b - a == 10 for a, b in zip(nums, nums[1:]))


def test_mus_selection():
    df = ledger()
    df.loc[5, "Amount"] = -500.0
    df.loc[6, "Amount"] = 0.0
    sample, excluded, info = select_mus(df, "Amount", 60, seed=2026)
    assert sample["Hits"].sum() == 60
    assert len(excluded) == 2
    big = df[df["Amount"] >= info["sampling_interval"]]["Invoice"]
    assert set(big) <= set(sample["Invoice"])
    again, _, _ = select_mus(df, "Amount", 60, seed=2026)
    assert sample["Invoice"].tolist() == again["Invoice"].tolist()


def test_key_items_split():
    df = ledger()
    key, rest = split_key_items(df, "Amount", 50_000)
    assert len(key) + len(rest) == len(df)
    assert (key["Amount"].abs() >= 50_000).all()


def test_non_numeric_amount_is_reported():
    df = pd.DataFrame({"Amount": [100, "abc", 300]})
    with pytest.raises(ValueError):
        select_random(df, "Amount", 1, seed=1)


# --- evaluation --------------------------------------------------------------

def test_evaluation_no_errors():
    r = evaluate_mus([("a", 1000, 1000), ("b", 500, 500)], 10_000, 95, 50_000)
    assert r["upper_misstatement_limit"] == pytest.approx(29_957, abs=1)
    assert r["conclusion"].startswith("Accept")


def test_evaluation_with_errors():
    # one 50% tainting, one top-stratum item overstated by 2,000
    items = [("a", 1000, 500), ("b", 15_000, 13_000), ("c", 800, 800)]
    r = evaluate_mus(items, 10_000, 95, 40_000)
    expected = 29_957.3 + 5_000 * (4.7439 - 2.9957) + 2_000
    assert r["upper_misstatement_limit"] == pytest.approx(expected, abs=2)
    assert r["projected_overstatement"] == pytest.approx(7_000)
    assert r["conclusion"].startswith("Do not accept")


# --- firm factors --------------------------------------------------------------

def test_firm_assurance_factor():
    r = mus_sample_size(1_000_000, 100_000, 0, reliability_factor=2.0)
    assert r["sample_size"] == 20
    assert r["confidence"] == pytest.approx((1 - math.exp(-2.0)) * 100)
    with pytest.raises(ValueError):
        mus_sample_size(1_000_000, 100_000, 10_000, reliability_factor=2.0)  # needs an expansion factor
    r = mus_sample_size(1_000_000, 100_000, 10_000, reliability_factor=2.0, expansion_factor=1.4)
    assert r["sample_size"] == math.ceil(2_000_000 / 86_000)


def test_key_items_added_to_limit():
    base = evaluate_mus([("a", 1000, 1000)], 10_000, 95)
    with_key = evaluate_mus([("a", 1000, 1000)], 10_000, 95, key_item_overstatement=5_000)
    assert with_key["upper_misstatement_limit"] == pytest.approx(base["upper_misstatement_limit"] + 5_000)


# --- end to end through the CLI ---------------------------------------------

def _fill_audited(path, sheet, factor=1.0):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    ws = wb[sheet]
    headers = [c.value for c in ws[4]]
    b, a = headers.index("Book value") + 1, headers.index("Audited value") + 1
    for r in range(5, ws.max_row + 1):
        if isinstance(ws.cell(r, 1).value, int):
            ws.cell(r, a).value = ws.cell(r, b).value * factor
    wb.save(path)


def test_cli_round_trip(tmp_path, capsys):
    src = tmp_path / "ledger.xlsx"
    ledger().to_excel(src, index=False)
    out = tmp_path / "wp.xlsx"
    main(["select", str(src), "--amount", "Amount", "--id", "Invoice", "--method", "mus", "--size", "30",
          "--seed", "9", "--confidence", "95", "--tolerable", "10000000",
          "--threshold", "80000", "--client", "Test & Co", "--wpref", "C-1", "--out", str(out)])
    from openpyxl import load_workbook
    wb = load_workbook(out)
    assert wb.sheetnames[:4] == ["Cover", "Sample", "Key items", "Evaluation"]
    assert wb["Sample"]["A4"].value == "Sample no"
    assert wb["Evaluation"]["B13"].value.startswith("=GAMMAINV")
    _fill_audited(out, "Sample")
    _fill_audited(out, "Key items", 0.9)
    main(["evaluate", str(out)])
    text = capsys.readouterr().out
    assert "Accept:" in text and "Key items overstatement" in text


def test_cli_random_workpaper(tmp_path):
    src = tmp_path / "ledger.csv"
    ledger(200).to_csv(src, index=False)
    out = tmp_path / "wp.xlsx"
    main(["select", str(src), "--amount", "Amount", "--method", "random", "--size", "25",
          "--seed", "1", "--tolerable", "50000", "--out", str(out)])
    from openpyxl import load_workbook
    wb = load_workbook(out)
    assert "Key items" not in wb.sheetnames
    assert wb["Evaluation"]["A14"].value == "Projected misstatement (ratio method)"

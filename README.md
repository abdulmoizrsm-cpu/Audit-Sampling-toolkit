# Audit Sampling Toolkit

Plan, select and evaluate audit samples, with a reproducible Excel working paper as the output.

Built for external and internal auditors who sample from sales ledgers, payables, journals or any listing in Excel.

- **Plan** a monetary unit sample (MUS) size from tolerable misstatement, expected misstatement and confidence.
- **Select** by monetary unit sampling, simple random or systematic selection, with high-value key items split out for 100% testing.
- **Reproduce**: the same file, settings and seed always give the same sample, in the browser and in Python, so a reviewer can re-perform the selection.
- **Document**: every run produces a formatted Excel working paper: a Cover sheet with client, period, WP reference, objective, preparer and reviewer sign-off, population reconciliation to the TB and a conclusion box; Sample and Key items sheets with yellow input cells and Yes/No dropdowns; and an Evaluation sheet that recalculates live in Excel as audited values are entered.
- **Firm methodology**: use the standard factors, or enter your firm's own assurance and expansion factors. In the web app they are kept in your browser only.
- **Evaluate** MUS results: projected misstatement, basic precision, incremental allowance and the upper misstatement limit, with a conclusion against tolerable misstatement.

Two ways to use it:

| | Who it's for | How |
|---|---|---|
| **Web app** | Anyone. Nothing to install. | Open the hosted page, upload an Excel/CSV file. Data stays in your browser. |
| **Python package** | Analysts who script their audit work | `pip install`, then use the `audit-sampling` command or import the functions |

## Web app

Open `docs/index.html` in a browser, or the hosted copy on GitHub Pages:
`https://abdulmoizrsm-cpu.github.io/audit-sampling-toolkit/`

1. Upload your ledger (or try the sample ledger) and pick the ID and amount columns.
2. Plan the MUS sample size, then select.
3. Download the working paper, test the items, fill the yellow **Audited value** column.
4. Upload the completed working paper (or type audited values in the table) and press **Evaluate**.

## Python package

```bash
pip install git+https://github.com/abdulmoizrsm-cpu/audit-sampling-toolkit
```

Plan a sample size:

```bash
audit-sampling size --book-value 2500000 --tolerable 125000 --expected 10000 --confidence 95
# Sample size: 69   Sampling interval: 36,231.88
```

Use your firm's own factors instead of the defaults:

```bash
audit-sampling size --book-value 2500000 --tolerable 125000 --expected 10000 \
    --assurance-factor 2.7 --expansion-factor 1.5
```

Select from an Excel ledger, testing items of 100,000 or more in full, and write the working paper:

```bash
audit-sampling select examples/sample_ledger.xlsx --amount Amount --id "Invoice No" --method mus \
    --size 75 --seed 2026 --threshold 100000 --confidence 95 --tolerable 450000 \
    --client "Sample Trading (Pvt) Ltd" --period 30-Jun-2026 --wpref C-410 \
    --area "Trade receivables" --assertion "Existence" --prepared-by "A. Moiz" \
    --out sample_workpaper.xlsx
```

The `examples` folder also has `sample_general_ledger.xlsx`, a full-year practice GL (use `--id "Line ID" --amount "Debit (PKR)"`).

Evaluate after the team fills the **Audited value** column:

```bash
audit-sampling evaluate sample_workpaper.xlsx
```

In Python:

```python
import pandas as pd
from audit_sampling import mus_sample_size, split_key_items, select_mus, evaluate_mus

ledger = pd.read_excel("examples/sample_ledger.xlsx")
key_items, rest = split_key_items(ledger, "Amount", threshold=100_000)
plan = mus_sample_size(book_value=rest["Amount"].clip(lower=0).sum(),
                       tolerable=450_000, expected=50_000, confidence=95)
sample, excluded, info = select_mus(rest, "Amount", plan["sample_size"], seed=2026)

results = [("INV-A", 35_145.53, 35_145.53), ("INV-B", 79_639.99, 47_783.99)]
evaluate_mus(results, info["sampling_interval"], confidence=95, tolerable=450_000)
```

## Method

**Sample size (MUS)**

    interval    = (tolerable - expected x expansion factor) / reliability factor
    sample size = book value / interval, rounded up

Assurance (reliability) factors are Poisson upper limits for zero errors (2.31 at 90%, 3.00 at 95%). Expansion factors (1.30 at 80% to 1.90 at 99%) follow the AICPA Audit Sampling guide. If you enter a firm assurance factor instead, the implied confidence level is 1 - e^(-factor), and the evaluation uses that level.

**Selection (MUS)**: fixed interval with a random start over the cumulative value of positive items. Items at or above the interval are always selected (they can take several hits). Zero and negative items are listed separately for other procedures.

**Evaluation (MUS)**

    tainting                = (book - audited) / book
    projected misstatement  = tainting x interval        (items below the interval)
    basic precision         = UL(0) x interval
    upper misstatement limit = basic precision
                             + sum of projected misstatement_i x (UL(i) - UL(i-1)), ranked by tainting
                             + actual misstatements in items at or above the interval

UL(i) is the Poisson upper limit factor for i errors at the chosen confidence. Understatements are reported separately.

**Randomness**: a seeded Mulberry32 generator, implemented identically in Python and JavaScript. Tests check that both produce the same selections.

> This tool supports, and does not replace, professional judgement. Apply your firm's sampling methodology and the auditing standards you work under (e.g. ISA 530).

## The working paper

| Sheet | What it holds |
|---|---|
| Cover | Header (client, period end, WP ref, area, assertions, objective), sign-offs, population and reconciliation to the TB, sampling parameters, live results, conclusion box |
| Sample | Selected items: book value, hits, top stratum flag, yellow cells for audited value, exception (Yes/No), evidence, tester and comments; misstatement and tainting formulas; ledger data alongside |
| Key items | Items at or above the key item threshold, tested 100% |
| Evaluation | MUS: basic precision, projected misstatement, incremental allowance (errors ranked by tainting), top stratum and key item misstatements, upper misstatement limit and result. Random/systematic: ratio projection |
| Excluded | Zero and negative items that MUS cannot select |
| Method notes | Formulas and references |

The Evaluation sheet uses `GAMMAINV(confidence, errors + 1, 1)` for the Poisson factors, so it matches the Python and web calculations exactly.

## Development

```bash
pip install -e ".[dev]"
pytest
```

The web app is one file, `docs/index.html`. Its Excel writer and working paper layout live in `web-src/xlsxw.js` and `web-src/wp.js`; after editing them run `python web-src/build.py`.

Tests cover the planning factors, every selection method, evaluation, the Excel round trip, the browser/Python selection match, and that the web app and Python write identical working papers (the last two need Node.js).

## Contributing

Issues and pull requests are welcome, especially:

- attribute (deviation-rate) sampling for tests of controls
- stratified sampling
- classical variables sampling (mean-per-unit, difference estimation)
- translations of the web app

## Licence

MIT. See [LICENSE](LICENSE).

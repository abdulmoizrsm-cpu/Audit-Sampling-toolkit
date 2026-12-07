"""Excel working paper output and input."""

from datetime import datetime

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

TEST_COLUMNS = ["Audited value", "Misstatement", "Tested by", "Comments"]
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")


def read_population(path: str, sheet=0) -> pd.DataFrame:
    if str(path).lower().endswith(".csv"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet)


def _style(ws, input_cols=()):
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
    for i, col in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 200)), start=1):
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 45)
        if ws.cell(1, i).value in input_cols:
            for c in col[1:]:
                c.fill = INPUT_FILL
    ws.freeze_panes = "A2"


def write_workpaper(path: str, parameters: dict, sample: pd.DataFrame,
                    key_items: pd.DataFrame = None, excluded: pd.DataFrame = None):
    """Write the sampling working paper.

    Sheets: Parameters, Sample, Key items (if any), Excluded (if any).
    Yellow columns are for the auditor to complete.
    """
    params = dict(parameters)
    params.setdefault("Prepared on", datetime.now().strftime("%Y-%m-%d %H:%M"))
    params.setdefault("Tool", "audit-sampling-toolkit")

    def with_test_cols(df):
        df = df.copy()
        for c in TEST_COLUMNS:
            if c not in df.columns:
                df[c] = None
        return df

    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        pd.DataFrame(list(params.items()), columns=["Parameter", "Value"]).to_excel(
            xw, sheet_name="Parameters", index=False)
        with_test_cols(sample).to_excel(xw, sheet_name="Sample", index=False)
        if key_items is not None and len(key_items):
            with_test_cols(key_items).to_excel(xw, sheet_name="Key items", index=False)
        if excluded is not None and len(excluded):
            excluded.to_excel(xw, sheet_name="Excluded", index=False)

        for name, ws in xw.sheets.items():
            _style(ws, input_cols=("Audited value", "Tested by", "Comments"))
            if name in ("Sample", "Key items"):
                headers = [c.value for c in ws[1]]
                if "Book value" in headers and "Misstatement" in headers:
                    b = get_column_letter(headers.index("Book value") + 1)
                    a = get_column_letter(headers.index("Audited value") + 1)
                    m = headers.index("Misstatement") + 1
                    for r in range(2, ws.max_row + 1):
                        ws.cell(r, m).value = f'=IF({a}{r}="","",{b}{r}-{a}{r})'


def read_parameters(path: str) -> dict:
    df = pd.read_excel(path, sheet_name="Parameters")
    return dict(zip(df["Parameter"], df["Value"]))


def read_results(path: str, id_col: str = None):
    """Read the completed Sample sheet: returns list of (id, book, audited)."""
    df = pd.read_excel(path, sheet_name="Sample")
    missing = df["Audited value"].isna().sum()
    if missing:
        raise ValueError(f"{missing} sampled item(s) have no 'Audited value' yet. "
                         "Fill every yellow cell before evaluating.")
    ids = df[id_col] if id_col and id_col in df.columns else df["Sample no"]
    return list(zip(ids, df["Book value"], df["Audited value"]))

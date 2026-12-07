"""The web app and the Python package must write the same working paper."""

import json
import re
import shutil
import subprocess
from pathlib import Path

import pytest
from openpyxl import load_workbook

from audit_sampling.workpaper import build_workpaper

ROOT = Path(__file__).resolve().parents[1]
pytestmark = pytest.mark.skipif(shutil.which("node") is None, reason="node not installed")


def model(method):
    cols = ["Invoice No", "Date", "Customer", "Amount"]
    row = lambda i, a: {"Invoice No": f"INV-{i}", "Date": "2026-01-05", "Customer": "Shop & Co", "Amount": a}
    sample = [{"no": i + 1, "id": f"INV-{i}", "book": 1000.0 * (i + 1), "hits": 1, "point": 500.0 * i,
               "top": i == 4, "audited": 900.0 if i == 1 else None, "row": row(i, 1000.0 * (i + 1))}
              for i in range(6)]
    if method != "mus":
        for s in sample:
            for k in ("hits", "point", "top"):
                s.pop(k)
    return {"meta": {"client": "Test & Sons", "period": "30-Jun-2026", "wpref": "C-1", "area": "Receivables",
                     "assertion": "Existence", "preparedBy": "AM", "preparedOn": "2026-12-07"},
            "method": method, "source": "l.xlsx", "idCol": "Invoice No", "amountCol": "Amount", "nPop": 100,
            "popValue": 123456.5, "conf": 0.95, "rf": 2.9957, "ef": 1.6, "factorNote": None, "tm": 50000.0,
            "em": 1000.0, "thr": 20000.0, "keyValue": 25000.0, "sampledValue": 98000.0, "interval": 4500.0,
            "start": 123.0, "points": 6, "seed": 7, "cols": cols, "sample": sample,
            "key": [{"no": 1, "id": "INV-K", "book": 25000.0, "row": row(99, 25000.0)}],
            "excluded": [{"row": row(50, -10.0)}] if method == "mus" else []}


def cells(path):
    wb = load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        out[ws.title] = {
            "cells": {c.coordinate: (float(c.value) if isinstance(c.value, (int, float)) else c.value)
                      for r in ws.iter_rows() for c in r if c.value is not None},
            "merged": sorted(str(m) for m in ws.merged_cells.ranges)}
    return out


@pytest.mark.parametrize("method", ["mus", "random"])
def test_web_and_python_workpapers_match(tmp_path, method):
    m = model(method)
    html = (ROOT / "docs" / "index.html").read_text(encoding="utf-8")
    js = "".join(re.search(rf'<script id="{n}">(.*?)</script>', html, re.S).group(1) for n in ("xlsxw", "wp"))
    web = tmp_path / "web.xlsx"
    code = js + f"\nrequire('fs').writeFileSync({json.dumps(str(web))}, XW.book(buildWorkpaper({json.dumps(m)})));"
    subprocess.run(["node", "-e", code], check=True)
    py = tmp_path / "py.xlsx"
    build_workpaper(py, m)
    assert cells(web) == cells(py)


def test_inlined_scripts_match_sources():
    html = (ROOT / "docs" / "index.html").read_text(encoding="utf-8")
    for name in ("xlsxw", "wp"):
        inline = re.search(rf'<script id="{name}">\n(.*?)</script>', html, re.S).group(1)
        assert inline == (ROOT / "web-src" / f"{name}.js").read_text(encoding="utf-8"), \
            f"docs/index.html is out of date: run python web-src/build.py"

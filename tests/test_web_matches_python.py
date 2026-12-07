"""The web app (docs/index.html) must select exactly what the Python package selects."""

import json
import re
import shutil
import subprocess
from pathlib import Path

import pytest

from audit_sampling import evaluate_mus, select_mus, select_random, select_systematic
from test_toolkit import ledger

ROOT = Path(__file__).resolve().parents[1]
pytestmark = pytest.mark.skipif(shutil.which("node") is None, reason="node not installed")


def run_js(code: str):
    html = (ROOT / "docs" / "index.html").read_text(encoding="utf-8")
    core = re.search(r'<script id="core">(.*?)</script>', html, re.S).group(1)
    out = subprocess.run(["node", "-e", core + "\n" + code], capture_output=True, text=True, check=True)
    return json.loads(out.stdout)


def test_same_selection_as_python():
    df = ledger(600, seed=11)
    df.loc[3, "Amount"] = -200.0
    amounts = df["Amount"].tolist()
    js = run_js(f"""
const a={json.dumps(amounts)};
const pos=[];a.forEach((v,i)=>{{if(v>0)pos.push(i)}});
const m=musSelect(pos.map(i=>a[i]),50,99);
console.log(JSON.stringify({{
  mus:m.positions.map(p=>pos[p]), hits:m.hits, J:m.interval,
  rnd:randomPositions(a.length,30,5), sys:systematicPositions(a.length,30,5),
  uml:evaluateMus([{{book:1000,audited:400}},{{book:900,audited:900}}],m.interval,90,null).uml}}));""")

    s, _, info = select_mus(df, "Amount", 50, 99)
    assert js["mus"] == s.index.tolist()
    assert js["hits"] == s["Hits"].tolist()
    assert js["J"] == info["sampling_interval"]
    assert js["rnd"] == select_random(df, "Amount", 30, 5).index.tolist()
    assert js["sys"] == select_systematic(df, "Amount", 30, 5).index.tolist()
    py = evaluate_mus([("a", 1000, 400), ("b", 900, 900)], info["sampling_interval"], 90)
    assert js["uml"] == pytest.approx(py["upper_misstatement_limit"], rel=1e-12)

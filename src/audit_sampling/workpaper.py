"""Excel working paper: same layout as the web app (web-src/wp.js).

Sheets: Cover, Sample, Key items (if any), Evaluation, Excluded (MUS, if
any), Method notes. Yellow cells are for the audit team; grey cells are
formulas. The Evaluation sheet recalculates in Excel as audited values are
entered.
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

METHOD = {"mus": "Monetary unit sampling (MUS)", "random": "Simple random selection",
          "systematic": "Systematic selection"}

_F = {
    0: Font(name="Arial", size=10), 1: Font(name="Arial", size=10, bold=True),
    2: Font(name="Arial", size=10, bold=True, color="FFFFFF"),
    3: Font(name="Arial", size=14, bold=True, color="1F3864"),
    4: Font(name="Arial", size=9, italic=True, color="595959"),
    5: Font(name="Arial", size=11, bold=True)}
_FILL = {0: None, 2: "1F3864", 3: "FFF2CC", 4: "F2F2F2", 5: "DDEBF7"}
_thin = Side(style="thin", color="BFBFBF")
_B = {0: None, 1: Border(left=_thin, right=_thin, top=_thin, bottom=_thin),
      2: Border(top=_thin, bottom=Side(style="double", color="000000"))}
_N = {0: "General", 164: '#,##0.00;(#,##0.00);"-"', 165: "0.00%", 166: "0.00", 167: "#,##0"}
_A = {"wl": Alignment(wrap_text=True, vertical="center"),
      "wc": Alignment(horizontal="center", vertical="center", wrap_text=True),
      "wt": Alignment(wrap_text=True, vertical="top"), "v": Alignment(vertical="center")}
ST = {"d": (0, 0, 0, 0), "title": (3, 0, 0, 0), "note": (4, 0, 0, 0, "wl"), "label": (1, 0, 0, 0, "v"),
      "sec": (2, 2, 0, 0, "v"), "hdr": (2, 2, 1, 0, "wc"), "t": (0, 0, 1, 0, "v"), "tw": (0, 0, 1, 0, "wl"),
      "g": (0, 0, 1, 0), "n": (0, 0, 1, 164), "i": (0, 0, 1, 167), "p": (0, 0, 1, 165), "f": (0, 0, 1, 166),
      "ti": (0, 3, 1, 0, "v"), "ni": (0, 3, 1, 164), "tc": (0, 4, 1, 0, "wl"), "nc": (0, 4, 1, 164),
      "pc": (0, 4, 1, 165), "fc": (0, 4, 1, 166), "ic": (0, 4, 1, 167), "tl": (1, 0, 2, 0),
      "tn": (1, 0, 2, 164), "box": (0, 3, 1, 0, "wt"), "big": (5, 5, 1, 0, "wl"), "bign": (5, 5, 1, 164)}


def col(i):
    return get_column_letter(i + 1)


class _Sheet:
    """Mirror of the web app's sheet helper: set(row, col0, value, style)."""

    def __init__(self, wb, name, first=False):
        self.ws = wb.active if first else wb.create_sheet(name)
        self.ws.title = name
        self.ws.sheet_view.showGridLines = False
        self.ws.page_setup.paperSize = 9
        self.ws.page_setup.fitToWidth = 1
        self.ws.page_setup.fitToHeight = 0
        self.ws.sheet_properties.pageSetUpPr.fitToPage = True

    def set(self, r, c, v, s="d"):
        cell = self.ws.cell(r, c + 1)
        if isinstance(v, dict):
            cell.value = "=" + v["f"]
        else:
            cell.value = None if v is None or (isinstance(v, float) and pd.isna(v)) else v
        fo, fi, bo, nf, *al = ST[s]
        cell.font = _F[fo]
        if _FILL[fi]:
            cell.fill = PatternFill("solid", fgColor=_FILL[fi])
        if _B[bo]:
            cell.border = _B[bo]
        cell.number_format = _N[nf]
        if al:
            cell.alignment = _A[al[0]]
        return self

    def merge(self, r1, c1, r2, c2, s=None):
        if s:
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    if self.ws.cell(r, c + 1).value is None and not (r == r1 and c == c1):
                        self.set(r, c, None, s)
        self.ws.merge_cells(f"{col(c1)}{r1}:{col(c2)}{r2}")

    def widths(self, ws_):
        for i, w in enumerate(ws_):
            self.ws.column_dimensions[col(i)].width = w

    def height(self, r, h):
        self.ws.row_dimensions[r].height = h

    def footer(self, meta):
        f = self.ws.oddFooter
        f.left.text, f.left.size = meta.get("wpref") or "", 8
        f.center.text, f.center.size = "Page &P of &N", 8
        f.right.text, f.right.size = meta.get("client") or "", 8


def _clean(v):
    if v is None:
        return None
    if isinstance(v, pd.Timestamp):
        return v.strftime("%Y-%m-%d")
    if hasattr(v, "item"):
        v = v.item()
    if isinstance(v, float) and pd.isna(v):
        return None
    return v


def build_workpaper(path, m):
    """Write the working paper. `m` is a dict with the same keys as the web app's model."""
    mus = m["method"] == "mus"
    meta = m.get("meta") or {}
    wb = Workbook()
    method = METHOD[m["method"]]

    # ---------- Cover ----------
    cv = _Sheet(wb, "Cover", first=True)
    cv.widths([42, 20, 16, 16, 3, 16, 22])
    cv.ws.sheet_properties.tabColor = "1F3864"
    cv.footer(meta)
    cv.set(1, 0, "Audit sampling working paper", "title"); cv.merge(1, 0, 1, 6); cv.height(1, 24)
    cv.set(2, 0, "Yellow cells are completed by the audit team. Grey cells are calculated. "
                 "Prepared with audit-sampling-toolkit.", "note"); cv.merge(2, 0, 2, 6)
    objective = meta.get("objective") or (
        f"To test {meta.get('area') or 'the balance'} for material misstatement by examining a "
        "sample selected in accordance with ISA 530.")
    head = [("Client", meta.get("client")), ("Period end", meta.get("period")),
            ("WP reference", meta.get("wpref")), ("Audit area / account", meta.get("area")),
            ("Assertion(s) tested", meta.get("assertion")), ("Objective", objective)]
    for i, (k, v) in enumerate(head):
        r = 4 + i
        s = "tw" if k == "Objective" else ("t" if v else "ti")
        cv.set(r, 0, k, "label"); cv.set(r, 1, v or None, s); cv.merge(r, 1, r, 3, s)
    cv.height(9, 42)
    for i, (k, v) in enumerate([("Prepared by", meta.get("preparedBy")), ("Date", meta.get("preparedOn")),
                                ("Reviewed by", None), ("Date", None)]):
        cv.set(4 + i, 5, k, "label"); cv.set(4 + i, 6, v or None, "ti")

    R = {}
    state = {"r": 11}

    def sec(t):
        state["r"] += 1
        cv.set(state["r"], 0, t, "sec"); cv.merge(state["r"], 0, state["r"], 6, "sec")
        state["r"] += 1

    def row(k, v, s, key=None, note=None):
        r = state["r"]
        cv.set(r, 0, k, "label"); cv.set(r, 1, v, s)
        if key:
            R[key] = r
        if note:
            cv.set(r, 2, note, "note"); cv.merge(r, 2, r, 6)
        state["r"] += 1

    sec("Population")
    row("Source file", m["source"], "t"); row("Item ID column", m["idCol"], "t")
    row("Amount column", m["amountCol"], "t"); row("Items in population", m["nPop"], "i")
    row("Population value", m["popValue"], "n", "pv")
    row("Balance per trial balance / ledger", None, "ni", "tb", "Enter the balance this population should agree to.")
    row("Difference", {"f": f'IF(B{R["tb"]}="","",B{R["pv"]}-B{R["tb"]})'}, "nc", "diff",
        "Investigate any difference before relying on the sample.")
    sec("Sampling approach")
    row("Method", method, "t")
    if mus:
        row("Confidence level", m["conf"], "p", "conf")
        row("Assurance (reliability) factor", m["rf"], "f", "rf",
            m.get("factorNote") or "Poisson factor for zero expected errors.")
        row("Expansion factor", m["ef"], "f", "ef")
    row("Tolerable misstatement", m["tm"], "n", "tm")
    if mus:
        row("Expected misstatement", m.get("em") or 0, "n", "em")
    row("Key item threshold (tested 100%)", "None" if m["thr"] is None else m["thr"],
        "t" if m["thr"] is None else "n")
    row("Key items: number", len(m["key"]), "i", "kn"); row("Key items: value", m["keyValue"], "n", "kv")
    row("Sampled population value (positive items)" if mus else "Sampled population value",
        m["sampledValue"], "n", "spv")
    if mus:
        row("Sampling interval", m["interval"], "n", "J"); row("Random start", m["start"], "n")
        row("Selection points", m["points"], "i")
    else:
        row("Sample size", m["points"], "i")
    row("Items selected", len(m["sample"]), "i"); row("Seed (re-performs the selection)", m["seed"], "g")
    if mus and len(m["excluded"]):
        row("Zero / negative items (Excluded sheet)", len(m["excluded"]), "i", None,
            "Not selectable by MUS: test them separately.")
    sec("Results (calculated on the Evaluation sheet)")
    row("Items still to test", {"f": "Evaluation!B8"}, "ic")
    row("Exceptions noted (sample and key items)", {"f": "Evaluation!B9"}, "ic")
    row("Upper misstatement limit, incl. key items" if mus else "Projected misstatement, incl. key items",
        {"f": "Evaluation!B20" if mus else "Evaluation!B18"}, "nc")
    row("Tolerable misstatement", {"f": f'B{R["tm"]}'}, "nc")
    r = state["r"]
    cv.set(r, 0, "Result", "label"); cv.set(r, 1, {"f": "Evaluation!B22"}, "big"); cv.merge(r, 1, r, 6, "big")
    cv.height(r, 32); state["r"] += 1
    sec("Auditor's conclusion")
    r = state["r"]
    cv.set(r, 0, "Record the nature and cause of any exceptions, the projected misstatement and your "
                 "overall conclusion (ISA 530.12-15).", "note"); cv.merge(r, 0, r, 6)
    cv.set(r + 1, 0, None, "box"); cv.merge(r + 1, 0, r + 5, 6, "box")

    # ---------- Sample / Key items ----------
    def test_sheet(name, items, with_mus):
        sh = _Sheet(wb, name)
        sh.ws.page_setup.orientation = "landscape"
        sh.ws.print_title_rows = "4:4"
        sh.footer(meta)
        cols = [("Sample no", 8, "no", "i"), ("Item ID", 16, "id", "t"), ("Book value", 15, "book", "n")]
        if with_mus:
            cols += [("Hits", 6, "hits", "i"), ("Selection point", 16, "point", "n"), ("Top stratum", 9, "top", "t")]
        cols += [("Audited value", 15, "audited", "ni"), ("Misstatement", 15, "=mis", "nc")]
        if with_mus:
            cols += [("Tainting", 10, "=taint", "pc")]
        cols += [("Exception?", 11, None, "ti"), ("Evidence / reference", 22, None, "ti"),
                 ("Tested by", 11, None, "ti"), ("Comments", 30, None, "ti")]
        n_fixed = len(cols)
        cols += [(c, min(40, max(10, len(str(c)) + 2)), ("raw", c), None) for c in m["cols"]]
        L = {h: col(i) for i, (h, *_rest) in enumerate(cols)}
        sh.widths([w for _, w, _, _ in cols])
        sh.ws.freeze_panes = "C5"
        span = min(n_fixed, 10) - 1
        sh.set(1, 0, f"Sample selected: {method}" if name == "Sample" else "Key items: tested 100%", "title")
        sh.merge(1, 0, 1, span); sh.height(1, 22)
        parts = [meta.get("wpref") and f"WP {meta['wpref']}", meta.get("client"),
                 meta.get("period") and f"Period end {meta['period']}"]
        sh.set(2, 0, "  |  ".join(p for p in parts if p) or "Complete the Cover sheet header.", "note")
        sh.merge(2, 0, 2, span)
        sh.set(3, 0, "Enter the audited value for every item. Misstatement = book value - audited value "
                     "(positive = overstatement). Ledger data is shown to the right for reference.", "note")
        sh.merge(3, 0, 3, span)
        for i, (h, *_rest) in enumerate(cols):
            sh.set(4, i, h, "hdr")
        sh.height(4, 30)
        first, last = 5, 5 + max(len(items), 1) - 1
        for j, it in enumerate(items):
            rr = first + j
            for i, (h, _w, k, s) in enumerate(cols):
                if k == "=mis":
                    sh.set(rr, i, {"f": f'IF({L["Audited value"]}{rr}="","",{L["Book value"]}{rr}-{L["Audited value"]}{rr})'}, s)
                elif k == "=taint":
                    sh.set(rr, i, {"f": f'IF(OR({L["Misstatement"]}{rr}="",{L["Top stratum"]}{rr}="Yes",'
                                        f'{L["Book value"]}{rr}=0),"",{L["Misstatement"]}{rr}/{L["Book value"]}{rr})'}, s)
                elif isinstance(k, tuple):
                    v = _clean(it["row"].get(k[1]))
                    st = "n" if (k[1] == m["amountCol"] and isinstance(v, (int, float))) else (
                        "g" if isinstance(v, (int, float)) else "t")
                    sh.set(rr, i, v, st)
                elif k == "top":
                    sh.set(rr, i, "Yes" if it.get("top") else "No", s)
                else:
                    sh.set(rr, i, _clean(it.get(k)) if k else None, s)
        tr = last + 1
        sh.set(tr, 0, None, "tl"); sh.set(tr, 1, "Total", "tl")
        for i, (h, *_rest) in enumerate(cols[:n_fixed]):
            if i > 1:
                if h in ("Book value", "Audited value", "Misstatement"):
                    sh.set(tr, i, {"f": f"SUM({col(i)}{first}:{col(i)}{last})"}, "tn")
                else:
                    sh.set(tr, i, None, "tl")
        dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
        dv.add(f'{L["Exception?"]}{first}:{L["Exception?"]}{last}')
        sh.ws.add_data_validation(dv)
        return {"first": first, "last": last, "L": L}

    sm = test_sheet("Sample", m["sample"], mus)
    ky = test_sheet("Key items", m["key"], False) if len(m["key"]) else None

    # ---------- Evaluation ----------
    ev = _Sheet(wb, "Evaluation")
    ev.widths([46, 20, 3, 8, 12, 18, 12, 10, 18]); ev.footer(meta)
    f, l, L = sm["first"], sm["last"], sm["L"]

    def rg(h):
        return f"Sample!${L[h]}${f}:${L[h]}${l}"

    def kr(h):
        return f"'Key items'!${ky['L'][h]}${ky['first']}:${ky['L'][h]}${ky['last']}"

    ev.set(1, 0, "Evaluation: monetary unit sampling" if mus else "Evaluation: projection of misstatement", "title")
    ev.merge(1, 0, 1, 8); ev.height(1, 22)
    ev.set(2, 0, "Recalculates automatically as audited values are entered on the Sample and Key items sheets.", "note")
    ev.merge(2, 0, 2, 8)

    def E(rr, k, v, s):
        ev.set(rr, 0, k, "label"); ev.set(rr, 1, v, s)

    ev.set(4, 0, "Inputs", "sec"); ev.merge(4, 0, 4, 1, "sec")
    if mus:
        E(5, "Sampling interval", {"f": f"Cover!B{R['J']}"}, "nc")
        E(6, "Confidence level", {"f": f"Cover!B{R['conf']}"}, "pc")
    else:
        E(5, "Sampled population value", {"f": f"Cover!B{R['spv']}"}, "nc")
        E(6, "Book value of sample items", {"f": f"SUM({rg('Book value')})"}, "nc")
    E(7, "Tolerable misstatement", {"f": f"Cover!B{R['tm']}"}, "nc")
    E(8, "Items still to test", {"f": f"COUNTBLANK({rg('Audited value')})"
                                      + (f"+COUNTBLANK({kr('Audited value')})" if ky else "")}, "ic")
    E(9, "Exceptions noted (non-zero misstatements)",
      {"f": f'COUNTIF({rg("Misstatement")},"<>0")-COUNTBLANK({rg("Misstatement")})'
            + (f'+COUNTIF({kr("Misstatement")},"<>0")-COUNTBLANK({kr("Misstatement")})' if ky else "")}, "ic")
    ev.set(11, 0, "Results", "sec"); ev.merge(11, 0, 11, 1, "sec")
    key_over = f'SUMIF({kr("Misstatement")},">0")' if ky else "0"
    key_under = f'-SUMIF({kr("Misstatement")},"<0")' if ky else "0"
    if mus:
        E(12, "Overstatement errors in sample (below interval)", {"f": f'COUNTIF({rg("Tainting")},">0")'}, "ic")
        E(13, "Basic precision", {"f": "GAMMAINV($B$6,1,1)*$B$5"}, "nc")
        E(14, "Projected misstatement (sample)", {"f": f'SUMIF({rg("Tainting")},">0")*$B$5'}, "nc")
        E(15, "Incremental allowance for sampling risk", {"f": "SUM($I$27:$I$2000)-B14"}, "nc")
        E(16, "Top stratum overstatement (actual)",
          {"f": f'SUMIFS({rg("Misstatement")},{rg("Top stratum")},"Yes",{rg("Misstatement")},">0")'}, "nc")
        E(17, "Upper misstatement limit (sample)", {"f": "B13+SUM($I$27:$I$2000)+B16"}, "nc")
        E(18, "Key items overstatement (actual)", {"f": key_over}, "nc")
        E(19, "Projected understatement (evaluate separately)",
          {"f": f'-SUMIF({rg("Tainting")},"<0")*$B$5-SUMIFS({rg("Misstatement")},{rg("Top stratum")},"Yes",'
                f'{rg("Misstatement")},"<0")+{key_under}'}, "nc")
        ev.set(20, 0, "Upper misstatement limit, incl. key items", "tl"); ev.set(20, 1, {"f": "B17+B18"}, "tn")
        ev.set(22, 0, "Result", "label")
        ev.set(22, 1, {"f": 'IF(B8>0,"Testing incomplete: "&B8&" item(s) still to test.",IF(B20<=B7,'
                            '"Accept: the upper misstatement limit is within tolerable misstatement.",'
                            '"Do not accept: the upper misstatement limit exceeds tolerable misstatement. '
                            'Extend testing, propose an adjustment or perform other procedures."))'}, "big")
        ev.merge(22, 1, 22, 8, "big"); ev.height(22, 32)
        ev.set(25, 0, "Errors ranked by tainting (largest first)", "sec"); ev.merge(25, 0, 25, 8, "sec")
        for i, h in enumerate(["Rank", "Tainting", "Projected misstatement", "UL factor", "Factor step", "Adds to limit"]):
            ev.set(26, 3 + i, h, "hdr")
        ev.height(26, 30)
        ev.set(26, 0, "Each error adds its projected misstatement times the step in the Poisson upper limit factor.", "note")
        for i in range(1, max(len(m["sample"]), 1) + 1):
            rr = 26 + i
            ev.set(rr, 3, i, "i")
            ev.set(rr, 4, {"f": f'IF(D{rr}>$B$12,"",LARGE({rg("Tainting")},D{rr}))'}, "pc")
            ev.set(rr, 5, {"f": f'IF(E{rr}="","",E{rr}*$B$5)'}, "nc")
            ev.set(rr, 6, {"f": f'IF(E{rr}="","",GAMMAINV($B$6,D{rr}+1,1))'}, "fc")
            prev = "GAMMAINV($B$6,1,1)" if i == 1 else f"G{rr - 1}"
            ev.set(rr, 7, {"f": f'IF(E{rr}="","",G{rr}-{prev})'}, "fc")
            ev.set(rr, 8, {"f": f'IF(E{rr}="","",F{rr}*H{rr})'}, "nc")
    else:
        E(12, "Net misstatement in sample", {"f": f"SUM({rg('Misstatement')})"}, "nc")
        E(13, "Misstatement rate (ratio)", {"f": "IF(B6=0,0,B12/B6)"}, "pc")
        E(14, "Projected misstatement (ratio method)", {"f": "B13*B5"}, "nc")
        E(15, "Key items misstatement (actual)", {"f": f"SUM({kr('Misstatement')})" if ky else "0"}, "nc")
        ev.set(18, 0, "Projected misstatement, incl. key items", "tl"); ev.set(18, 1, {"f": "B14+B15"}, "tn")
        ev.set(19, 0, "Non-statistical projection: no sampling risk allowance is calculated. If the result is "
                      "close to tolerable, extend testing (ISA 530.A23).", "note"); ev.merge(19, 0, 19, 8)
        ev.set(22, 0, "Result", "label")
        ev.set(22, 1, {"f": 'IF(B8>0,"Testing incomplete: "&B8&" item(s) still to test.",IF(ABS(B18)<=B7,'
                            '"Accept: projected misstatement is within tolerable misstatement.",'
                            '"Do not accept: projected misstatement exceeds tolerable misstatement."))'}, "big")
        ev.merge(22, 1, 22, 8, "big"); ev.height(22, 32)

    # ---------- Excluded ----------
    if len(m["excluded"]):
        ex = _Sheet(wb, "Excluded")
        ex.ws.page_setup.orientation = "landscape"; ex.ws.print_title_rows = "3:3"; ex.footer(meta)
        ex.set(1, 0, "Zero and negative items: not selectable by MUS, test separately", "title")
        ex.merge(1, 0, 1, max(len(m["cols"]) - 1, 3))
        ex.widths([min(40, max(10, len(str(c)) + 2)) for c in m["cols"]])
        for i, c in enumerate(m["cols"]):
            ex.set(3, i, c, "hdr")
        for j, it in enumerate(m["excluded"]):
            for i, c in enumerate(m["cols"]):
                v = _clean(it["row"].get(c))
                ex.set(4 + j, i, v, "n" if c == m["amountCol"] else ("g" if isinstance(v, (int, float)) else "t"))

    # ---------- Method notes ----------
    nt = _Sheet(wb, "Method notes"); nt.widths([110]); nt.footer(meta)
    notes = [
        ("Method notes", "title"),
        ("Sample size (MUS): interval = (tolerable - expected x expansion factor) / assurance factor; "
         "sample size = sampled value / interval, rounded up.", "t"),
        ("Assurance factors are Poisson upper limits for zero errors (2.31 at 90%, 3.00 at 95%). A firm factor "
         "can be entered instead; the confidence level is then 1 - e^(-factor).", "t"),
        ("Expansion factors default to the AICPA Audit Sampling guide (1.30 at 80% to 1.90 at 99%) and can be "
         "replaced by firm values.", "t"),
        ("MUS selection: every interval-th currency unit from a random start. Items at or above the interval are "
         "always selected (top stratum) and their misstatement is taken as actual.", "t"),
        ("Evaluation: tainting = misstatement / book value. Upper misstatement limit = basic precision + projected "
         "misstatements ranked by tainting x step in the Poisson factor + top stratum and key item misstatements. "
         "Poisson factors use GAMMA.INV(confidence, errors + 1, 1).", "t"),
        ("Random and systematic samples are projected with the ratio method (misstatement / book value of sample x "
         "sampled population value). No statistical sampling risk allowance is calculated.", "t"),
        ("Reproducibility: the selection uses a seeded Mulberry32 generator. The same file, settings and seed "
         "re-perform the same selection in the web app and the Python package.", "t"),
        ("References: ISA 530 Audit Sampling; AICPA Audit Guide, Audit Sampling. This tool supports, and does not "
         "replace, professional judgement and your firm's methodology.", "note")]
    for i, (t, s) in enumerate(notes):
        nt.set(i + 1, 0, t, s)
        if i:
            nt.height(i + 1, 30)
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


def read_population(path, sheet=0):
    if str(path).lower().endswith(".csv"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet)


def read_parameters(path):
    """Label -> value pairs from the Cover sheet (columns A and B)."""
    df = pd.read_excel(path, sheet_name="Cover", header=None, usecols="A:B")
    out = {}
    for k, v in zip(df[0], df[1]):
        if isinstance(k, str) and k not in out and not (isinstance(v, float) and pd.isna(v)):
            out[k] = v
    return out


def _read_test_sheet(path, sheet):
    df = pd.read_excel(path, sheet_name=sheet, header=3)
    return df[pd.to_numeric(df["Sample no"], errors="coerce").notna()]


def read_results(path):
    """Completed Sample sheet: list of (sample no, book value, audited value)."""
    df = _read_test_sheet(path, "Sample")
    missing = df["Audited value"].isna().sum()
    if missing:
        raise ValueError(f"{missing} sampled item(s) have no 'Audited value' yet. "
                         "Fill every yellow cell before evaluating.")
    return list(zip(df["Item ID"], df["Book value"], df["Audited value"]))


def read_key_item_misstatement(path):
    """Net overstatement found in key items (0 if there is no Key items sheet)."""
    try:
        df = _read_test_sheet(path, "Key items")
    except ValueError:
        return 0.0
    diff = (df["Book value"] - df["Audited value"]).fillna(0)
    return float(diff[diff > 0].sum())

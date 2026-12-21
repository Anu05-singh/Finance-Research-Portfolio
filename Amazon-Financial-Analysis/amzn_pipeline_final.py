#!/usr/bin/env python3
"""
AMZN analytics pipeline:  LOAD -> VALIDATE -> TRANSFORM -> EXPORT (xlsx, json, html)

Offline by design. Inputs are hard-coded, mostly from Amazon's Q1/Q2 2026 earnings releases and the
Q2 call, plus some secondary summaries (GuruFocus, Investing.com, StockTitan, AlphaSense); the source
string beside each figure says which. To refresh, edit QUARTERLY / SCALARS only.
Usage:  python amzn_pipeline.py [output_dir]
All $ figures are US$ billions unless stated.
"""
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill

OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("/mnt/user-data/outputs")
AS_OF = "Q2 2026 (quarter ended 30 Jun 2026, reported 30 Jul 2026)"

# ---------------------------------------------------------------- 1. LOAD
QCOLS = ["Q2 2025", "Q1 2026", "Q2 2026"]
REL = "Amazon Q1/Q2 2026 earnings releases"
QUARTERLY = {  # key: (label, [Q2'25, Q1'26, Q2'26], source); None = not in sources used
    "rev":      ("Net sales", [167.7, 181.5, 200.6], REL),
    "oi":       ("Operating income", [19.2, 23.9, 27.5], REL),
    "ni":       ("Net income", [18.2, 30.3, 62.6], REL),
    "eps":      ("Diluted EPS ($)", [1.68, 2.78, 5.75], REL),
    "na_rev":   ("North America sales", [None, 104.1, 116.2], REL),
    "na_oi":    ("North America operating income", [None, 8.3, 9.1], REL),
    "intl_rev": ("International sales", [None, 39.8, 42.2], REL),
    "intl_oi":  ("International operating income", [None, None, 1.7], "Q2 2026 earnings call highlights (GuruFocus)"),
    "aws_rev":  ("AWS sales", [30.9, 37.6, 42.2], REL + "; Q2'25 derived from 36.7% YoY growth"),
    "aws_oi":   ("AWS operating income", [10.2, 14.2, 16.6], REL),
}
SCALARS = {  # key: (label, value, unit, source)
    "fx_usd_inr": ("USD/INR spot rate (approx., for reference only)", 96.5, "INR/USD",
                    "RBI reference rate archive + live quotes, mid-Sep 2026; edit for the day's actual rate"),
    "ttm_rev_q1": ("TTM net sales at Q1 2026", 742.8, "$B", "Investing.com Q1 2026 slides summary"),
    "ttm_oi_q1":  ("TTM operating income at Q1 2026", 85.4, "$B", "Investing.com Q1 2026 slides summary"),
    "ttm_ni_q1":  ("TTM net income at Q1 2026", 90.8, "$B", "Investing.com Q1 2026 slides summary"),
    "ocf":        ("TTM operating cash flow (Q2 2026)", 161.4, "$B", "Q2 2026 release"),
    "ocf_prior":  ("TTM operating cash flow (Q2 2025)", 121.1, "$B", "Q2 2026 release"),
    "fcf":        ("TTM free cash flow (Q2 2026)", -7.6, "$B", "Q2 2026 release"),
    "fcf_prior":  ("TTM free cash flow (Q2 2025)", 18.2, "$B", "Q2 2026 release"),
    "capex_q2":   ("Cash capex, Q2 2026", 53.1, "$B", "Q2 2026 earnings call highlights"),
    "capex_guide": ("2026 capex guidance", 220.0, "$B", "Q2 2026 call (Jassy): raised from ~$200B on memory costs; also CNBC 30 Jul 2026"),
    "nonop_q2":   ("Q2 non-operating pre-tax income (mainly Anthropic)", 53.4, "$B", "Q2 2026 release"),
    "oneoff_q2":  ("Q2 one-off benefits in operating income (approx.)", 1.2, "$B", "Tariff refunds 0.6 + energy contracts 0.6; AlphaSense summary"),
    "aws_deriv":  ("AWS derivative accounting gain in Q2 (approx.)", 0.6, "$B", "ASSUMPTION: energy-contract fair-value gain (AlphaSense) sits in AWS; consistent with CFO's +650bp reported vs +520bp ex-gain margin expansion"),
    "debt":       ("Debt, 30 Jun 2026", 128.894, "$B", "StockTitan 8-K summary; verify vs 10-Q"),
    "cash":       ("Cash, 30 Jun 2026", 78.213, "$B", "StockTitan 8-K summary; VERIFY whether this excludes marketable securities"),
    "shares":     ("Shares outstanding", 10.783, "B", "StockTitan 8-K summary"),
    "aws_backlog": ("AWS backlog", 496.0, "$B", "Q2 2026 earnings call"),
    "q3_rev_lo":  ("Q3 2026 net sales guidance, low", 197.0, "$B", "Q2 2026 release"),
    "q3_rev_hi":  ("Q3 2026 net sales guidance, high", 202.0, "$B", "Q2 2026 release"),
    "q3_oi_lo":   ("Q3 2026 operating income guidance, low", 22.5, "$B", "Q2 2026 release"),
    "q3_oi_hi":   ("Q3 2026 operating income guidance, high", 26.5, "$B", "Q2 2026 release"),
    "q3_25_oi":   ("Q3 2025 operating income", 17.4, "$B", "Q2 2026 release (guidance comparison)"),
    "na_yoy":     ("North America sales growth YoY (reported)", 0.16, "%", REL),
    "intl_yoy":   ("International sales growth YoY (reported)", 0.15, "%", REL),
    "aws_yoy":    ("AWS sales growth YoY (reported)", 0.367, "%", REL),
}
DCF = dict(  # ILLUSTRATIVE assumptions, not forecasts or guidance
    wacc=0.09, g=0.03, tax=0.18, investments=0.0,
)
SEGMENT = dict(  # ILLUSTRATIVE 5-year segment build feeding the DCF; not forecasts or guidance
    na_growth=[0.08, 0.07, 0.07, 0.06, 0.06], intl_growth=[0.10, 0.09, 0.08, 0.08, 0.07],
    aws_growth=[0.28, 0.24, 0.20, 0.17, 0.15],
    na_margin=[0.075, 0.078, 0.080, 0.082, 0.085], intl_margin=[0.045, 0.050, 0.055, 0.060, 0.065],
    aws_margin=[0.380, 0.385, 0.390, 0.395, 0.400],
    da_pct=[0.085, 0.085, 0.084, 0.083, 0.082], capex_pct=[0.22, 0.20, 0.19, 0.18, 0.17],
    nwc_pct=[0.0, 0.0, 0.0, 0.0, 0.0],
)


# ---------------------------------------------------------------- 2. VALIDATE
def validate():
    q = {k: v[1] for k, v in QUARTERLY.items()}
    s = {k: v[1] for k, v in SCALARS.items()}
    for i in (1, 2):  # segment sales sum to total (rounding tolerance 0.2)
        seg = q["na_rev"][i] + q["intl_rev"][i] + q["aws_rev"][i]
        assert abs(seg - q["rev"][i]) < 0.2, f"segment sales mismatch {QCOLS[i]}: {seg}"
    assert abs(q["na_oi"][2] + q["intl_oi"][2] + q["aws_oi"][2] - q["oi"][2]) < 0.2, "segment OI mismatch"
    capex_now, capex_prior = s["ocf"] - s["fcf"], s["ocf_prior"] - s["fcf_prior"]
    assert abs((capex_now - capex_prior) - 66.1) < 0.15, "capex delta should match reported $66.1B"
    assert abs(q["rev"][2] / q["rev"][0] - 1 - 0.196) < 0.005, "revenue growth check"
    return True


# ---------------------------------------------------------------- 3. TRANSFORM
def dcf_value(d=DCF, growth=None, margin=None, reinv=None, base_rev=None, net_debt=0.0, shares=1.0, wacc=None, g=None):
    wacc = d["wacc"] if wacc is None else wacc
    g = d["g"] if g is None else g
    rev, fcfs = base_rev, []
    for gr, mg, rv in zip(growth, margin, reinv):
        rev *= 1 + gr
        fcfs.append(rev * mg * (1 - d["tax"]) - rev * rv)
    pv = sum(f / (1 + wacc) ** (i + 1) for i, f in enumerate(fcfs))
    tv = fcfs[-1] * (1 + g) / (wacc - g)
    ev = pv + tv / (1 + wacc) ** 5
    eq = ev - net_debt + d["investments"]
    return dict(fcfs=fcfs, ev=ev, equity=eq, per_share=eq / shares, tv_share=tv / (1 + wacc) ** 5 / ev)


def segment_projection(q):
    """5-year NA/Intl/AWS revenue & EBIT build. Bases = Q2 2026 x4 (annualized run-rate).
    Returns (base_rev, growth[], margin[], reinv[]) for dcf_value(), mirroring the Excel Model sheet."""
    na0, intl0, aws0 = q["na_rev"][2] * 4, q["intl_rev"][2] * 4, q["aws_rev"][2] * 4
    na, intl, aws = na0, intl0, aws0
    rev_list, ebit_list = [], []
    for i in range(5):
        na *= 1 + SEGMENT["na_growth"][i]
        intl *= 1 + SEGMENT["intl_growth"][i]
        aws *= 1 + SEGMENT["aws_growth"][i]
        rev_list.append(na + intl + aws)
        ebit_list.append(na * SEGMENT["na_margin"][i] + intl * SEGMENT["intl_margin"][i] + aws * SEGMENT["aws_margin"][i])
    base = na0 + intl0 + aws0
    growth, prev = [], base
    for rv in rev_list:
        growth.append(rv / prev - 1)
        prev = rv
    margin = [e / r for e, r in zip(ebit_list, rev_list)]
    reinv = [SEGMENT["capex_pct"][i] - SEGMENT["da_pct"][i] + SEGMENT["nwc_pct"][i] for i in range(5)]
    return base, growth, margin, reinv


def transform():
    q = {k: v[1] for k, v in QUARTERLY.items()}
    s = {k: v[1] for k, v in SCALARS.items()}
    m = {}
    m["rev_yoy"] = q["rev"][2] / q["rev"][0] - 1
    m["oi_yoy"] = q["oi"][2] / q["oi"][0] - 1
    m["op_margin"] = [o / r for o, r in zip(q["oi"], q["rev"])]
    m["norm_oi"] = q["oi"][2] - s["oneoff_q2"]
    m["norm_margin"] = m["norm_oi"] / q["rev"][2]
    m["aws_margin"] = [o / r for o, r in zip(q["aws_oi"], q["aws_rev"])]
    m["aws_margin_adj"] = (q["aws_oi"][2] - s["aws_deriv"]) / q["aws_rev"][2]
    m["na_margin"] = q["na_oi"][2] / q["na_rev"][2]
    m["intl_margin"] = q["intl_oi"][2] / q["intl_rev"][2]
    m["aws_rev_mix"] = q["aws_rev"][2] / q["rev"][2]
    m["aws_oi_mix"] = q["aws_oi"][2] / q["oi"][2]
    m["aws_qoq"] = q["aws_rev"][2] / q["aws_rev"][1] - 1
    m["ttm_rev"] = s["ttm_rev_q1"] - q["rev"][0] + q["rev"][2]
    m["ttm_oi"] = s["ttm_oi_q1"] - q["oi"][0] + q["oi"][2]
    m["ttm_ni"] = s["ttm_ni_q1"] - q["ni"][0] + q["ni"][2]
    m["ttm_margin"] = m["ttm_oi"] / m["ttm_rev"]
    m["capex_net"] = s["ocf"] - s["fcf"]
    m["capex_net_prior"] = s["ocf_prior"] - s["fcf_prior"]
    m["capex_pct_rev"] = m["capex_net"] / m["ttm_rev"]
    m["ocf_yoy"] = s["ocf"] / s["ocf_prior"] - 1
    m["fcf_margin"] = s["fcf"] / m["ttm_rev"]
    m["ocf_to_oi"] = s["ocf"] / m["ttm_oi"]
    m["guide_stepup"] = s["capex_guide"] / m["capex_net"] - 1
    m["net_debt"] = s["debt"] - s["cash"]
    m["q3_rev_mid"] = (s["q3_rev_lo"] + s["q3_rev_hi"]) / 2
    m["q3_oi_mid"] = (s["q3_oi_lo"] + s["q3_oi_hi"]) / 2
    m["q3_margin_mid"] = m["q3_oi_mid"] / m["q3_rev_mid"]
    m["q3_vs_q2"] = m["q3_rev_mid"] / q["rev"][2] - 1
    m["q3_oi_yoy"] = m["q3_oi_mid"] / s["q3_25_oi"] - 1
    m["nonop_to_ni"] = s["nonop_q2"] / q["ni"][2]
    seg_base, seg_growth, seg_margin, seg_reinv = segment_projection(q)
    m["dcf"] = dcf_value(growth=seg_growth, margin=seg_margin, reinv=seg_reinv,
                          base_rev=seg_base, net_debt=m["net_debt"], shares=s["shares"])
    return m


# ---------------------------------------------------------------- 4a. EXPORT: EXCEL
AR = "Arial"
F_IN, F_TX = Font(name=AR, color="0000FF"), Font(name=AR)
F_LK, F_B = Font(name=AR, color="008000"), Font(name=AR, bold=True)
F_H = Font(name=AR, bold=True, color="FFFFFF")
FILL_H, FILL_Y = PatternFill("solid", fgColor="1F3864"), PatternFill("solid", fgColor="FFFF00")
NUM, PCT, EPS = "#,##0.0;(#,##0.0);-", "0.0%;(0.0%);-", "$#,##0.00"
MULT = "0.0x"


def hdr(ws, row, labels):
    for i, t in enumerate(labels, 1):
        c = ws.cell(row=row, column=i, value=t)
        c.font, c.fill = F_H, FILL_H
        c.alignment = Alignment(horizontal="left" if i == 1 else "center", wrap_text=True)


def build_inputs(wb):
    ws = wb.active
    ws.title = "Inputs"
    ws["A1"], ws["A1"].font = "Amazon (AMZN) - Inputs", Font(name=AR, bold=True, size=14)
    ws["A2"] = "Blue = hard-coded from source (edit here only). Yellow = key assumption. $ billions unless stated."
    ws["A2"].font = Font(name=AR, italic=True)
    ws["A3"] = f"As of {AS_OF}"
    ws["A3"].font = F_TX
    hdr(ws, 5, ["Quarterly data", *QCOLS, "Source / note"])
    R, r = {}, 6
    for key, (label, vals, src) in QUARTERLY.items():
        R[key] = r
        ws.cell(row=r, column=1, value=label).font = F_TX
        for j, v in enumerate(vals):
            if v is not None:
                c = ws.cell(row=r, column=2 + j, value=v)
                c.font, c.number_format = F_IN, EPS if key == "eps" else NUM
        ws.cell(row=r, column=5, value=src).font = F_TX
        r += 1
    r += 1
    hdr(ws, r, ["Scalar inputs", "Value", "Unit", "", "Source / note"])
    r += 1
    for key, (label, val, unit, src) in SCALARS.items():
        R[key] = r
        ws.cell(row=r, column=1, value=label).font = F_TX
        c = ws.cell(row=r, column=2, value=val)
        c.font, c.number_format = F_IN, (PCT if unit == "%" else "#,##0.000" if key in ("shares", "debt", "cash") else NUM)
        ws.cell(row=r, column=3, value=unit).font = F_TX
        ws.cell(row=r, column=5, value=src).font = F_TX
        r += 1
    ws.column_dimensions["A"].width = 56
    for col in "BCD":
        ws.column_dimensions[col].width = 12
    ws.column_dimensions["E"].width = 70
    ws.freeze_panes = "B6"
    return R


def build_analysis(wb, R):
    ws = wb.create_sheet("Analysis")
    ws["A1"], ws["A1"].font = "Amazon (AMZN) - Analysis (all formulas)", Font(name=AR, bold=True, size=14)
    A = {}
    st = {"r": 3}

    def q(key, col):
        return f"Inputs!{col}{R[key]}"

    def s(key):
        return f"Inputs!$B${R[key]}"

    def section(title, cols=None):
        hdr(ws, st["r"], [title, *(cols or ["Value"])])
        st["r"] += 1

    def line(key, label, cells, fmt, note=""):
        r = st["r"]
        A[key] = r
        ws.cell(row=r, column=1, value=label).font = F_TX
        for col, f in cells.items():
            c = ws[f"{col}{r}"]
            c.value, c.font, c.number_format = f, F_TX, fmt
        if note:
            ws.cell(row=r, column=5, value=note).font = Font(name=AR, italic=True)
        st["r"] += 1

    def g(key, col, den, num):  # guarded ratio
        return f'=IF(OR({q(den, col)}="",{q(num, col)}=""),"",{q(num, col)}/{q(den, col)})'

    section("Growth and margins", QCOLS)
    line("rev_yoy", "Net sales growth YoY", {"D": f"={q('rev','D')}/{q('rev','B')}-1"}, PCT,
         "Flattered: Prime Day moved into Q2 2026 (Q3 in 2025); Amazon said Q3 growth ~400bp higher ex-Prime Day")
    line("oi_yoy", "Operating income growth YoY", {"D": f"={q('oi','D')}/{q('oi','B')}-1"}, PCT)
    line("op_margin", "Operating margin", {c: g("rev", c, "rev", "oi") for c in "BCD"}, PCT)
    line("norm_oi", "Operating income ex one-offs ($B)", {"D": f"={q('oi','D')}-{s('oneoff_q2')}"}, NUM,
         "Removes ~$1.2B tariff-refund and energy-contract benefits")
    line("norm_margin", "Operating margin ex one-offs", {"D": f"=D{A['norm_oi']}/{q('rev','D')}"}, PCT)
    st["r"] += 1
    section("Segments", QCOLS)
    line("aws_margin", "AWS operating margin", {c: g("aws_rev", c, "aws_rev", "aws_oi") for c in "BCD"}, PCT,
         "Computed from rounded $B; company cites 39.4% for Q2 2026")
    line("aws_margin_adj", "AWS operating margin ex derivative gain (Q2 2026)",
         {"D": f"=({q('aws_oi','D')}-{s('aws_deriv')})/{q('aws_rev','D')}"}, PCT,
         "Approx. CFO cited +520bp YoY ex-gain vs +650bp reported")
    line("na_margin", "North America operating margin", {c: g("na_rev", c, "na_rev", "na_oi") for c in "BCD"}, PCT)
    line("intl_margin", "International operating margin", {c: g("intl_rev", c, "intl_rev", "intl_oi") for c in "BCD"}, PCT)
    line("aws_rev_mix", "AWS share of net sales", {c: f"={q('aws_rev',c)}/{q('rev',c)}" for c in "BCD"}, PCT)
    line("aws_oi_mix", "AWS share of operating income", {c: f"={q('aws_oi',c)}/{q('oi',c)}" for c in "BCD"}, PCT)
    line("aws_qoq", "AWS sales growth QoQ", {"D": f"={q('aws_rev','D')}/{q('aws_rev','C')}-1"}, PCT)
    st["r"] += 1
    section("Trailing twelve months (roll-forward)")
    line("ttm_rev", "TTM net sales ($B)", {"B": f"={s('ttm_rev_q1')}-{q('rev','B')}+{q('rev','D')}"}, NUM,
         "Roll-forward: TTM at Q1 2026, minus Q2 2025, plus Q2 2026")
    line("ttm_oi", "TTM operating income ($B)", {"B": f"={s('ttm_oi_q1')}-{q('oi','B')}+{q('oi','D')}"}, NUM)
    line("ttm_ni", "TTM net income ($B)", {"B": f"={s('ttm_ni_q1')}-{q('ni','B')}+{q('ni','D')}"}, NUM,
         "Inflated by Anthropic-related non-operating gains")
    line("ttm_margin", "TTM operating margin", {"B": f"=B{A['ttm_oi']}/B{A['ttm_rev']}"}, PCT)
    st["r"] += 1
    section("Cash flow and capital intensity")
    line("ocf_yoy", "TTM operating cash flow growth YoY", {"B": f"={s('ocf')}/{s('ocf_prior')}-1"}, PCT)
    line("capex_net", "TTM net capex, implied (OCF - FCF, $B)", {"B": f"={s('ocf')}-{s('fcf')}"}, NUM)
    line("capex_prior", "Prior-year TTM net capex, implied ($B)", {"B": f"={s('ocf_prior')}-{s('fcf_prior')}"}, NUM)
    line("capex_delta", "Increase in net capex YoY ($B)", {"B": f"=B{A['capex_net']}-B{A['capex_prior']}"}, NUM,
         "Ties to the $66.1B increase in Amazon's release")
    line("capex_pct", "Net capex as % of TTM sales", {"B": f"=B{A['capex_net']}/B{A['ttm_rev']}"}, PCT)
    line("fcf_margin", "FCF margin (TTM)", {"B": f"={s('fcf')}/B{A['ttm_rev']}"}, PCT)
    line("ocf_oi", "OCF / operating income (TTM)", {"B": f"={s('ocf')}/B{A['ttm_oi']}"}, MULT,
         "Above 1x mainly reflects large depreciation add-back")
    line("stepup", "2026 capex guidance vs TTM net capex", {"B": f"={s('capex_guide')}/B{A['capex_net']}-1"}, PCT,
         "Guidance may not be measured identically to net capex")
    st["r"] += 1
    section("Balance sheet and earnings quality")
    line("net_debt", "Net debt ($B)", {"B": f"={s('debt')}-{s('cash')}"}, NUM, "Verify cash definition (see Inputs)")
    line("nd_ocf", "Net debt / TTM OCF", {"B": f"=B{A['net_debt']}/{s('ocf')}"}, MULT)
    line("nonop", "Q2 non-operating income (pre-tax) / Q2 net income", {"B": f"={s('nonop_q2')}/{q('ni','D')}"}, PCT,
         "Pre-tax numerator vs after-tax denominator; directional only")
    st["r"] += 1
    section("Q3 2026 guidance (midpoints)")
    line("q3_rev", "Net sales midpoint ($B)", {"B": f"=AVERAGE({s('q3_rev_lo')},{s('q3_rev_hi')})"}, NUM)
    line("q3_oi", "Operating income midpoint ($B)", {"B": f"=AVERAGE({s('q3_oi_lo')},{s('q3_oi_hi')})"}, NUM)
    line("q3_mg", "Implied operating margin", {"B": f"=B{A['q3_oi']}/B{A['q3_rev']}"}, PCT)
    line("q3_qoq", "Implied sales change vs Q2 2026", {"B": f"=B{A['q3_rev']}/{q('rev','D')}-1"}, PCT,
         "Prime Day timing shift depresses Q3 comparisons")
    line("q3_oi_yoy", "Implied operating income growth YoY", {"B": f"=B{A['q3_oi']}/{s('q3_25_oi')}-1"}, PCT)
    ws.column_dimensions["A"].width = 52
    for col in "BCD":
        ws.column_dimensions[col].width = 13
    ws.column_dimensions["E"].width = 60
    return A


def build_model(wb, R, A):
    """5-year segment revenue/EBIT build -> reinvestment -> unlevered FCF. Feeds the DCF sheet."""
    ws = wb.create_sheet("Model")
    ws["A1"], ws["A1"].font = "Amazon (AMZN) - 5-Year Financial Model", Font(name=AR, bold=True, size=14)
    ws["A2"] = "Yellow = assumption (edit here). Bases = Q2 2026 sales x4 (annualized run-rate). Tax rate links to DCF!B6."
    ws["A2"].font = Font(name=AR, italic=True)

    def put(cell, val, font=F_TX, fmt=None, fill=None):
        c = ws[cell]
        c.value, c.font = val, font
        if fmt:
            c.number_format = fmt
        if fill:
            c.fill = fill

    hdr(ws, 4, ["Segment revenue build ($B)", "Base (Q2'26 x4)", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"])

    def seg_block(row, label, rev_key, growth_key):
        put(f"A{row}", label, F_B)
        put(f"B{row}", f"=Inputs!D{R[rev_key]}*4", F_LK, NUM)
        put(f"A{row+1}", f"{label} growth")
        put(f"A{row+2}", f"{label} revenue ($B)", F_B)
        for i, col in enumerate("CDEFG"):
            prev = f"B{row}" if i == 0 else f"{'BCDEFG'[i]}{row+2}"
            put(f"{col}{row+1}", SEGMENT[growth_key][i], F_IN, PCT, FILL_Y)
            put(f"{col}{row+2}", f"={prev}*(1+{col}{row+1})", F_B, NUM)

    seg_block(5, "North America", "na_rev", "na_growth")
    seg_block(9, "International", "intl_rev", "intl_growth")
    seg_block(13, "AWS", "aws_rev", "aws_growth")

    put("A17", "Total revenue ($B)", F_B)
    put("B17", "=B5+B9+B13", F_B, NUM)
    for col in "CDEFG":
        put(f"{col}17", f"={col}7+{col}11+{col}15", F_B, NUM)

    hdr(ws, 19, ["Segment margins & EBIT ($B)", "", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"])

    def margin_block(row, label, margin_key, rev_row):
        put(f"A{row}", f"{label} EBIT margin")
        put(f"A{row+1}", f"{label} EBIT ($B)", F_B)
        for col in "CDEFG":
            put(f"{col}{row}", SEGMENT[margin_key][{"C": 0, "D": 1, "E": 2, "F": 3, "G": 4}[col]], F_IN, PCT, FILL_Y)
            put(f"{col}{row+1}", f"={col}{rev_row}*{col}{row}", F_B, NUM)

    margin_block(20, "North America", "na_margin", 7)
    margin_block(22, "International", "intl_margin", 11)
    margin_block(24, "AWS", "aws_margin", 15)

    put("A27", "Total EBIT ($B)", F_B)
    put("A28", "Total EBIT margin", F_B)
    for col in "CDEFG":
        put(f"{col}27", f"={col}21+{col}23+{col}25", F_B, NUM)
        put(f"{col}28", f"={col}27/{col}17", F_B, PCT)

    hdr(ws, 30, ["Reinvestment & cash flow", "", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"])
    rows = [(31, "D&A (% of revenue)", "da_pct", PCT, FILL_Y, F_IN),
            (32, "Capex (% of revenue)", "capex_pct", PCT, FILL_Y, F_IN),
            (33, "Change in NWC (% of revenue; +ve = use of cash)", "nwc_pct", PCT, FILL_Y, F_IN)]
    for row, label, key, fmt, fill, font in rows:
        put(f"A{row}", label)
        for i, col in enumerate("CDEFG"):
            put(f"{col}{row}", SEGMENT[key][i], font, fmt, fill)
    put("A34", "Net reinvestment (% of revenue) = Capex - D&A + ΔNWC", F_B)
    put("A35", "Cash tax rate on EBIT (linked to DCF!B6)")
    put("A36", "NOPAT ($B)", F_B)
    put("A37", "Net reinvestment ($B)")
    put("A38", "Unlevered FCF ($B)", F_B)
    put("A39", "Memo: D&A ($B)")
    put("A40", "Memo: Capex ($B)")
    for col in "CDEFG":
        put(f"{col}34", f"={col}32-{col}31+{col}33", F_B, PCT)
        put(f"{col}35", "=DCF!$B$6", F_LK, PCT)
        put(f"{col}36", f"={col}27*(1-{col}35)", F_B, NUM)
        put(f"{col}37", f"={col}17*{col}34", F_TX, NUM)
        put(f"{col}38", f"={col}36-{col}37", F_B, NUM)
        put(f"{col}39", f"={col}17*{col}31", F_TX, NUM)
        put(f"{col}40", f"={col}17*{col}32", F_TX, NUM)

    ws.column_dimensions["A"].width = 56
    for col in "BCDEFG":
        ws.column_dimensions[col].width = 12
    return {"total_rev": 17, "total_margin": 28, "reinv_pct": 34, "fcf": 38}


def build_dcf(wb, R, A, M):
    ws = wb.create_sheet("DCF")
    ws["A1"], ws["A1"].font = "Illustrative DCF (scenario tool, NOT a forecast or price target)", Font(name=AR, bold=True, size=14)
    ws["A2"] = "Yellow cells are assumptions to edit. Unlevered FCF = EBIT x (1 - tax) - net reinvestment (capex net of D&A, plus working capital)."
    ws["A2"].font = Font(name=AR, italic=True)

    def put(cell, val, font=F_TX, fmt=None, fill=None, note=None):
        c = ws[cell]
        c.value, c.font = val, font
        if fmt:
            c.number_format = fmt
        if fill:
            c.fill = fill
        if note:
            c.comment = Comment(note, "pipeline")

    hdr(ws, 3, ["Assumptions", "Value"])
    put("A4", "WACC"); put("B4", DCF["wacc"], F_IN, PCT, FILL_Y, "Illustrative assumption")
    put("A5", "Terminal growth"); put("B5", DCF["g"], F_IN, PCT, FILL_Y, "Illustrative assumption")
    put("A6", "Cash tax rate on EBIT"); put("B6", DCF["tax"], F_IN, PCT, FILL_Y, "Illustrative assumption")
    put("A7", "Base revenue: Q2 2026 annualized run-rate ($B)"); put("B7", f"=Model!B{M['total_rev']}", F_LK, NUM)
    put("A8", "Net debt ($B)"); put("B8", f"=Analysis!B{A['net_debt']}", F_LK, NUM)
    put("A9", "Shares outstanding (B)"); put("B9", f"=Inputs!B{R['shares']}", F_LK, "#,##0.000")
    put("A10", "Value of non-operating investments, e.g. Anthropic stake ($B)")
    put("B10", DCF["investments"], F_IN, NUM, FILL_Y, "Set to 0: operating DCF excludes investment stakes. Enter your own estimate.")
    hdr(ws, 12, ["Projection", "", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"])
    for i, col in enumerate("CDEFG"):
        ws[f"{col}12"].value = i + 1
        ws[f"{col}12"].number_format = "0"
    labels = {13: "Revenue growth", 14: "Revenue ($B)", 15: "EBIT margin", 16: "EBIT ($B)", 17: "NOPAT ($B)",
              18: "Net reinvestment (% of revenue)", 19: "Net reinvestment ($B)", 20: "Unlevered FCF ($B)",
              21: "Discount factor", 22: "PV of FCF ($B)"}
    for r, t in labels.items():
        put(f"A{r}", t)
    for i, col in enumerate("CDEFG"):
        prev = "$B$7" if i == 0 else f"{'CDEFG'[i-1]}14"
        put(f"{col}14", f"=Model!{col}{M['total_rev']}", F_LK, NUM)
        put(f"{col}13", f"={col}14/{prev}-1", F_LK, PCT)
        put(f"{col}15", f"=Model!{col}{M['total_margin']}", F_LK, PCT)
        put(f"{col}16", f"={col}14*{col}15", F_TX, NUM)
        put(f"{col}17", f"={col}16*(1-$B$6)", F_TX, NUM)
        put(f"{col}18", f"=Model!{col}{M['reinv_pct']}", F_LK, PCT)
        put(f"{col}19", f"={col}14*{col}18", F_TX, NUM)
        put(f"{col}20", f"={col}17-{col}19", F_TX, NUM)
        put(f"{col}21", f"=1/(1+$B$4)^{col}12", F_TX, "0.000")
        put(f"{col}22", f"={col}20*{col}21", F_TX, NUM)
    out = [(24, "Sum of PV of FCF ($B)", "=SUM(C22:G22)", NUM), (25, "Terminal value at Year 5 ($B)", "=G20*(1+B5)/(B4-B5)", NUM),
           (26, "PV of terminal value ($B)", "=B25*G21", NUM), (27, "Enterprise value ($B)", "=B24+B26", NUM),
           (28, "Less: net debt ($B)", "=-B8", NUM), (29, "Plus: non-operating investments ($B)", "=B10", NUM),
           (30, "Equity value ($B)", "=B27+B28+B29", NUM), (31, "Value per share ($)", "=B30/B9", EPS),
           (32, "Terminal value as % of EV", "=B26/B27", PCT)]
    for r, t, f, fmt in out:
        put(f"A{r}", t, F_B if r in (27, 30, 31) else F_TX)
        put(f"B{r}", f, F_B if r in (27, 30, 31) else F_TX, fmt)
    hdr(ws, 34, ["Value per share ($): WACC (rows) vs terminal growth (columns)", "", "", "", "", "", ""])
    for j, gv in enumerate([0.02, 0.025, 0.03, 0.035, 0.04]):
        put(f"{'CDEFG'[j]}35", gv, F_IN, PCT)
    put("A35", "WACC \\ g", F_B)
    for i, wv in enumerate([0.08, 0.085, 0.09, 0.095, 0.10]):
        r = 36 + i
        put(f"A{r}", wv, F_IN, PCT)
        for col in "CDEFG":
            put(f"{col}{r}", f"=(SUMPRODUCT($C$20:$G$20/(1+$A{r})^$C$12:$G$12)+$G$20*(1+{col}$35)/($A{r}-{col}$35)/(1+$A{r})^5-$B$8+$B$10)/$B$9", F_TX, EPS)
    ws.column_dimensions["A"].width = 58
    for col in "BCDEFG":
        ws.column_dimensions[col].width = 12
    ws.freeze_panes = "B4"


def build_dashboard(wb, R, A):
    """Dashboard sheet: headline metrics + native Excel charts. Everything links to Inputs/Analysis."""
    ws = wb.create_sheet("Dashboard")
    ws["A1"], ws["A1"].font = "Amazon (AMZN) - Dashboard", Font(name=AR, bold=True, size=14)
    ws["A2"] = "Every value links to Inputs / Analysis (green), so charts update when you edit Inputs. $ billions unless stated."
    ws["A2"].font = Font(name=AR, italic=True)
    fx_ref = f"Inputs!$B${R['fx_usd_inr']}"
    ws["A3"] = f"INR figures use the FX rate on Inputs (cell B{R['fx_usd_inr']}); edit that cell for a different rate."
    ws["A3"].font = Font(name=AR, italic=True, color="808080")
    CR = '"₹"#,##0.00,,," Cr"'   # $B input * fx(INR/USD) *1e9 /1e7 = crore; two ,,, trims 1e9->1e6->1e3->units... see fx() below

    def fx(usd_formula):
        # usd_formula is a $B value; 1 $B = fx * 100 crore INR
        return f"=({usd_formula})*{fx_ref}*100"

    def link(cell, formula, fmt):
        c = ws[cell]
        c.value, c.font, c.number_format = formula, F_LK, fmt

    hdr(ws, 4, ["Headline metrics", "Value", "Value (₹ Cr)"])
    kpis = [
        ("Q2 2026 net sales ($B)", f"=Inputs!D{R['rev']}", NUM),
        ("Net sales growth YoY (flattered by Prime Day timing)", f"=Analysis!D{A['rev_yoy']}", PCT),
        ("Q2 2026 operating income ($B)", f"=Inputs!D{R['oi']}", NUM),
        ("Operating margin", f"=Analysis!D{A['op_margin']}", PCT),
        ("AWS sales growth YoY", f"=Inputs!B{R['aws_yoy']}", PCT),
        ("AWS operating margin", f"=Analysis!D{A['aws_margin']}", PCT),
        ("AWS operating margin ex derivative gain (approx.)", f"=Analysis!D{A['aws_margin_adj']}", PCT),
        ("AWS backlog ($B)", f"=Inputs!B{R['aws_backlog']}", NUM),
        ("TTM operating cash flow ($B)", f"=Inputs!B{R['ocf']}", NUM),
        ("TTM net capex, implied ($B)", f"=Analysis!B{A['capex_net']}", NUM),
        ("TTM free cash flow ($B)", f"=Inputs!B{R['fcf']}", NUM),
        ("Net debt ($B, verify cash definition)", f"=Analysis!B{A['net_debt']}", NUM),
    ]
    for i, (label, f, fmt) in enumerate(kpis):
        ws.cell(row=5 + i, column=1, value=label).font = F_TX
        link(f"B{5 + i}", f, fmt)
        if fmt == NUM:
            link(f"C{5 + i}", fx(f.lstrip("=")), CR)

    def block(top, title, cols, rows, fmt):
        hdr(ws, top, [title, *cols])
        for i, (label, formulas) in enumerate(rows, 1):
            ws.cell(row=top + i, column=1, value=label).font = F_TX
            for j, f in enumerate(formulas):
                link(f"{'BCD'[j]}{top + i}", f, fmt)
        return top, len(rows), len(cols)

    def chart(spec, title, anchor, colors, axis_fmt, label_fmt):
        top, nrows, ncols = spec
        ch = BarChart()
        ch.type, ch.grouping, ch.title = "col", "clustered", title
        ch.add_data(Reference(ws, min_col=2, max_col=1 + ncols, min_row=top, max_row=top + nrows), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=top + 1, max_row=top + nrows))
        for ser, col in zip(ch.series, colors):
            ser.graphicalProperties.solidFill = col
            ser.invertIfNegative = False
        ch.x_axis.delete = ch.y_axis.delete = False
        ch.y_axis.numFmt = axis_fmt
        ch.dataLabels = DataLabelList()
        ch.dataLabels.showVal = True
        for a in ("showLegendKey", "showCatName", "showSerName", "showPercent"):
            setattr(ch.dataLabels, a, False)
        ch.dataLabels.numFmt = label_fmt
        ch.legend.position = "b"
        ch.width, ch.height = 15, 7.5
        ws.add_chart(ch, anchor)

    q3 = lambda key: [f"=Analysis!{c}{A[key]}" for c in "BCD"]
    m1 = block(19, "Margins by quarter", ["Consolidated", "AWS"],
               [(QCOLS[i], [f"=Analysis!{'BCD'[i]}{A['op_margin']}", f"=Analysis!{'BCD'[i]}{A['aws_margin']}"]) for i in range(3)], PCT)
    m2 = block(25, "TTM cash engine ($B)", ["Operating cash flow", "Net capex", "Free cash flow"],
               [("TTM to Q2 2025", [f"=Inputs!B{R['ocf_prior']}", f"=Analysis!B{A['capex_prior']}", f"=Inputs!B{R['fcf_prior']}"]),
                ("TTM to Q2 2026", [f"=Inputs!B{R['ocf']}", f"=Analysis!B{A['capex_net']}", f"=Inputs!B{R['fcf']}"])], NUM)
    m3 = block(30, "Segments, Q2 2026 ($B)", ["Sales", "Operating income"],
               [("North America", [f"=Inputs!D{R['na_rev']}", f"=Inputs!D{R['na_oi']}"]),
                ("International", [f"=Inputs!D{R['intl_rev']}", f"=Inputs!D{R['intl_oi']}"]),
                ("AWS", [f"=Inputs!D{R['aws_rev']}", f"=Inputs!D{R['aws_oi']}"])], NUM)
    m4 = block(36, "AWS share of company", ["Share of net sales", "Share of operating income"],
               [(QCOLS[i], [f"=Analysis!{'BCD'[i]}{A['aws_rev_mix']}", f"=Analysis!{'BCD'[i]}{A['aws_oi_mix']}"]) for i in range(3)], PCT)

    ORANGE, BLUE, GREEN, RED = "E08A00", "2F6FB5", "1A7F4B", "C0392B"
    chart(m1, "Operating margin: company vs AWS", "F3", [BLUE, ORANGE], "0%", "0.0%")
    chart(m2, "TTM cash engine vs capex ($B)", "F19", [BLUE, ORANGE, RED], "#,##0", "#,##0.0")
    chart(m3, "Segments, Q2 2026: sales vs operating income ($B)", "P3", [BLUE, GREEN], "#,##0", "#,##0.0")
    chart(m4, "AWS mix shift: share of sales vs operating income", "P19", [BLUE, ORANGE], "0%", "0.0%")
    ws.column_dimensions["A"].width = 52
    for col in "BCD":
        ws.column_dimensions[col].width = 18


def export_excel(path):
    wb = Workbook()
    R = build_inputs(wb)
    A = build_analysis(wb, R)
    M = build_model(wb, R, A)
    build_dcf(wb, R, A, M)
    build_dashboard(wb, R, A)
    wb.move_sheet("Dashboard", offset=-4)
    wb.active = 0
    wb.save(path)
    return R, A


# ---------------------------------------------------------------- 4b. EXPORT: DASHBOARD
def bar_svg(items, w=340, h=200, fmt="{:.1f}"):
    vals = [v for _, v, _ in items]
    vmax, vmin = max(0, max(vals)), min(0, min(vals))
    top, bot = 26, h - 34
    y = lambda v: top + (vmax - v) / (vmax - vmin) * (bot - top)
    slot = (w - 20) / len(items)
    bw = slot * 0.6
    out = [f'<svg viewBox="0 0 {w} {h}" role="img" style="width:100%;height:auto">',
           f'<line x1="10" x2="{w-10}" y1="{y(0):.1f}" y2="{y(0):.1f}" stroke="var(--line)"/>']
    for i, (lab, v, cls) in enumerate(items):
        x = 10 + i * slot + (slot - bw) / 2
        y0, y1 = sorted([y(0), y(v)])
        ty = y1 + 12 if v < 0 else y0 - 5
        out.append(f'<rect x="{x:.1f}" y="{y0:.1f}" width="{bw:.1f}" height="{max(y1-y0,1):.1f}" rx="2" class="{cls}"/>')
        out.append(f'<text x="{x+bw/2:.1f}" y="{ty:.1f}" text-anchor="middle" font-size="10" fill="var(--fg)">{fmt.format(v)}</text>')
        out.append(f'<text x="{x+bw/2:.1f}" y="{h-14}" text-anchor="middle" font-size="9" fill="var(--mut)">{lab}</text>')
    return "".join(out) + "</svg>"


PAGE = """<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover"><title>AMZN Financial Dashboard</title>
<style>
:root{--bg:#f6f6f3;--card:#fff;--fg:#1b1b1b;--mut:#666;--line:#e2e2dc;--acc:#e08a00;--pos:#1a7f4b;--neg:#c0392b;--blue:#2f6fb5;
box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--bg:#121212;--card:#1c1c1c;--fg:#ececec;--mut:#9a9a9a;--line:#333;--acc:#ffb020;--pos:#4cc38a;--neg:#ff7b6b;--blue:#6aa7ea}}
:root[data-theme="dark"]{--bg:#121212;--card:#1c1c1c;--fg:#ececec;--mut:#9a9a9a;--line:#333;--acc:#ffb020;--pos:#4cc38a;--neg:#ff7b6b;--blue:#6aa7ea}
html{scroll-padding-top:env(safe-area-inset-top,0px)}
body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.5 -apple-system,"Segoe UI",Roboto,Arial,sans-serif}
main{max-width:980px;margin:0 auto;padding:20px 16px 40px}
h1{font-size:22px;margin:0}h2{font-size:15px;margin:0 0 8px}.sub{color:var(--mut);font-size:13px;margin:4px 0 16px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin-bottom:14px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:12px 14px}
.k{color:var(--mut);font-size:12px}.v{font-size:22px;font-weight:650}.d{font-size:12px;color:var(--mut)}
.two{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:10px;margin-bottom:14px}
.b1{fill:var(--acc)}.b2{fill:var(--blue)}.bn{fill:var(--neg)}.bp{fill:var(--pos)}
.tw{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:13px}th,td{text-align:right;padding:6px 8px;border-bottom:1px solid var(--line)}
th:first-child,td:first-child{text-align:left}th{color:var(--mut);font-weight:600}
.note{font-size:12px;color:var(--mut)}.warn{border-left:3px solid var(--acc)}
</style></head><body><main>
<h1>Amazon (AMZN) financial dashboard</h1>
<div class="sub">As of __ASOF__. US$ billions. Source: Amazon Q2 2026 release and earnings call; per-figure sources are on the workbook's Inputs sheet.</div>
<div class="grid">
<div class="card"><div class="k">Q2 net sales</div><div class="v">$__REV__B</div><div class="d">+__REVYOY__ YoY</div></div>
<div class="card"><div class="k">Q2 operating income</div><div class="v">$__OI__B</div><div class="d">__OPM__ margin, +__OIYOY__ YoY</div></div>
<div class="card"><div class="k">AWS growth</div><div class="v">__AWSYOY__</div><div class="d">__AWSMG__ margin (~__AWSMGADJ__ ex derivative gain), $__BACKLOG__B backlog</div></div>
<div class="card"><div class="k">TTM operating cash flow</div><div class="v">$__OCF__B</div><div class="d">+__OCFYOY__ YoY</div></div>
<div class="card"><div class="k">TTM net capex (implied)</div><div class="v">$__CAPEX__B</div><div class="d">__CAPEXPCT__ of sales</div></div>
<div class="card"><div class="k">TTM free cash flow</div><div class="v" style="color:var(--neg)">-$__FCFABS__B</div><div class="d">was +$__FCFP__B a year ago</div></div>
</div>
<div class="two">
<div class="card"><h2>AWS operating margin</h2>__CH1__</div>
<div class="card"><h2>TTM cash engine vs. capex ($B)</h2>__CH2__</div>
</div>
<div class="card tw" style="margin-bottom:14px"><h2>Segments, Q2 2026</h2><table>
<tr><th>Segment</th><th>Sales</th><th>YoY</th><th>Op. income</th><th>Margin</th></tr>__ROWS__</table>
<div class="note" style="margin-top:6px">Margins computed from rounded figures; may differ ~0.1 pt from company-cited values.</div></div>
<div class="two">
<div class="card warn"><h2>Earnings quality</h2><div class="note" style="font-size:13px">Net income of $__NI__B includes $__NONOP__B of pre-tax non-operating income, mainly Anthropic-related marks. Operating income includes ~$__ONEOFF__B of one-offs; ex those, margin is __NORMM__. Use operating income, not net income, as the run-rate. Q2 YoY growth is also flattered by Prime Day moving into June (it fell in Q3 last year).</div></div>
<div class="card"><h2>Outlook</h2><div class="note" style="font-size:13px">Q3 guide: sales $197-202B (midpoint implies __Q3QOQ__ vs Q2 because of Prime Day timing); operating income $22.5-26.5B, __Q3MG__ margin at midpoint. 2026 capex guided to about $__GUIDE__B (__STEP__ above the TTM level).</div></div>
</div>
<p class="note">Not investment advice. Cash and debt come from a secondary summary of the 8-K and should be verified against the 10-Q. Q2 2025 AWS sales are derived from the reported growth rate.</p>
</main></body></html>"""


def export_dashboard(path, m):
    q = {k: v[1] for k, v in QUARTERLY.items()}
    s = {k: v[1] for k, v in SCALARS.items()}
    p = lambda x, d=1: f"{x*100:.{d}f}%"
    ch1 = bar_svg([(c, v, "b1") for c, v in zip(QCOLS, m["aws_margin"])], fmt="{:.1%}")
    ch2 = bar_svg([("OCF '25", s["ocf_prior"], "b2"), ("Capex '25", m["capex_net_prior"], "b1"), ("FCF '25", s["fcf_prior"], "bp"),
                   ("OCF '26", s["ocf"], "b2"), ("Capex '26", m["capex_net"], "b1"), ("FCF '26", s["fcf"], "bn")])
    seg = [("North America", q["na_rev"][2], s["na_yoy"], q["na_oi"][2], m["na_margin"]),
           ("International", q["intl_rev"][2], s["intl_yoy"], q["intl_oi"][2], m["intl_margin"]),
           ("AWS", q["aws_rev"][2], s["aws_yoy"], q["aws_oi"][2], m["aws_margin"][2])]
    rows = "".join(f"<tr><td>{n}</td><td>${a:.1f}B</td><td>+{p(y,0 if n!='AWS' else 1)}</td><td>${o:.1f}B</td><td>{p(mg)}</td></tr>" for n, a, y, o, mg in seg)
    rep = {"ASOF": AS_OF, "REV": f"{q['rev'][2]:.1f}", "REVYOY": p(m["rev_yoy"], 0), "OI": f"{q['oi'][2]:.1f}", "OPM": p(m["op_margin"][2]),
           "OIYOY": p(m["oi_yoy"], 0), "AWSYOY": p(s["aws_yoy"]), "AWSMG": p(m["aws_margin"][2]), "AWSMGADJ": p(m["aws_margin_adj"], 0), "BACKLOG": f"{s['aws_backlog']:.0f}",
           "OCF": f"{s['ocf']:.1f}", "OCFYOY": p(m["ocf_yoy"], 0), "CAPEX": f"{m['capex_net']:.1f}", "CAPEXPCT": p(m["capex_pct_rev"], 0),
           "FCFABS": f"{abs(s['fcf']):.1f}", "FCFP": f"{s['fcf_prior']:.1f}", "CH1": ch1, "CH2": ch2, "ROWS": rows,
           "NI": f"{q['ni'][2]:.1f}", "NONOP": f"{s['nonop_q2']:.1f}", "ONEOFF": f"{s['oneoff_q2']:.1f}", "NORMM": p(m["norm_margin"]),
           "Q3QOQ": p(m["q3_vs_q2"]), "Q3MG": p(m["q3_margin_mid"]), "GUIDE": f"{s['capex_guide']:.0f}", "STEP": p(m["guide_stepup"], 0)}
    html = PAGE
    for k, v in rep.items():
        html = html.replace(f"__{k}__", v)
    Path(path).write_text(html, encoding="utf-8")


# ---------------------------------------------------------------- 5. RUN
if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    validate()
    m = transform()
    R, A = export_excel(OUT / "AMZN_financial_model.xlsx")
    export_dashboard(OUT / "AMZN_dashboard.html", m)
    (OUT / "amzn_metrics.json").write_text(json.dumps(m, indent=2))
    print("validation passed; outputs written to", OUT)
    for k in ("ttm_rev", "ttm_oi", "ttm_ni", "ttm_margin", "capex_net", "capex_pct_rev", "net_debt", "guide_stepup", "q3_margin_mid"):
        print(f"{k:14s} {m[k]:.4f}")
    d = m["dcf"]
    print(f"DCF EV {d['ev']:.1f}  equity {d['equity']:.1f}  per share {d['per_share']:.2f}  TV share {d['tv_share']:.2%}")

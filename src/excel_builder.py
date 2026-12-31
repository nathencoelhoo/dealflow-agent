"""
excel_builder.py — institutional-grade DCF workbook with LIVE Excel formulas.

Tabs
----
1. DCF_Model             : inputs -> WACC (CAPM) -> UFCF build -> discount factors -> PVs -> TV (Gordon & Exit)
                           -> EV -> equity -> price, plus NPV()/IRR() cross-checks.
2. Sensitivity_Analysis  : three 5x5 grids (price & EV vs WACC x g; price vs WACC x exit multiple),
                           every cell a self-contained formula.

Colour code (Wall Street convention)
------------------------------------
    Blue  #0000FF : hard-coded inputs
    Black #000000 : formulas referencing the same sheet
    Green #008000 : formulas that link to another sheet

No computed value is ever written from Python; the workbook recalculates when inputs change.
Run `python src/excel_builder.py` for the AAPL demo (+ automatic parity check vs the Python engine).
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Optional

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

try:
    from .schemas import Assumptions, Financials, HistoricalPeriod
    from .valuation_engine import run_dcf
except ImportError:  # executed as a script: python src/excel_builder.py
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    from src.schemas import Assumptions, Financials, HistoricalPeriod
    from src.valuation_engine import run_dcf

# ── Style constants ────────────────────────────────────────────────────────
BLUE, BLACK, GREEN, WHITE = "0000FF", "000000", "008000", "FFFFFF"
NAVY, LIGHT, KEYFILL, GREY = "1F3864", "D9E1F2", "FFF2CC", "595959"
FONT = "Arial"

FMT_USD = '$#,##0_);($#,##0);"-"_)'
FMT_NUM = '#,##0_);(#,##0);"-"_)'
FMT_PCT = '0.0%_);(0.0%);"-"_)'
FMT_PCT2 = '0.00%_);(0.00%);"-"_)'
FMT_MULT = '0.0"x"_)'
FMT_FACTOR = '0.0000_)'
FMT_PRICE = '$#,##0.00_);($#,##0.00);"-"_)'
FMT_INT = '0'

THIN = Side(style="thin", color="000000")
HAIR = Side(style="hair", color="808080")
MEDIUM = Side(style="medium", color="000000")


def put(ws, ref: str, value, fmt: Optional[str] = None, *, kind: str = "calc", bold: bool = False,
        italic: bool = False, size: int = 10, align: Optional[str] = None, fill: Optional[str] = None,
        comment: Optional[str] = None, top: bool = False, bottom: bool = False, box: bool = False):
    """
    Write one cell with the correct colour code.
      kind='label' -> black text | 'input' -> blue hard-code | 'calc' -> black, or green if the
      formula references another sheet ('!' present).
    """
    c = ws[ref]
    c.value = value
    if kind == "input":
        color = BLUE
    elif kind == "calc":
        color = GREEN if isinstance(value, str) and value.startswith("=") and "!" in value else BLACK
    else:
        color = BLACK
    c.font = Font(name=FONT, size=size, bold=bold, italic=italic, color=color)
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center")
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if comment:
        cm = Comment(comment, "DealFlow-Agent")
        cm.width, cm.height = 320, 110
        c.comment = cm
    if box:
        c.border = Border(top=MEDIUM, bottom=MEDIUM, left=MEDIUM, right=MEDIUM)
    elif top or bottom:
        c.border = Border(top=THIN if top else None, bottom=THIN if bottom else None)
    return c


def band(ws, row: int, text: str, last_col: int) -> None:
    """Dark-navy section header spanning A..last_col."""
    for ci in range(1, last_col + 1):
        cell = ws.cell(row=row, column=ci)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name=FONT, size=10, bold=True, color=WHITE)
    ws.cell(row=row, column=1).value = text


def L(ci: int) -> str:
    return get_column_letter(ci)


class DCFWorkbookBuilder:
    """Builds the two-tab model. Row numbers are tracked in `self.R` / `self.S` for downstream use."""

    def __init__(self, fin: Financials, a: Assumptions):
        self.fin, self.a = fin, a
        self.n = a.projection_years
        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = "DCF_Model"
        self.ss = self.wb.create_sheet("Sensitivity_Analysis")
        self.R: dict[str, int] = {}   # DCF_Model row map
        self.S: dict[str, int] = {}   # Sensitivity_Analysis row map
        self.first = L(3)             # first projection column (C)
        self.last = L(2 + self.n)     # last projection column
        self.lastci = 2 + self.n

    # ------------------------------------------------------------------ DCF
    def _scalar(self, key: str, label: str, value, fmt: str, kind: str, *, comment: str = "",
                bold: bool = False, note: str = "", key_fill: bool = False) -> None:
        r = self.r
        self.R[key] = r
        put(self.ws, f"A{r}", label, kind="label", bold=bold)
        put(self.ws, f"B{r}", value, fmt, kind=kind, bold=bold, comment=comment or None,
            fill=KEYFILL if key_fill else None, top=bold, bottom=bold)
        if note:
            put(self.ws, f"C{r}", note, kind="label", italic=True, size=9)
        self.r += 1

    def _build_dcf(self) -> None:
        ws, f, a, R = self.ws, self.fin, self.a, self.R
        n, first, last = self.n, self.first, self.last
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = 90
        ws.column_dimensions["A"].width = 46
        for ci in range(2, self.lastci + 1):
            ws.column_dimensions[L(ci)].width = 15

        put(ws, "A1", f"{f.company_name} ({f.ticker}) — Discounted Cash Flow Analysis", kind="label", bold=True, size=14)
        put(ws, "A2", f"({f.currency} in millions, except per-share data)  |  Base year FY{f.base_fiscal_year}A"
                      + (f"  |  FYE {f.fiscal_year_end}" if f.fiscal_year_end else ""),
            kind="label", italic=True, size=9)
        put(ws, "A3", "Colour code:", kind="label", bold=True, size=9)
        put(ws, "B3", "Input", kind="input", size=9, align="center")
        put(ws, "C3", "Formula", kind="calc", size=9, align="center")
        put(ws, "D3", "Sheet link", kind="calc", size=9, align="center")
        ws["D3"].font = Font(name=FONT, size=9, color=GREEN)

        # ── 1. Market data
        self.r = 5
        band(ws, 5, "1. MARKET DATA & CAPITAL STRUCTURE", self.lastci)
        self.r = 6
        src = f.data_source or "User supplied"
        self._scalar("price", "Current share price ($)", f.share_price, FMT_PRICE, "input",
                     comment=f"Source: {src}. Snapshot value; refresh before use.")
        self._scalar("shares", "Diluted shares outstanding (mm)", f.diluted_shares, FMT_NUM + "", "input",
                     comment=f"Source: {src}.")
        self._scalar("mcap", "Market capitalisation", f"=B{R['price']}*B{R['shares']}", FMT_USD, "calc")
        self._scalar("debt", "Total debt", f.total_debt, FMT_NUM, "input", comment=f"Source: {src}.")
        self._scalar("cash", "Cash & marketable securities", f.cash_and_equivalents, FMT_NUM, "input",
                     comment=f"Source: {src}.")
        self._scalar("mi", "Minority interest", f.minority_interest, FMT_NUM, "input")
        self._scalar("netdebt", "Net debt & other claims", f"=B{R['debt']}-B{R['cash']}+B{R['mi']}", FMT_NUM, "calc")
        self._scalar("curev", "Current enterprise value", f"=B{R['mcap']}+B{R['netdebt']}", FMT_USD, "calc", bold=True)

        # ── 2. WACC
        self.r += 1
        band(ws, self.r, "2. WACC — CAPITAL ASSET PRICING MODEL", self.lastci)
        self.r += 1
        self._scalar("rf", "Risk-free rate", a.risk_free_rate, FMT_PCT2, "input",
                     comment="Analyst assumption (e.g. 10-yr US Treasury yield).")
        self._scalar("erp", "Equity risk premium", a.equity_risk_premium, FMT_PCT2, "input",
                     comment="Analyst assumption (e.g. Damodaran implied ERP).")
        self._scalar("beta", "Levered beta", a.beta, "0.00_)", "input", comment="Analyst assumption (regression / peer-derived).")
        self._scalar("ke", "Cost of equity  [Rf + β × ERP]", f"=B{R['rf']}+B{R['beta']}*B{R['erp']}", FMT_PCT2, "calc")
        self._scalar("kd", "Pre-tax cost of debt", a.pre_tax_cost_of_debt, FMT_PCT2, "input")
        self._scalar("tax", "Tax rate (NOPAT & debt shield)", a.tax_rate, FMT_PCT, "input",
                     comment="Normalised cash tax rate assumption.")
        self._scalar("kd_at", "After-tax cost of debt", f"=B{R['kd']}*(1-B{R['tax']})", FMT_PCT2, "calc")
        if a.target_debt_weight is None:
            self._scalar("wd", "Debt / total capitalisation (market)", f"=B{R['debt']}/(B{R['debt']}+B{R['mcap']})",
                         FMT_PCT2, "calc")
        else:
            self._scalar("wd", "Debt / total capitalisation (target)", a.target_debt_weight, FMT_PCT2, "input")
        self._scalar("we", "Equity / total capitalisation", f"=1-B{R['wd']}", FMT_PCT2, "calc")
        self._scalar("wacc", "WACC", f"=B{R['we']}*B{R['ke']}+B{R['wd']}*B{R['kd_at']}", FMT_PCT2, "calc",
                     bold=True, key_fill=True)

        # ── 3. Terminal assumptions
        self.r += 1
        band(ws, self.r, "3. TERMINAL VALUE ASSUMPTIONS", self.lastci)
        self.r += 1
        self._scalar("g", "Terminal (perpetuity) growth rate", a.terminal_growth_rate, FMT_PCT2, "input", key_fill=True)
        self._scalar("mult", "Exit EV / EBITDA multiple", a.exit_ev_ebitda_multiple, FMT_MULT, "input", key_fill=True)

        # ── 4. UFCF build
        self.r += 1
        band(ws, self.r, "4. UNLEVERED FREE CASH FLOW BUILD & DISCOUNTING", self.lastci)
        start = self.r + 1
        keys = ["hdr", "period", "rev", "growth", "ebitda", "margin", "da", "da_pct", "ebit", "ebit_m",
                "taxes", "nopat", "da_add", "capex", "capex_pct", "nwc", "nwc_pct", "ufcf", "df", "pv"]
        for i, k in enumerate(keys):
            R[k] = start + i
        self.r = start + len(keys)

        proj = [L(3 + i) for i in range(n)]
        # headers
        put(ws, f"A{R['hdr']}", "Fiscal year", kind="label", bold=True, bottom=True)
        put(ws, f"B{R['hdr']}", f"FY{f.base_fiscal_year}A", kind="label", bold=True, align="right", bottom=True)
        for i, c in enumerate(proj):
            put(ws, f"{c}{R['hdr']}", f"FY{f.base_fiscal_year + i + 1}E", kind="label", bold=True, align="right", bottom=True)

        labels = {
            "period": ("Period (t)", False), "rev": ("Revenue", True), "growth": ("   % growth", False),
            "ebitda": ("EBITDA", True), "margin": ("   % margin", False), "da": ("Less: Depreciation & amortization", False),
            "da_pct": ("   % of revenue", False), "ebit": ("EBIT", True), "ebit_m": ("   % margin", False),
            "taxes": ("Less: Taxes on EBIT", False), "nopat": ("NOPAT", True), "da_add": ("Plus: Depreciation & amortization", False),
            "capex": ("Less: Capital expenditures", False), "capex_pct": ("   % of revenue", False),
            "nwc": ("Less: Increase in net working capital", False), "nwc_pct": ("   % of incremental revenue", False),
            "ufcf": ("Unlevered free cash flow (UFCF)", True), "df": ("Discount factor  [1 / (1+WACC)^t]", False),
            "pv": ("Present value of UFCF", True),
        }
        for k, (txt, b) in labels.items():
            put(ws, f"A{R[k]}", txt, kind="label", bold=b, italic=txt.startswith("   "))

        # base year column B
        put(ws, f"B{R['period']}", 0, FMT_INT, kind="input")
        put(ws, f"B{R['rev']}", f.base_revenue, FMT_USD, kind="input", bold=True,
            comment=f"Source: {src} (FY{f.base_fiscal_year}).")
        put(ws, f"B{R['ebitda']}", f.base_ebitda, FMT_NUM, kind="input", bold=True,
            comment="EBITDA = operating income + D&A (as reported).")
        put(ws, f"B{R['margin']}", f"=B{R['ebitda']}/B{R['rev']}", FMT_PCT, kind="calc", italic=True)
        put(ws, f"B{R['da']}", -f.base_da, FMT_NUM, kind="input", comment=f"Source: {src}.")
        put(ws, f"B{R['da_pct']}", f"=-B{R['da']}/B{R['rev']}", FMT_PCT, kind="calc", italic=True)
        put(ws, f"B{R['ebit']}", f"=SUM(B{R['ebitda']},B{R['da']})", FMT_NUM, kind="calc", bold=True, top=True)
        put(ws, f"B{R['ebit_m']}", f"=B{R['ebit']}/B{R['rev']}", FMT_PCT, kind="calc", italic=True)

        nwc_note = ("Positive % = cash investment in NWC; negative % = growth releases cash "
                    "(negative-working-capital business).")
        for i, c in enumerate(proj):
            p = L(2 + i)  # previous column
            put(ws, f"{c}{R['period']}", f"={p}{R['period']}+1", FMT_INT, kind="calc")
            put(ws, f"{c}{R['growth']}", a.revenue_growth[i], FMT_PCT, kind="input", italic=True)
            put(ws, f"{c}{R['rev']}", f"={p}{R['rev']}*(1+{c}{R['growth']})", FMT_USD, kind="calc", bold=True)
            put(ws, f"{c}{R['margin']}", a.ebitda_margin[i], FMT_PCT, kind="input", italic=True)
            put(ws, f"{c}{R['ebitda']}", f"={c}{R['rev']}*{c}{R['margin']}", FMT_NUM, kind="calc", bold=True)
            put(ws, f"{c}{R['da_pct']}", a.da_pct_revenue[i], FMT_PCT, kind="input", italic=True)
            put(ws, f"{c}{R['da']}", f"=-{c}{R['rev']}*{c}{R['da_pct']}", FMT_NUM, kind="calc")
            put(ws, f"{c}{R['ebit']}", f"=SUM({c}{R['ebitda']},{c}{R['da']})", FMT_NUM, kind="calc", bold=True, top=True)
            put(ws, f"{c}{R['ebit_m']}", f"={c}{R['ebit']}/{c}{R['rev']}", FMT_PCT, kind="calc", italic=True)
            put(ws, f"{c}{R['taxes']}", f"=-{c}{R['ebit']}*$B${R['tax']}", FMT_NUM, kind="calc")
            put(ws, f"{c}{R['nopat']}", f"=SUM({c}{R['ebit']},{c}{R['taxes']})", FMT_NUM, kind="calc", bold=True, top=True)
            put(ws, f"{c}{R['da_add']}", f"=-{c}{R['da']}", FMT_NUM, kind="calc")
            put(ws, f"{c}{R['capex_pct']}", a.capex_pct_revenue[i], FMT_PCT, kind="input", italic=True)
            put(ws, f"{c}{R['capex']}", f"=-{c}{R['rev']}*{c}{R['capex_pct']}", FMT_NUM, kind="calc")
            put(ws, f"{c}{R['nwc_pct']}", a.nwc_pct_incremental_revenue[i], FMT_PCT, kind="input", italic=True,
                comment=nwc_note if i == 0 else None)
            put(ws, f"{c}{R['nwc']}", f"=-({c}{R['rev']}-{p}{R['rev']})*{c}{R['nwc_pct']}", FMT_NUM, kind="calc")
            put(ws, f"{c}{R['ufcf']}", f"=SUM({c}{R['nopat']},{c}{R['da_add']},{c}{R['capex']},{c}{R['nwc']})",
                FMT_USD, kind="calc", bold=True, top=True, fill=LIGHT)
            put(ws, f"{c}{R['df']}", f"=1/(1+$B${R['wacc']})^{c}{R['period']}", FMT_FACTOR, kind="calc")
            put(ws, f"{c}{R['pv']}", f"={c}{R['ufcf']}*{c}{R['df']}", FMT_USD, kind="calc", bold=True)
        ws[f"A{R['ufcf']}"].fill = PatternFill("solid", fgColor=LIGHT)
        ws[f"B{R['ufcf']}"].fill = PatternFill("solid", fgColor=LIGHT)

        # ── 5. Terminal value & valuation
        self.r += 0
        band(ws, self.r, "5. TERMINAL VALUE & IMPLIED VALUATION", self.lastci)
        start = self.r + 1
        keys = ["tv_hdr", "tv_ufcf", "tv_ebitda", "tv_param", "tv", "tv_df", "tv_pv", "sum_pv", "ev", "v_debt",
                "v_cash", "v_mi", "equity", "v_shares", "px", "px_cur", "prem", "tv_pct", "impl_mult", "impl_g"]
        for i, k in enumerate(keys):
            R[k] = start + i
        self.r = start + len(keys)

        put(ws, f"A{R['tv_hdr']}", "Terminal value method", kind="label", bold=True, bottom=True)
        put(ws, f"B{R['tv_hdr']}", "Gordon Growth", kind="label", bold=True, align="right", bottom=True)
        put(ws, f"C{R['tv_hdr']}", "Exit Multiple", kind="label", bold=True, align="right", bottom=True)
        lab5 = {
            "tv_ufcf": "Terminal-year UFCF", "tv_ebitda": "Terminal-year EBITDA",
            "tv_param": "Terminal growth rate  |  Exit EV/EBITDA multiple", "tv": "Terminal value (undiscounted)",
            "tv_df": "Discount factor (terminal year)", "tv_pv": "PV of terminal value",
            "sum_pv": "Sum of PV of UFCF", "ev": "Implied enterprise value", "v_debt": "Less: Total debt",
            "v_cash": "Plus: Cash & marketable securities", "v_mi": "Less: Minority interest",
            "equity": "Implied equity value", "v_shares": "Diluted shares outstanding (mm)",
            "px": "Implied share price ($)", "px_cur": "Current share price ($)",
            "prem": "Premium / (discount) to current", "tv_pct": "PV of terminal value as % of EV",
            "impl_mult": "Implied terminal EV / EBITDA", "impl_g": "Implied perpetuity growth rate",
        }
        bold5 = {"ev", "equity", "px"}
        for k, txt in lab5.items():
            put(ws, f"A{R[k]}", txt, kind="label", bold=k in bold5)

        g_, m_, w_ = f"$B${R['g']}", f"$B${R['mult']}", f"$B${R['wacc']}"
        put(ws, f"B{R['tv_ufcf']}", f"={last}{R['ufcf']}", FMT_NUM)
        put(ws, f"C{R['tv_ebitda']}", f"={last}{R['ebitda']}", FMT_NUM)
        put(ws, f"B{R['tv_param']}", f"={g_}", FMT_PCT2)
        put(ws, f"C{R['tv_param']}", f"={m_}", FMT_MULT)
        put(ws, f"B{R['tv']}",
            f"=IF({w_}>B{R['tv_param']},B{R['tv_ufcf']}*(1+B{R['tv_param']})/({w_}-B{R['tv_param']}),NA())", FMT_NUM)
        put(ws, f"C{R['tv']}", f"=C{R['tv_ebitda']}*C{R['tv_param']}", FMT_NUM)
        for c in ("B", "C"):
            put(ws, f"{c}{R['tv_df']}", f"={last}{R['df']}", FMT_FACTOR)
            put(ws, f"{c}{R['tv_pv']}", f"={c}{R['tv']}*{c}{R['tv_df']}", FMT_NUM)
            put(ws, f"{c}{R['sum_pv']}", f"=SUM({first}{R['pv']}:{last}{R['pv']})", FMT_NUM)
            put(ws, f"{c}{R['ev']}", f"={c}{R['tv_pv']}+{c}{R['sum_pv']}", FMT_USD, bold=True, top=True)
            put(ws, f"{c}{R['v_debt']}", f"=-$B${R['debt']}", FMT_NUM)
            put(ws, f"{c}{R['v_cash']}", f"=$B${R['cash']}", FMT_NUM)
            put(ws, f"{c}{R['v_mi']}", f"=-$B${R['mi']}", FMT_NUM)
            put(ws, f"{c}{R['equity']}", f"=SUM({c}{R['ev']}:{c}{R['v_mi']})", FMT_USD, bold=True, top=True)
            put(ws, f"{c}{R['v_shares']}", f"=$B${R['shares']}", FMT_NUM)
            put(ws, f"{c}{R['px']}", f"={c}{R['equity']}/{c}{R['v_shares']}", FMT_PRICE, bold=True,
                fill=KEYFILL, box=True)
            put(ws, f"{c}{R['px_cur']}", f"=$B${R['price']}", FMT_PRICE)
            put(ws, f"{c}{R['prem']}", f"={c}{R['px']}/{c}{R['px_cur']}-1", FMT_PCT)
            put(ws, f"{c}{R['tv_pct']}", f"={c}{R['tv_pv']}/{c}{R['ev']}", FMT_PCT)
        put(ws, f"B{R['impl_mult']}", f"=B{R['tv']}/{last}{R['ebitda']}", FMT_MULT)
        put(ws, f"C{R['impl_mult']}", f"=C{R['tv_param']}", FMT_MULT)
        put(ws, f"B{R['impl_g']}", f"=B{R['tv_param']}", FMT_PCT2)
        put(ws, f"C{R['impl_g']}",
            f"=(C{R['tv']}*{w_}-{last}{R['ufcf']})/(C{R['tv']}+{last}{R['ufcf']})", FMT_PCT2)

        # ── 6. Cross-checks
        band(ws, self.r, "6. INTEGRITY CROSS-CHECKS (NPV / IRR)", self.lastci)
        start = self.r + 1
        keys = ["cf", "irr", "irr_d", "npv", "npv_d"]
        for i, k in enumerate(keys):
            R[k] = start + i
        self.r = start + len(keys)
        put(ws, f"A{R['cf']}", "Gordon cash flows: t0 = –EV; t1..tN = UFCF (+TV in year N)", kind="label")
        put(ws, f"B{R['cf']}", f"=-B{R['ev']}", FMT_NUM)
        for i, c in enumerate(proj):
            put(ws, f"{c}{R['cf']}",
                f"={c}{R['ufcf']}+B{R['tv']}" if i == n - 1 else f"={c}{R['ufcf']}", FMT_NUM)
        put(ws, f"A{R['irr']}", "IRR of cash flows  [=IRR(); must equal WACC]", kind="label")
        put(ws, f"B{R['irr']}", f"=IRR(B{R['cf']}:{last}{R['cf']})", FMT_PCT2)
        put(ws, f"A{R['irr_d']}", "IRR – WACC  (rounded to 6 d.p.)", kind="label")
        put(ws, f"B{R['irr_d']}", f"=ROUND(B{R['irr']}-$B${R['wacc']},6)", FMT_PCT2)
        put(ws, f"C{R['irr_d']}", f'=IF(B{R["irr_d"]}=0,"OK","CHECK")', kind="calc", bold=True, align="center")
        put(ws, f"A{R['npv']}", "NPV of UFCF at WACC  [=NPV()]", kind="label")
        put(ws, f"B{R['npv']}", f"=NPV($B${R['wacc']},{first}{R['ufcf']}:{last}{R['ufcf']})", FMT_NUM)
        put(ws, f"A{R['npv_d']}", "NPV() – sum of discounted UFCF  (rounded)", kind="label")
        put(ws, f"B{R['npv_d']}", f"=ROUND(B{R['npv']}-B{R['sum_pv']},4)", FMT_NUM)
        put(ws, f"C{R['npv_d']}", f'=IF(B{R["npv_d"]}=0,"OK","CHECK")', kind="calc", bold=True, align="center")

        # ── Notes
        self.r += 1
        band(ws, self.r, "NOTES & SOURCES", self.lastci)
        notes = [
            f"Source data: {src}" + (f" (as of {f.as_of})" if f.as_of else "") + ".",
            "Discounting: end-of-year convention. Terminal-year UFCF is not normalised (capex vs D&A).",
            "Taxes are applied to EBIT at the stated rate; no NOL or deferred-tax modelling.",
            "Equity value = EV – total debt + cash & marketable securities – minority interest.",
            "All blue cells are hard-coded assumptions; all other cells are live formulas.",
        ]
        for i, t in enumerate(notes, start=1):
            put(ws, f"A{self.r + i}", t, kind="label", italic=True, size=9)

        ws.freeze_panes = "B5"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

    # ---------------------------------------------------------- Sensitivity
    def _grid(self, top: int, title: str, kind: str) -> tuple[int, int]:
        """
        Write one 5x5 grid. kind in {'price_g','ev_g','price_x'}. Returns (header_row, first_body_row).
        All body cells are independent formulas using only same-sheet linked inputs (black).
        """
        ss, S = self.ss, self.S
        cn = self.n
        pl = L(2 + cn)   # last column of linked UFCF vector (C..)
        per_rng = f"$C${S['period']}:${pl}${S['period']}"
        cf_rng = f"$C${S['ufcf']}:${pl}${S['ufcf']}"
        last_per = f"${pl}${S['period']}"
        last_cf = f"${pl}${S['ufcf']}"
        bridge = f"-$B${S['debt']}+$B${S['cash']}-$B${S['mi']}"

        band(ss, top, title, 7)
        put(ss, f"C{top+1}", "Exit EV/EBITDA multiple" if kind == "price_x" else "Terminal growth rate",
            kind="label", bold=True, align="center")
        ss.merge_cells(f"C{top+1}:G{top+1}")
        hdr = top + 2
        put(ss, f"A{hdr}", "WACC ↓", kind="label", bold=True, align="right")
        put(ss, f"B{hdr}", "WACC", kind="label", bold=True, align="center", bottom=True)

        step_cell = f"$B${S['mult_step']}" if kind == "price_x" else f"$B${S['g_step']}"
        base_cell = f"$B${S['mult']}" if kind == "price_x" else f"$B${S['g']}"
        col_fmt = FMT_MULT if kind == "price_x" else FMT_PCT2
        cols = ["C", "D", "E", "F", "G"]
        # column headers: centre = base (E); others = ± steps (formulas)
        if kind == "ev_g":  # mirror the first grid's headers
            for c in cols:
                put(ss, f"{c}{hdr}", f"={c}{self.S['hdr1']}", col_fmt, kind="calc", bold=True, bottom=True, align="center")
        else:
            put(ss, f"E{hdr}", f"={base_cell}", col_fmt, kind="calc", bold=True, bottom=True, align="center")
            put(ss, f"D{hdr}", f"=E{hdr}-{step_cell}", col_fmt, kind="calc", bold=True, bottom=True, align="center")
            put(ss, f"C{hdr}", f"=D{hdr}-{step_cell}", col_fmt, kind="calc", bold=True, bottom=True, align="center")
            put(ss, f"F{hdr}", f"=E{hdr}+{step_cell}", col_fmt, kind="calc", bold=True, bottom=True, align="center")
            put(ss, f"G{hdr}", f"=F{hdr}+{step_cell}", col_fmt, kind="calc", bold=True, bottom=True, align="center")
        body = hdr + 1
        # row headers (WACC)
        if kind == "ev_g":
            for k in range(5):
                put(ss, f"B{body+k}", f"=B{self.S['body1']+k}", FMT_PCT2, kind="calc", bold=True, align="center")
        else:
            put(ss, f"B{body+2}", f"=$B${S['wacc']}", FMT_PCT2, kind="calc", bold=True, align="center")
            put(ss, f"B{body+1}", f"=B{body+2}-$B${S['w_step']}", FMT_PCT2, kind="calc", bold=True, align="center")
            put(ss, f"B{body}", f"=B{body+1}-$B${S['w_step']}", FMT_PCT2, kind="calc", bold=True, align="center")
            put(ss, f"B{body+3}", f"=B{body+2}+$B${S['w_step']}", FMT_PCT2, kind="calc", bold=True, align="center")
            put(ss, f"B{body+4}", f"=B{body+3}+$B${S['w_step']}", FMT_PCT2, kind="calc", bold=True, align="center")

        for k in range(5):
            r = body + k
            w = f"$B{r}"
            for c in cols:
                x = f"{c}${hdr}"
                pv_cf = f"SUMPRODUCT({cf_rng}/(1+{w})^{per_rng})"
                if kind == "price_g":
                    f_ = (f'=IF({w}>{x},({pv_cf}+{last_cf}*(1+{x})/({w}-{x})/(1+{w})^{last_per}{bridge})/$B${S["shares"]},"n.m.")')
                    fmt = FMT_PRICE
                elif kind == "ev_g":
                    f_ = f'=IF({w}>{x},{pv_cf}+{last_cf}*(1+{x})/({w}-{x})/(1+{w})^{last_per},"n.m.")'
                    fmt = FMT_USD
                else:
                    f_ = f'=({pv_cf}+$B${S["ebitda_n"]}*{x}/(1+{w})^{last_per}{bridge})/$B${S["shares"]}'
                    fmt = FMT_PRICE
                base_case = (k == 2 and c == "E")
                put(ss, f"{c}{r}", f_, fmt, kind="calc", bold=base_case, align="center", box=base_case)
        if kind in ("price_g", "price_x"):
            rng = f"C{body}:G{body+4}"
            ss.conditional_formatting.add(rng, FormulaRule(
                formula=[f"AND(ISNUMBER(C{body}),C{body}>=$B${S['price']})"],
                fill=PatternFill("solid", bgColor="C6EFCE", fgColor="C6EFCE")))
            ss.conditional_formatting.add(rng, FormulaRule(
                formula=[f"AND(ISNUMBER(C{body}),C{body}<$B${S['price']})"],
                fill=PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE")))
        return hdr, body

    def _build_sens(self) -> None:
        ss, S, R, a = self.ss, self.S, self.R, self.a
        n = self.n
        ss.sheet_view.showGridLines = False
        ss.sheet_view.zoomScale = 90
        ss.column_dimensions["A"].width = 40
        for ci in range(2, max(8, 3 + n)):
            ss.column_dimensions[L(ci)].width = 15
        put(ss, "A1", f"{self.fin.company_name} ({self.fin.ticker}) — Sensitivity Analysis", kind="label", bold=True, size=14)
        put(ss, "A2", f"({self.fin.currency} in millions, except per-share data)  |  Every cell is a live formula driven by DCF_Model",
            kind="label", italic=True, size=9)

        band(ss, 4, "LINKED INPUTS (live links to DCF_Model — do not overwrite)", 7)
        rows = ["period", "ufcf", "wacc", "g", "mult", "ebitda_n", "debt", "cash", "mi", "shares", "price",
                "w_step", "g_step", "mult_step"]
        for i, k in enumerate(rows):
            S[k] = 5 + i
        last = self.last
        put(ss, f"A{S['period']}", "Period (t)", kind="label")
        put(ss, f"A{S['ufcf']}", "Unlevered free cash flow", kind="label")
        for i in range(n):
            src_c, dst_c = L(3 + i), L(3 + i)
            put(ss, f"{dst_c}{S['period']}", f"=DCF_Model!{src_c}{R['period']}", FMT_INT)
            put(ss, f"{dst_c}{S['ufcf']}", f"=DCF_Model!{src_c}{R['ufcf']}", FMT_NUM)
        links = [
            ("wacc", "Base-case WACC", f"=DCF_Model!B{R['wacc']}", FMT_PCT2),
            ("g", "Base-case terminal growth", f"=DCF_Model!B{R['g']}", FMT_PCT2),
            ("mult", "Base-case exit multiple", f"=DCF_Model!B{R['mult']}", FMT_MULT),
            ("ebitda_n", "Terminal-year EBITDA", f"=DCF_Model!{last}{R['ebitda']}", FMT_NUM),
            ("debt", "Total debt", f"=DCF_Model!B{R['debt']}", FMT_NUM),
            ("cash", "Cash & marketable securities", f"=DCF_Model!B{R['cash']}", FMT_NUM),
            ("mi", "Minority interest", f"=DCF_Model!B{R['mi']}", FMT_NUM),
            ("shares", "Diluted shares (mm)", f"=DCF_Model!B{R['shares']}", FMT_NUM),
            ("price", "Current share price ($)", f"=DCF_Model!B{R['price']}", FMT_PRICE),
        ]
        for k, lab, fml, fmt in links:
            put(ss, f"A{S[k]}", lab, kind="label")
            put(ss, f"B{S[k]}", fml, fmt)
        put(ss, f"A{S['w_step']}", "WACC step (grid increment)", kind="label")
        put(ss, f"B{S['w_step']}", a.wacc_step, FMT_PCT2, kind="input", comment="Grid increment — editable.")
        put(ss, f"A{S['g_step']}", "Terminal growth step", kind="label")
        put(ss, f"B{S['g_step']}", a.growth_step, FMT_PCT2, kind="input", comment="Grid increment — editable.")
        put(ss, f"A{S['mult_step']}", "Exit multiple step", kind="label")
        put(ss, f"B{S['mult_step']}", a.exit_multiple_step, FMT_MULT, kind="input", comment="Grid increment — editable.")

        top1 = S["mult_step"] + 2
        hdr1, body1 = self._grid_wrapper(top1, "IMPLIED SHARE PRICE ($) — WACC vs TERMINAL GROWTH (GORDON GROWTH)", "price_g")
        S["hdr1"], S["body1"] = hdr1, body1
        chk = body1 + 5
        S["check"] = chk
        put(ss, f"A{chk}", "Check: base-case cell – DCF_Model Gordon price", kind="label", italic=True, size=9)
        put(ss, f"B{chk}", f"=ROUND(E{body1+2}-DCF_Model!B{R['px']},6)", FMT_PRICE)
        put(ss, f"C{chk}", f'=IF(B{chk}=0,"OK","CHECK")', kind="calc", bold=True, align="center")
        put(ss, f"A{chk+1}", "Green = at/above current price; red = below current price.", kind="label", italic=True, size=9)

        top2 = chk + 3
        hdr2, body2 = self._grid_wrapper(top2, "IMPLIED ENTERPRISE VALUE ($mm) — WACC vs TERMINAL GROWTH (GORDON GROWTH)", "ev_g")
        top3 = body2 + 6
        hdr3, body3 = self._grid_wrapper(top3, "IMPLIED SHARE PRICE ($) — WACC vs EXIT MULTIPLE", "price_x")
        chk2 = body3 + 5
        put(ss, f"A{chk2}", "Check: base-case cell – DCF_Model Exit-Multiple price", kind="label", italic=True, size=9)
        put(ss, f"B{chk2}", f"=ROUND(E{body3+2}-DCF_Model!C{R['px']},6)", FMT_PRICE)
        put(ss, f"C{chk2}", f'=IF(B{chk2}=0,"OK","CHECK")', kind="calc", bold=True, align="center")
        S["check2"], S["body3"], S["body2"] = chk2, body3, body2

        ss.freeze_panes = "A4"
        ss.page_setup.orientation = "landscape"
        ss.page_setup.fitToWidth = 1
        ss.page_setup.fitToHeight = 0
        ss.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

    def _grid_wrapper(self, top: int, title: str, kind: str) -> tuple[int, int]:
        return self._grid(top, title, kind)

    # --------------------------------------------------------------- public
    def build(self, output_path: str | Path) -> Path:
        self._build_dcf()
        self._build_sens()
        self.wb.calculation.fullCalcOnLoad = True  # Excel recalculates on open
        out = Path(output_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        self.wb.save(out)
        return out


def build_dcf_workbook(fin: Financials, a: Assumptions, output_path: str | Path = "output/DCF_Model.xlsx") -> Path:
    """Convenience wrapper: build and save the workbook."""
    return DCFWorkbookBuilder(fin, a).build(output_path)


# ══════════════════════════════════════════════════════════════════════════
# Demo data & verification
# ══════════════════════════════════════════════════════════════════════════
def sample_aapl() -> tuple[Financials, Assumptions]:
    """
    Illustrative Apple Inc. case. Base-year figures: FY2024 10-K (FYE Sep-28-2024), $mm.
    Share price, beta, and forecast drivers are ILLUSTRATIVE analyst assumptions — refresh via data_ingestion.
    """
    fin = Financials(
        ticker="AAPL", company_name="Apple Inc.", currency="USD", base_fiscal_year=2024, fiscal_year_end="September",
        base_revenue=391_035.0, base_ebitda=134_661.0, base_da=11_445.0, base_net_income=93_736.0,
        share_price=225.00, diluted_shares=15_408.0,
        total_debt=106_629.0,           # CP 9,967 + current term debt 10,912 + non-current term debt 85,750
        cash_and_equivalents=156_650.0,  # cash 29,943 + current mkt. sec. 35,228 + non-current mkt. sec. 91,479
        minority_interest=0.0,
        historical=[
            HistoricalPeriod(fiscal_year=2022, revenue=394_328.0, ebitda=130_541.0, capex=10_708.0, net_income=99_803.0),
            HistoricalPeriod(fiscal_year=2023, revenue=383_285.0, ebitda=125_820.0, capex=10_959.0, net_income=96_995.0),
            HistoricalPeriod(fiscal_year=2024, revenue=391_035.0, ebitda=134_661.0, capex=9_447.0, net_income=93_736.0),
        ],
        data_source="Apple Inc. Form 10-K FY2024 (SEC EDGAR); share price illustrative",
    )
    a = Assumptions(
        revenue_growth=[0.060, 0.065, 0.065, 0.060, 0.055],
        ebitda_margin=[0.350, 0.358, 0.365, 0.370, 0.375],
        da_pct_revenue=[0.029, 0.029, 0.029, 0.029, 0.029],
        capex_pct_revenue=[0.027, 0.027, 0.027, 0.027, 0.027],
        nwc_pct_incremental_revenue=[-0.02, -0.02, -0.02, -0.02, -0.02],
        tax_rate=0.17,
        risk_free_rate=0.0425, equity_risk_premium=0.045, beta=1.10, pre_tax_cost_of_debt=0.040,
        target_debt_weight=None,
        terminal_growth_rate=0.030, exit_ev_ebitda_multiple=22.0,
    )
    return fin, a


def _recalc_copy(path: Path, timeout: int = 120) -> Optional[Path]:
    """Recalculate a COPY with headless LibreOffice (if installed) so cached values can be read back."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        return None
    tmp = Path(tempfile.mkdtemp(prefix="dealflow_"))
    try:
        subprocess.run([exe, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(tmp), str(path)],
                       check=True, capture_output=True, timeout=timeout)
    except Exception:
        return None
    out = tmp / path.name
    return out if out.exists() else None


def verify_against_engine(builder: DCFWorkbookBuilder, path: Path) -> Optional[bool]:
    """Compare recalculated Excel values with the Python engine. Returns None if LibreOffice is unavailable."""
    res = run_dcf(builder.fin, builder.a)
    calc = _recalc_copy(path)
    if calc is None:
        print("ℹ  LibreOffice not found — skipped Excel-vs-Python parity check (open the file in Excel: it recalculates on load).")
        return None
    wb = load_workbook(calc, data_only=True)
    dcf, sens = wb["DCF_Model"], wb["Sensitivity_Analysis"]
    R, S = builder.R, builder.S
    checks = [
        ("WACC", dcf[f"B{R['wacc']}"].value, res.wacc.wacc),
        ("EV (Gordon)", dcf[f"B{R['ev']}"].value, res.gordon.enterprise_value),
        ("EV (Exit multiple)", dcf[f"C{R['ev']}"].value, res.exit_multiple.enterprise_value),
        ("Price (Gordon)", dcf[f"B{R['px']}"].value, res.gordon.implied_share_price),
        ("Price (Exit multiple)", dcf[f"C{R['px']}"].value, res.exit_multiple.implied_share_price),
        ("IRR check", dcf[f"B{R['irr']}"].value, res.irr_check),
        ("Sens. price [WACC-1 step, g+1 step]", sens[f"F{S['body1']+1}"].value, res.sensitivity_price_gordon.values[1][3]),
        ("Sens. EV [WACC+2 steps, g-2 steps]", sens[f"C{S['body2']+4}"].value, res.sensitivity_ev_gordon.values[4][0]),
        ("Sens. price exit [WACC+1, mult+2]", sens[f"G{S['body3']+3}"].value, res.sensitivity_price_exit.values[3][4]),
    ]
    ok = True
    print(f"\n{'Metric':<40}{'Excel':>18}{'Python':>18}   Δ")
    for name, xl, py in checks:
        good = xl is not None and py is not None and abs(xl - py) <= 1e-6 * max(1.0, abs(py))
        ok &= good
        print(f"{name:<40}{xl:>18,.6f}{py:>18,.6f}   {'✔' if good else '✘'}")
    flags = [dcf[f"C{R['irr_d']}"].value, dcf[f"C{R['npv_d']}"].value, sens[f"C{S['check']}"].value, sens[f"C{S['check2']}"].value]
    print("In-sheet integrity flags:", flags)
    ok &= all(v == "OK" for v in flags)
    return ok


if __name__ == "__main__":
    fin, assumptions = sample_aapl()
    builder = DCFWorkbookBuilder(fin, assumptions)
    out_path = builder.build(Path("output") / "AAPL_DCF_Model.xlsx")
    print(f"✅ Workbook written: {out_path.resolve()}")

    r = run_dcf(fin, assumptions)
    print(f"\nPython engine — WACC {r.wacc.wacc:.2%} | Gordon: EV ${r.gordon.enterprise_value:,.0f}mm, "
          f"${r.gordon.implied_share_price:,.2f}/sh | Exit: EV ${r.exit_multiple.enterprise_value:,.0f}mm, "
          f"${r.exit_multiple.implied_share_price:,.2f}/sh | Current ${fin.share_price:,.2f}")
    verdict = verify_against_engine(builder, out_path)
    if verdict is True:
        print("\n✅ Excel formulas reproduce the Python engine to 1e-6.")
    elif verdict is False:
        print("\n❌ Mismatch between Excel and Python — investigate.")

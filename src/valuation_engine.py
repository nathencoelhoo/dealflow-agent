"""
valuation_engine.py — deterministic valuation math (pure Python / numpy / numpy-financial).

ZERO-LLM-MATH GUARANTEE: every number in DealFlow-Agent is produced here (or by the Excel
formulas that mirror this module). Agents may only *read* the Pydantic outputs.

Conventions
-----------
* End-of-year discounting: period t cash flow is discounted by (1 + WACC)^t.
* Terminal-year UFCF is NOT normalised (capex == D&A) — set the final-year assumptions accordingly.
* Taxes are levied on EBIT at `tax_rate` (no NOL modelling; negative EBIT yields a tax credit).
* Equity bridge: Equity = EV - total debt + cash - minority interest.
* Excel mirror: src/excel_builder.py reproduces these exact formulas; the two are cross-checked.
"""
from __future__ import annotations

import math
from typing import Optional, Sequence

import numpy as np
import numpy_financial as npf

try:  # package import (python -m src...., streamlit app, tests)
    from .schemas import (
        Assumptions, CompanyComp, CompsResult, DCFResult, Financials, ImpliedFromComps,
        MethodValuation, MultipleStats, ProjectionYear, SensitivityMatrix, ValuationRange, WACCResult,
    )
except ImportError:  # direct script execution
    from schemas import (  # type: ignore
        Assumptions, CompanyComp, CompsResult, DCFResult, Financials, ImpliedFromComps,
        MethodValuation, MultipleStats, ProjectionYear, SensitivityMatrix, ValuationRange, WACCResult,
    )

GRID_SIZE = 5  # 5x5 sensitivity matrices


# ══════════════════════════════════════════════════════════════════════════
# 1. WACC (CAPM)
# ══════════════════════════════════════════════════════════════════════════
def compute_wacc(fin: Financials, a: Assumptions) -> WACCResult:
    """
    Cost of equity (CAPM):  Ke = Rf + Beta x ERP
    After-tax cost of debt: Kd x (1 - t)
    Weights: target D/(D+E) if supplied, else market values (D / (D + price x diluted shares)).
    WACC = E/V x Ke + D/V x Kd x (1 - t)
    """
    cost_of_equity = a.risk_free_rate + a.beta * a.equity_risk_premium
    after_tax_kd = a.pre_tax_cost_of_debt * (1.0 - a.tax_rate)

    if a.target_debt_weight is not None:
        debt_w = a.target_debt_weight
    else:
        debt_w = fin.total_debt / (fin.total_debt + fin.market_cap)
    equity_w = 1.0 - debt_w
    wacc = equity_w * cost_of_equity + debt_w * after_tax_kd

    return WACCResult(
        risk_free_rate=a.risk_free_rate, beta=a.beta, equity_risk_premium=a.equity_risk_premium,
        cost_of_equity=cost_of_equity, pre_tax_cost_of_debt=a.pre_tax_cost_of_debt,
        tax_rate=a.tax_rate, after_tax_cost_of_debt=after_tax_kd,
        equity_weight=equity_w, debt_weight=debt_w, wacc=wacc,
    )


# ══════════════════════════════════════════════════════════════════════════
# 2. UFCF projections
# ══════════════════════════════════════════════════════════════════════════
def build_projections(fin: Financials, a: Assumptions, wacc: float) -> list[ProjectionYear]:
    """
    Revenue_t = Revenue_{t-1} x (1 + g_t)
    EBITDA = Revenue x margin;  EBIT = EBITDA - D&A;  NOPAT = EBIT x (1 - t)
    UFCF = NOPAT + D&A - Capex - dNWC,   dNWC = (Rev_t - Rev_{t-1}) x NWC%
    """
    out: list[ProjectionYear] = []
    prev_rev = fin.base_revenue
    for i in range(a.projection_years):
        t = i + 1
        revenue = prev_rev * (1.0 + a.revenue_growth[i])
        ebitda = revenue * a.ebitda_margin[i]
        da = revenue * a.da_pct_revenue[i]
        ebit = ebitda - da
        taxes = ebit * a.tax_rate
        nopat = ebit - taxes
        capex = revenue * a.capex_pct_revenue[i]
        delta_nwc = (revenue - prev_rev) * a.nwc_pct_incremental_revenue[i]
        ufcf = nopat + da - capex - delta_nwc
        df = 1.0 / (1.0 + wacc) ** t
        out.append(ProjectionYear(
            period=t, fiscal_year=fin.base_fiscal_year + t, revenue=revenue,
            revenue_growth=a.revenue_growth[i], ebitda=ebitda, ebitda_margin=a.ebitda_margin[i],
            da=da, ebit=ebit, taxes=taxes, nopat=nopat, capex=capex, delta_nwc=delta_nwc,
            ufcf=ufcf, discount_factor=df, pv_ufcf=ufcf * df,
        ))
        prev_rev = revenue
    return out


# ══════════════════════════════════════════════════════════════════════════
# 3. Terminal value, EV, equity, per-share
# ══════════════════════════════════════════════════════════════════════════
def terminal_value_gordon(final_ufcf: float, wacc: float, g: float) -> float:
    """TV = UFCF_N x (1 + g) / (WACC - g)."""
    if wacc <= g:
        raise ValueError(f"WACC ({wacc:.4%}) must exceed terminal growth ({g:.4%}).")
    return final_ufcf * (1.0 + g) / (wacc - g)


def terminal_value_exit_multiple(final_ebitda: float, multiple: float) -> float:
    """TV = EBITDA_N x exit EV/EBITDA multiple."""
    return final_ebitda * multiple


def pv_of_cash_flows(ufcf: Sequence[float], wacc: float) -> float:
    """Sum of end-of-year discounted UFCFs via numpy-financial (t=0 slot is zero)."""
    return float(npf.npv(wacc, [0.0, *ufcf]))


def equity_bridge(enterprise_value: float, fin: Financials) -> float:
    return enterprise_value - fin.total_debt + fin.cash_and_equivalents - fin.minority_interest


def _value_method(
    method: str, terminal_value: float, projections: list[ProjectionYear],
    wacc: float, fin: Financials,
) -> MethodValuation:
    n = len(projections)
    ufcf = [p.ufcf for p in projections]
    sum_pv = pv_of_cash_flows(ufcf, wacc)
    pv_tv = terminal_value / (1.0 + wacc) ** n
    ev = sum_pv + pv_tv
    equity = equity_bridge(ev, fin)
    price = equity / fin.diluted_shares
    final = projections[-1]
    # Cross-implied metrics (standard banker sanity checks)
    implied_multiple = terminal_value / final.ebitda if final.ebitda else float("nan")
    implied_g = (terminal_value * wacc - final.ufcf) / (terminal_value + final.ufcf)
    return MethodValuation(
        method=method, terminal_value=terminal_value, pv_terminal_value=pv_tv,
        sum_pv_ufcf=sum_pv, enterprise_value=ev, equity_value=equity,
        implied_share_price=price, premium_to_current=price / fin.share_price - 1.0,
        tv_pct_of_ev=pv_tv / ev if ev else float("nan"),
        implied_exit_multiple=implied_multiple, implied_perpetuity_growth=implied_g,
    )


# ══════════════════════════════════════════════════════════════════════════
# 4. Sensitivity matrices
# ══════════════════════════════════════════════════════════════════════════
def sensitivity_axis(center: float, step: float, n: int = GRID_SIZE) -> list[float]:
    """Symmetric axis around the base case, e.g. center +/- 2 steps for n = 5."""
    half = n // 2
    return [center + (k - half) * step for k in range(n)]


def _ev_gordon(ufcf: Sequence[float], w: float, g: float) -> Optional[float]:
    if w <= g:
        return None
    tv = terminal_value_gordon(ufcf[-1], w, g)
    return pv_of_cash_flows(ufcf, w) + tv / (1.0 + w) ** len(ufcf)


def _ev_exit(ufcf: Sequence[float], final_ebitda: float, w: float, mult: float) -> float:
    tv = terminal_value_exit_multiple(final_ebitda, mult)
    return pv_of_cash_flows(ufcf, w) + tv / (1.0 + w) ** len(ufcf)


def sensitivity_wacc_growth(
    projections: list[ProjectionYear], fin: Financials, base_wacc: float, base_g: float,
    wacc_step: float, growth_step: float,
) -> tuple[SensitivityMatrix, SensitivityMatrix]:
    """5x5 WACC (rows) x terminal growth (cols) grids: implied share price and enterprise value."""
    ufcf = [p.ufcf for p in projections]
    waccs = sensitivity_axis(base_wacc, wacc_step)
    gs = sensitivity_axis(base_g, growth_step)
    ev_grid: list[list[Optional[float]]] = []
    px_grid: list[list[Optional[float]]] = []
    for w in waccs:
        ev_row, px_row = [], []
        for g in gs:
            ev = _ev_gordon(ufcf, w, g)
            ev_row.append(ev)
            px_row.append(None if ev is None else equity_bridge(ev, fin) / fin.diluted_shares)
        ev_grid.append(ev_row)
        px_grid.append(px_row)
    common = dict(row_label="WACC", col_label="Terminal growth rate", row_values=waccs, col_values=gs)
    return (
        SensitivityMatrix(title="Implied share price — WACC vs terminal growth (Gordon Growth)",
                          metric="implied_share_price", values=px_grid, **common),
        SensitivityMatrix(title="Implied enterprise value — WACC vs terminal growth (Gordon Growth)",
                          metric="enterprise_value", values=ev_grid, **common),
    )


def sensitivity_wacc_exit_multiple(
    projections: list[ProjectionYear], fin: Financials, base_wacc: float,
    base_multiple: float, wacc_step: float, multiple_step: float,
) -> SensitivityMatrix:
    """5x5 WACC x exit-multiple grid of implied share price."""
    ufcf = [p.ufcf for p in projections]
    final_ebitda = projections[-1].ebitda
    waccs = sensitivity_axis(base_wacc, wacc_step)
    mults = sensitivity_axis(base_multiple, multiple_step)
    grid = [[equity_bridge(_ev_exit(ufcf, final_ebitda, w, m), fin) / fin.diluted_shares for m in mults]
            for w in waccs]
    return SensitivityMatrix(
        title="Implied share price — WACC vs exit multiple", metric="implied_share_price",
        row_label="WACC", col_label="Exit EV/EBITDA multiple",
        row_values=waccs, col_values=mults, values=grid,
    )


# ══════════════════════════════════════════════════════════════════════════
# 5. Orchestrator
# ══════════════════════════════════════════════════════════════════════════
def run_dcf(fin: Financials, a: Assumptions) -> DCFResult:
    """Full deterministic DCF: WACC -> UFCF -> TV (both methods) -> EV -> equity -> price -> sensitivities."""
    w = compute_wacc(fin, a)
    proj = build_projections(fin, a, w.wacc)
    final = proj[-1]

    tv_g = terminal_value_gordon(final.ufcf, w.wacc, a.terminal_growth_rate)
    tv_x = terminal_value_exit_multiple(final.ebitda, a.exit_ev_ebitda_multiple)
    gordon = _value_method("gordon_growth", tv_g, proj, w.wacc, fin)
    exit_m = _value_method("exit_multiple", tv_x, proj, w.wacc, fin)

    sens_px, sens_ev = sensitivity_wacc_growth(
        proj, fin, w.wacc, a.terminal_growth_rate, a.wacc_step, a.growth_step)
    sens_exit = sensitivity_wacc_exit_multiple(
        proj, fin, w.wacc, a.exit_ev_ebitda_multiple, a.wacc_step, a.exit_multiple_step)

    # Internal-consistency proof: discounting at WACC means IRR(-EV, UFCF..., +TV) == WACC.
    ufcf = [p.ufcf for p in proj]
    flows = [-gordon.enterprise_value, *ufcf[:-1], ufcf[-1] + tv_g]
    irr = float(npf.irr(flows))
    irr_val = None if math.isnan(irr) else irr
    npv_diff = pv_of_cash_flows(ufcf, w.wacc) - sum(p.pv_ufcf for p in proj)

    return DCFResult(
        ticker=fin.ticker, company_name=fin.company_name, current_share_price=fin.share_price,
        projections=proj, wacc=w, gordon=gordon, exit_multiple=exit_m,
        sensitivity_price_gordon=sens_px, sensitivity_ev_gordon=sens_ev,
        sensitivity_price_exit=sens_exit, irr_check=irr_val, npv_check_diff=npv_diff,
    )


# ══════════════════════════════════════════════════════════════════════════
# 6. Trading comparables
# ══════════════════════════════════════════════════════════════════════════
def _stats(name: str, values: list[float]) -> Optional[MultipleStats]:
    if not values:
        return None
    arr = np.asarray(values, dtype=float)
    return MultipleStats(
        multiple=name, count=int(arr.size), minimum=float(arr.min()),
        p25=float(np.percentile(arr, 25)), median=float(np.median(arr)), mean=float(arr.mean()),
        p75=float(np.percentile(arr, 75)), maximum=float(arr.max()),
    )


def compute_comps(fin: Financials, comps: Sequence[CompanyComp]) -> CompsResult:
    """
    EV/Revenue, EV/EBITDA and P/E statistics across the peer set, applied to the target's
    base-year metrics (25th pct / median / 75th pct). Non-positive denominators are excluded.
    """
    series: dict[str, list[float]] = {"EV/Revenue": [], "EV/EBITDA": [], "P/E": []}
    for c in comps:
        if c.revenue and c.revenue > 0:
            series["EV/Revenue"].append(c.enterprise_value / c.revenue)
        if c.ebitda and c.ebitda > 0:
            series["EV/EBITDA"].append(c.enterprise_value / c.ebitda)
        if c.net_income and c.net_income > 0:
            series["P/E"].append(c.market_cap / c.net_income)

    targets = {"EV/Revenue": fin.base_revenue, "EV/EBITDA": fin.base_ebitda, "P/E": fin.base_net_income}
    stats: list[MultipleStats] = []
    implied: list[ImpliedFromComps] = []
    for name, vals in series.items():
        s = _stats(name, vals)
        metric = targets[name]
        if s is None or metric is None or metric <= 0:
            continue
        stats.append(s)
        evs, prices = [], []
        for m in (s.p25, s.median, s.p75):
            if name == "P/E":
                price = m * metric / fin.diluted_shares
                equity = price * fin.diluted_shares
                ev = equity + fin.total_debt - fin.cash_and_equivalents + fin.minority_interest
            else:
                ev = m * metric
                price = equity_bridge(ev, fin) / fin.diluted_shares
            evs.append(ev)
            prices.append(price)
        implied.append(ImpliedFromComps(
            multiple=name, target_metric=metric,
            enterprise_value_low=evs[0], enterprise_value_mid=evs[1], enterprise_value_high=evs[2],
            share_price_low=prices[0], share_price_mid=prices[1], share_price_high=prices[2],
        ))
    return CompsResult(stats=stats, implied=implied)


# ══════════════════════════════════════════════════════════════════════════
# 7. Football field
# ══════════════════════════════════════════════════════════════════════════
def _range_from_matrix(label: str, m: SensitivityMatrix, mid: float) -> ValuationRange:
    vals = [v for row in m.values for v in row if v is not None]
    return ValuationRange(method=label, low=min(vals), mid=mid, high=max(vals))


def football_field(dcf: DCFResult, comps: Optional[CompsResult] = None) -> list[ValuationRange]:
    """Per-share valuation ranges for the dashboard chart (DCF grids min-max; comps 25th-75th pct)."""
    bars = [
        _range_from_matrix("DCF — Gordon Growth (WACC x g)", dcf.sensitivity_price_gordon,
                           dcf.gordon.implied_share_price),
        _range_from_matrix("DCF — Exit Multiple (WACC x multiple)", dcf.sensitivity_price_exit,
                           dcf.exit_multiple.implied_share_price),
    ]
    if comps:
        for imp in comps.implied:
            bars.append(ValuationRange(method=f"Trading comps — {imp.multiple}",
                                       low=imp.share_price_low, mid=imp.share_price_mid,
                                       high=imp.share_price_high))
    return bars

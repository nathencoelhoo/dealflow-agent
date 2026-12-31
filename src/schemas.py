"""
schemas.py — Pydantic v2 contracts for DealFlow-Agent.

Every object that crosses a boundary (data ingestion -> valuation engine ->
Excel builder -> LLM agents -> dashboard) is defined here.

DESIGN RULE — "Zero LLM Math":
    * `Financials`, `Assumptions`, `CompanyComp`        -> INPUTS  (data / analyst)
    * `DCFResult`, `CompsResult`, `ValuationRange`      -> OUTPUTS (valuation_engine.py ONLY)
    * `DealMemo`                                        -> narrative text written by an LLM,
      with all numbers injected from engine outputs. LLMs never produce a figure.

Units: all currency amounts are in MILLIONS of the reporting currency unless a
field says otherwise; share counts are in millions; per-share data in currency units.
Rates are decimals (0.05 == 5%).
"""
from __future__ import annotations

from datetime import date, datetime, timezone
from typing import Literal, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator


class _Strict(BaseModel):
    """Base model: reject unknown keys (catches LLM / JSON typos) and validate on assignment."""

    model_config = ConfigDict(extra="forbid", validate_assignment=True)


# ══════════════════════════════════════════════════════════════════════════
# INPUT SCHEMAS
# ══════════════════════════════════════════════════════════════════════════
class HistoricalPeriod(_Strict):
    """One historical fiscal year (context for the analyst / memo; not used in DCF math)."""

    fiscal_year: int = Field(ge=1990, le=2100)
    revenue: float
    ebitda: float
    capex: Optional[float] = Field(default=None, ge=0)
    net_income: Optional[float] = None


class Financials(_Strict):
    """Base-year operating data + market data + capital structure for the target."""

    ticker: str = Field(min_length=1, max_length=12)
    company_name: str = Field(min_length=1)
    currency: str = "USD"
    base_fiscal_year: int = Field(ge=1990, le=2100, description="Last actual fiscal year (t = 0).")
    fiscal_year_end: str = Field(default="", description="e.g. 'September'")

    # Base-year (LTM / last FY) operating metrics — $mm
    base_revenue: float = Field(gt=0)
    base_ebitda: float
    base_da: float = Field(ge=0, description="Depreciation & amortization")
    base_net_income: Optional[float] = None

    # Market data & capital structure
    share_price: float = Field(gt=0, description="Current share price (currency units)")
    diluted_shares: float = Field(gt=0, description="Diluted shares outstanding (millions)")
    total_debt: float = Field(ge=0, description="Short + long-term debt incl. commercial paper ($mm)")
    cash_and_equivalents: float = Field(ge=0, description="Cash + marketable securities ($mm)")
    minority_interest: float = Field(default=0.0, ge=0)

    historical: list[HistoricalPeriod] = Field(default_factory=list)
    data_source: str = Field(default="", description="Citation shown in the Excel notes block.")
    as_of: Optional[date] = None

    @field_validator("ticker")
    @classmethod
    def _upper_ticker(cls, v: str) -> str:
        return v.strip().upper()

    @property
    def market_cap(self) -> float:
        return self.share_price * self.diluted_shares

    @property
    def net_debt(self) -> float:
        return self.total_debt - self.cash_and_equivalents + self.minority_interest


class Assumptions(_Strict):
    """
    Analyst / agent-supplied forecast and valuation assumptions.
    Per-year lists must all have the same length (= projection horizon, 3-10 years).
    """

    # Operating forecast (one entry per projection year)
    revenue_growth: list[float]
    ebitda_margin: list[float]
    da_pct_revenue: list[float]
    capex_pct_revenue: list[float]
    nwc_pct_incremental_revenue: list[float] = Field(
        description="Net working-capital INVESTMENT as % of the change in revenue "
        "(positive = cash outflow, negative = cash release)."
    )
    tax_rate: float = Field(ge=0, le=0.6)

    # CAPM / WACC
    risk_free_rate: float = Field(ge=0, le=0.25)
    equity_risk_premium: float = Field(ge=0, le=0.20)
    beta: float = Field(gt=0, le=5)
    pre_tax_cost_of_debt: float = Field(ge=0, le=0.30)
    target_debt_weight: Optional[float] = Field(
        default=None, ge=0, lt=1,
        description="D/(D+E). If None, market-value weights are derived from Financials.",
    )

    # Terminal value
    terminal_growth_rate: float = Field(ge=-0.02, le=0.06)
    exit_ev_ebitda_multiple: float = Field(gt=0, le=100)

    # Sensitivity grid steps (5x5 grid centred on the base case)
    wacc_step: float = Field(default=0.005, gt=0, le=0.05)
    growth_step: float = Field(default=0.0025, gt=0, le=0.05)
    exit_multiple_step: float = Field(default=1.0, gt=0, le=20)

    @property
    def projection_years(self) -> int:
        return len(self.revenue_growth)

    @model_validator(mode="after")
    def _check_vectors(self) -> "Assumptions":
        series = {
            "revenue_growth": self.revenue_growth,
            "ebitda_margin": self.ebitda_margin,
            "da_pct_revenue": self.da_pct_revenue,
            "capex_pct_revenue": self.capex_pct_revenue,
            "nwc_pct_incremental_revenue": self.nwc_pct_incremental_revenue,
        }
        n = len(self.revenue_growth)
        if not 3 <= n <= 10:
            raise ValueError(f"Projection horizon must be 3-10 years, got {n}.")
        for name, vals in series.items():
            if len(vals) != n:
                raise ValueError(f"'{name}' has {len(vals)} entries; expected {n}.")
        bounds = {
            "revenue_growth": (-0.5, 1.5),
            "ebitda_margin": (-1.0, 1.0),
            "da_pct_revenue": (0.0, 1.0),
            "capex_pct_revenue": (0.0, 1.0),
            "nwc_pct_incremental_revenue": (-1.0, 1.0),
        }
        for name, (lo, hi) in bounds.items():
            for i, v in enumerate(series[name], start=1):
                if not lo <= v <= hi:
                    raise ValueError(f"'{name}' year {i} = {v} outside [{lo}, {hi}] — check decimals vs %.")
        return self


class CompanyComp(_Strict):
    """A trading comparable (inputs for the comps engine). $mm."""

    ticker: str
    name: str = ""
    market_cap: float = Field(gt=0)
    enterprise_value: float = Field(gt=0)
    revenue: Optional[float] = None
    ebitda: Optional[float] = None
    net_income: Optional[float] = None


# ══════════════════════════════════════════════════════════════════════════
# OUTPUT SCHEMAS (produced exclusively by valuation_engine.py)
# ══════════════════════════════════════════════════════════════════════════
class ProjectionYear(_Strict):
    """
    One projected year. Sign convention in this object: costs / outflows are POSITIVE
    magnitudes (taxes, capex, delta_nwc); UFCF = nopat + da - capex - delta_nwc.
    """

    period: int
    fiscal_year: int
    revenue: float
    revenue_growth: float
    ebitda: float
    ebitda_margin: float
    da: float
    ebit: float
    taxes: float
    nopat: float
    capex: float
    delta_nwc: float
    ufcf: float
    discount_factor: float
    pv_ufcf: float


class WACCResult(_Strict):
    risk_free_rate: float
    beta: float
    equity_risk_premium: float
    cost_of_equity: float
    pre_tax_cost_of_debt: float
    tax_rate: float
    after_tax_cost_of_debt: float
    equity_weight: float
    debt_weight: float
    wacc: float


class MethodValuation(_Strict):
    """Valuation under one terminal-value method."""

    method: Literal["gordon_growth", "exit_multiple"]
    terminal_value: float
    pv_terminal_value: float
    sum_pv_ufcf: float
    enterprise_value: float
    equity_value: float
    implied_share_price: float
    premium_to_current: float
    tv_pct_of_ev: float
    implied_exit_multiple: float
    implied_perpetuity_growth: float


class SensitivityMatrix(_Strict):
    """5x5 grid. `values[i][j]` corresponds to row_values[i] x col_values[j]; None = not meaningful."""

    title: str
    metric: Literal["implied_share_price", "enterprise_value"]
    row_label: str
    col_label: str
    row_values: list[float]
    col_values: list[float]
    values: list[list[Optional[float]]]


class DCFResult(_Strict):
    ticker: str
    company_name: str
    current_share_price: float
    projections: list[ProjectionYear]
    wacc: WACCResult
    gordon: MethodValuation
    exit_multiple: MethodValuation
    sensitivity_price_gordon: SensitivityMatrix
    sensitivity_ev_gordon: SensitivityMatrix
    sensitivity_price_exit: SensitivityMatrix
    irr_check: Optional[float] = Field(
        default=None, description="IRR of (-EV, UFCFs, +TV); must equal WACC (internal consistency proof)."
    )
    npv_check_diff: float = Field(description="npf.npv(UFCF) minus sum of discounted UFCF; ~0.")


class MultipleStats(_Strict):
    multiple: Literal["EV/Revenue", "EV/EBITDA", "P/E"]
    count: int
    minimum: float
    p25: float
    median: float
    mean: float
    p75: float
    maximum: float


class ImpliedFromComps(_Strict):
    multiple: Literal["EV/Revenue", "EV/EBITDA", "P/E"]
    target_metric: float
    enterprise_value_low: float
    enterprise_value_mid: float
    enterprise_value_high: float
    share_price_low: float
    share_price_mid: float
    share_price_high: float


class CompsResult(_Strict):
    stats: list[MultipleStats]
    implied: list[ImpliedFromComps]


class ValuationRange(_Strict):
    """One bar on the football-field chart ($ / share)."""

    method: str
    low: float
    mid: float
    high: float


# ══════════════════════════════════════════════════════════════════════════
# AGENT OUTPUT
# ══════════════════════════════════════════════════════════════════════════
class RiskItem(_Strict):
    category: Literal["Market", "Operational", "Regulatory", "Financial", "Execution", "ESG", "Other"]
    description: str
    severity: Literal["Low", "Medium", "High"]
    mitigant: str = ""


class DealMemo(_Strict):
    """
    Final IC-style memo. Narrative fields are LLM-authored; ALL quantitative content
    lives in `valuation` / `comps` (engine-produced) and is merely referenced by the memo.
    """

    ticker: str
    company_name: str
    generated_at: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))
    deal_type: Literal["Acquisition", "Merger", "Take-Private", "Minority Investment"] = "Acquisition"
    headline: str
    executive_summary: str
    investment_thesis: list[str] = Field(default_factory=list)
    key_risks: list[RiskItem] = Field(default_factory=list)
    valuation_commentary: str = ""
    recommendation: Literal["Pursue", "Monitor", "Pass"]
    valuation: DCFResult
    comps: Optional[CompsResult] = None
    football_field: list[ValuationRange] = Field(default_factory=list)

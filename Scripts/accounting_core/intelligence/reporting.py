"""Complete Financial Intelligence Reporting & Deterministic Charts Engine (`reporting.py`).

Generates:
1. Unified all-10-features structured JSON report (`generate_full_intelligence_report`).
2. Derived human-readable Excel report workbook (`export_intelligence_excel_report`)
   using native OpenPyXL tables and OpenXML charts (`PieChart`, `BarChart`, `LineChart`)
   — NEVER mutating canonical individual account workbooks or Master workbooks!
3. Self-contained 100% offline HTML report (`export_intelligence_html_report`) with
   deterministic pure-Python inline SVG vector charts (zero external JS/CSS/CDNs,
   exact Decimal labels, actual vs forecast badges, strict currency isolation, and
   transaction ID drill-down references).
"""

from __future__ import annotations

import html
import math
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

from ..excel_engine import atomic_save_workbook, set_text_cell
from ..paths import atomic_write_json, atomic_write_text
from .anomalies import detect_anomalies
from .budgeting import forecast_financial_position, recommend_budgets
from .dataset import IntelligenceDataset
from .debt_goals import analyze_debts, analyze_savings_goals
from .inflation import analyze_personal_inflation
from .spending import analyze_spending, forecast_spending
from .subscriptions import analyze_subscriptions
from .travel_analysis import analyze_travel_expenditure

_PALETTE = [
    "#1D4ED8", "#047857", "#B45309", "#7C3AED", "#BE123C",
    "#0E7490", "#4D7C0F", "#C2410C", "#4338CA", "#0F766E",
]

_HDR_FILL = PatternFill("solid", fgColor="1E3A5F")
_HDR_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_SUB_FILL = PatternFill("solid", fgColor="EBF2FA")
_TITLE_FONT = Font(name="Calibri", size=13, bold=True, color="102A43")
_BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="102A43")


def generate_full_intelligence_report(
    dataset: IntelligenceDataset,
    *,
    income_cycle: Optional[str] = None,
    year: Optional[int] = None,
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
    account_id: Optional[str] = None,
    currency: Optional[str] = None,
    country: Optional[str] = None,
    horizon_cycles: int = 6,
    horizon_days: Optional[int] = None,
    delayed_income_days: int = 0,
    unexpected_expenditure: Optional[Dict[str, Decimal | str]] = None,
    unexpected_expenditure_date: Optional[date | str] = None,
    inflation_shock_pct: Optional[Decimal | str] = None,
    scenario_country: Optional[str] = None,
    max_drilldown_refs: Optional[int] = 500,
    interval: str = "month",
    forecast_days_override: Optional[int] = None,
    trip_id: Optional[str] = None,
    comparison_currency: Optional[str] = None,
    baseline_cycle: Optional[str] = None,
    comparison_cycle: Optional[str] = None,
    baseline_start: Optional[date] = None,
    baseline_end: Optional[date] = None,
    comparison_start: Optional[date] = None,
    comparison_end: Optional[date] = None,
    baseline_year: Optional[int] = None,
    comparison_year: Optional[int] = None,
    anomaly_mode: str = "point_in_time",
    duplicate_window_hours: int = 48,
    max_alerts: Optional[int] = 10_000,
    counterparty: Optional[str] = None,
    approaching_days: int = 7,
    include_closed: bool = True,
    max_obligations: Optional[int] = None,
) -> Dict[str, Any]:
    """Run all 10 financial intelligence features once on a shared read-only canonical snapshot."""
    spending = analyze_spending(
        dataset,
        income_cycle=income_cycle,
        year=year,
        start_date=start_date,
        end_date=end_date,
        account_id=account_id,
        currency=currency,
        country=country,
        max_drilldown_refs=max_drilldown_refs,
        interval=interval,
    )
    subscriptions = analyze_subscriptions(dataset, currency=currency, account_id=account_id)
    # Currency-wide forecasts & budgets must never drop subscriptions billed to other accounts
    subs_for_currency_models = (
        analyze_subscriptions(dataset, currency=currency) if account_id is not None else subscriptions
    )
    spending_forecast = forecast_spending(
        dataset,
        subscription_report=subs_for_currency_models,
        currency=currency,
        target_cycle=income_cycle,
        forecast_days_override=forecast_days_override,
    )
    has_custom_infl_period = any(
        x is not None
        for x in (
            baseline_cycle,
            comparison_cycle,
            baseline_start,
            baseline_end,
            comparison_start,
            comparison_end,
            baseline_year,
            comparison_year,
        )
    )
    inflation = analyze_personal_inflation(
        dataset,
        country=country,
        currency=currency,
        baseline_cycle=baseline_cycle,
        comparison_cycle=comparison_cycle,
        baseline_start=baseline_start,
        baseline_end=baseline_end,
        comparison_start=comparison_start,
        comparison_end=comparison_end,
        baseline_year=baseline_year,
        comparison_year=comparison_year,
        subscription_report=None if has_custom_infl_period else subs_for_currency_models,
        max_detail_items=max_drilldown_refs,
    )
    inflation_for_downstream = (
        analyze_personal_inflation(
            dataset,
            country=country,
            currency=currency,
            subscription_report=subs_for_currency_models,
            max_detail_items=max_drilldown_refs,
        )
        if has_custom_infl_period
        else inflation
    )
    eff_max_obs = max_obligations if max_obligations is not None else max_drilldown_refs
    debts = analyze_debts(
        dataset,
        currency=currency,
        counterparty=counterparty,
        approaching_days=approaching_days,
        include_closed=include_closed,
        max_obligations=eff_max_obs,
    )
    budgets = recommend_budgets(
        dataset,
        subscription_report=subs_for_currency_models,
        inflation_report=inflation_for_downstream,
        debt_report=None if (counterparty is not None or not include_closed) else debts,
        currency=currency,
        country=country,
        target_cycle=income_cycle,
    )
    anomalies = detect_anomalies(
        dataset,
        subscription_report=subscriptions,
        inflation_report=inflation_for_downstream,
        currency=currency,
        account_id=account_id,
        country=country,
        evaluation_mode=anomaly_mode,
        duplicate_window_hours=duplicate_window_hours,
        max_alerts=max_alerts,
    )
    travel = analyze_travel_expenditure(
        dataset,
        country=country,
        currency=currency,
        account_id=account_id,
        income_cycle=income_cycle,
        year=year,
        start_date=start_date,
        end_date=end_date,
        trip_id=trip_id,
        comparison_currency=comparison_currency,
        max_drilldown_refs=max_drilldown_refs,
        inflation_report=inflation_for_downstream,
    )
    sf_for_fin = (
        None if (income_cycle is not None or forecast_days_override is not None) else spending_forecast
    )
    tr_for_fin = (
        None
        if any(x is not None for x in (account_id, country, income_cycle, year, start_date, end_date, trip_id))
        else travel
    )
    fin_forecast = forecast_financial_position(
        dataset,
        spending_forecast_report=sf_for_fin,
        subscription_report=subs_for_currency_models,
        inflation_report=inflation_for_downstream,
        debt_report=None if (counterparty is not None or not include_closed) else debts,
        travel_report=tr_for_fin,
        currency=currency,
        country=country,
        horizon_cycles=horizon_cycles,
        horizon_days=horizon_days,
        delayed_income_days=delayed_income_days,
        unexpected_expenditure=unexpected_expenditure,
        unexpected_expenditure_date=unexpected_expenditure_date,
        inflation_shock_pct=inflation_shock_pct,
        scenario_country=scenario_country,
        consolidation_currency=comparison_currency,
    )
    goals = analyze_savings_goals(
        dataset,
        inflation_report=inflation_for_downstream,
        budget_report=None if income_cycle is not None else budgets,
        financial_forecast_report=fin_forecast,
        currency=currency,
        country=country,
        horizon_cycles=horizon_cycles,
        horizon_days=horizon_days,
    )

    return {
        "ok": len(dataset.scan_errors) == 0,
        "report_type": "money_and_accounting_financial_intelligence",
        "as_of_date": dataset.as_of_date.isoformat(),
        "canonical_start_date": (
            dataset.canonical_start_date.isoformat() if dataset.canonical_start_date is not None else None
        ),
        "canonical_authority": "individual_account_excel_workbooks_read_only",
        "offline_ai_free": True,
        "scan_errors": list(dataset.scan_errors),
        "historical_transactions_excluded": len(dataset.historical_entries),
        "canonical_transactions_analyzed": len(dataset.canonical_entries),
        "features": {
            "1_spending_analysis": spending,
            "2_spending_forecasts": spending_forecast,
            "3_subscription_intelligence": subscriptions,
            "4_personal_inflation": inflation,
            "5_budget_recommendations": budgets,
            "6_anomaly_detection": anomalies,
            "7_travel_expenditure_analysis": travel,
            "8_financial_forecasting": fin_forecast,
            "9_debt_intelligence": debts,
            "10_savings_goals": goals,
        },
    }


# =============================================================================
# Deterministic Offline SVG Vector Chart Generators (Zero External Dependencies)
# =============================================================================


def _to_float_safe(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    return float(Decimal(str(val)))


def render_svg_bar_chart(
    title: str,
    labels: Sequence[str],
    values: Sequence[str],
    *,
    currency: str,
    width: int = 700,
    bar_color: str = "#1D4ED8",
    max_bars: int = 30,
    keep_tail: bool = False,
) -> str:
    if not labels:
        return f"<p><em>{html.escape(title)}: no data available.</em></p>"
    total_bars = len(labels)
    disp_title = title
    if max_bars > 0 and total_bars > max_bars:
        if keep_tail:
            labels = labels[-max_bars:]
            values = values[-max_bars:]
            disp_title = f"{title} (latest {max_bars} of {total_bars})"
        else:
            labels = labels[:max_bars]
            values = values[:max_bars]
            disp_title = f"{title} (top {max_bars} of {total_bars})"
    nums = [_to_float_safe(v) for v in values]
    max_v = max(max((abs(x) for x in nums), default=1.0), 1.0)
    row_h = 28
    top_pad = 36
    left_pad = 175
    right_pad = 110
    plot_w = max(120, width - left_pad - right_pad)
    height = top_pad + len(labels) * row_h + 16
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" '
        f'viewBox="0 0 {width} {height}" role="img" aria-label="{html.escape(disp_title)}">',
        f'<rect width="{width}" height="{height}" fill="#ffffff" stroke="#d9e2ec" rx="6"/>',
        f'<text x="14" y="23" font-family="Segoe UI, Arial, sans-serif" font-size="13" font-weight="700" fill="#102a43">{html.escape(disp_title)}</text>',
    ]
    for i, (lbl, raw_v, num) in enumerate(zip(labels, values, nums)):
        y = top_pad + i * row_h
        bw = max(0.0, (abs(num) / max_v) * plot_w)
        col = _PALETTE[i % len(_PALETTE)] if bar_color == "palette" else bar_color
        short_lbl = lbl if len(lbl) <= 24 else lbl[:21] + "..."
        parts.append(
            f'<text x="{left_pad - 8}" y="{y + 15}" text-anchor="end" font-family="Segoe UI, Arial, sans-serif" font-size="11" fill="#334e68">{html.escape(short_lbl)}</text>'
        )
        parts.append(f'<rect x="{left_pad}" y="{y + 3}" width="{bw:.1f}" height="18" fill="{col}" rx="3"/>')
        parts.append(
            f'<text x="{left_pad + bw + 6:.1f}" y="{y + 15}" font-family="Segoe UI, Arial, sans-serif" font-size="11" fill="#102a43">{html.escape(str(raw_v))} {html.escape(currency)}</text>'
        )
    parts.append("</svg>")
    return "\n".join(parts)


def render_svg_pie_chart(
    title: str,
    labels: Sequence[str],
    values: Sequence[str],
    *,
    currency: str,
    width: int = 700,
) -> str:
    pairs = [(l, v, _to_float_safe(v)) for l, v in zip(labels, values) if _to_float_safe(v) > 0]
    if not pairs:
        return f"<p><em>{html.escape(title)}: no positive spending data available.</em></p>"
    total = sum(p[2] for p in pairs)
    cx, cy, r = 135.0, 140.0, 92.0
    height = max(255, 55 + len(pairs) * 22)
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" '
        f'viewBox="0 0 {width} {height}" role="img" aria-label="{html.escape(title)}">',
        f'<rect width="{width}" height="{height}" fill="#ffffff" stroke="#d9e2ec" rx="6"/>',
        f'<text x="14" y="24" font-family="Segoe UI, Arial, sans-serif" font-size="13" font-weight="700" fill="#102a43">{html.escape(title)}</text>',
    ]
    angle = -math.pi / 2
    for i, (lbl, raw_v, num) in enumerate(pairs):
        frac = num / total
        col = _PALETTE[i % len(_PALETTE)]
        if len(pairs) == 1:
            parts.append(f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="{col}"/>')
        else:
            sweep = frac * 2 * math.pi
            x1 = cx + r * math.cos(angle)
            y1 = cy + r * math.sin(angle)
            angle += sweep
            x2 = cx + r * math.cos(angle)
            y2 = cy + r * math.sin(angle)
            large = 1 if sweep > math.pi else 0
            parts.append(
                f'<path d="M {cx:.2f} {cy:.2f} L {x1:.2f} {y1:.2f} A {r:.2f} {r:.2f} 0 {large} 1 {x2:.2f} {y2:.2f} Z" fill="{col}" stroke="#ffffff" stroke-width="1"/>'
            )
        ly = 48 + i * 21
        pct_s = f"{frac * 100:.1f}%"
        parts.append(f'<rect x="265" y="{ly - 10}" width="12" height="12" fill="{col}" rx="2"/>')
        parts.append(
            f'<text x="284" y="{ly}" font-family="Segoe UI, Arial, sans-serif" font-size="11" fill="#102a43">'
            f'{html.escape(lbl)}: {html.escape(str(raw_v))} {html.escape(currency)} ({pct_s})</text>'
        )
    parts.append("</svg>")
    return "\n".join(parts)


def render_svg_line_chart(
    title: str,
    x_labels: Sequence[str],
    series: Sequence[Tuple[str, Sequence[Optional[str]], str, bool]],
    *,
    currency: str,
    width: int = 720,
    height: int = 270,
    transition_index: Optional[int] = None,
    transition_label: Optional[str] = None,
    show_zero_line: bool = False,
) -> str:
    """Render deterministic multi-series line chart (`(name, values, color, dashed)`)."""
    all_nums = [_to_float_safe(v) for _, vals, _, _ in series for v in vals if v is not None]
    if not x_labels or not all_nums:
        return f"<p><em>{html.escape(title)}: no data available.</em></p>"
    min_v = min(min(all_nums), 0.0)
    max_v = max(max(all_nums), 1.0)
    if max_v == min_v:
        max_v = min_v + 1.0

    left_pad, right_pad, top_pad, bot_pad = 72, 24, 48, 42
    plot_w = width - left_pad - right_pad
    plot_h = height - top_pad - bot_pad
    n = len(x_labels)

    def _xy(idx: int, val: float) -> Tuple[float, float]:
        x = left_pad + (plot_w * idx / max(1, n - 1))
        y = top_pad + plot_h * (1.0 - (val - min_v) / (max_v - min_v))
        return x, y

    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" '
        f'viewBox="0 0 {width} {height}" role="img" aria-label="{html.escape(title)}">',
        f'<rect width="{width}" height="{height}" fill="#ffffff" stroke="#d9e2ec" rx="6"/>',
        f'<text x="14" y="22" font-family="Segoe UI, Arial, sans-serif" font-size="13" font-weight="700" fill="#102a43">{html.escape(title)}</text>',
    ]
    # Legend row
    lx = 14
    for s_name, _, s_col, dashed in series:
        dash = ' stroke-dasharray="5,3"' if dashed else ""
        parts.append(f'<line x1="{lx}" y1="36" x2="{lx + 18}" y2="36" stroke="{s_col}" stroke-width="2.5"{dash}/>')
        parts.append(f'<text x="{lx + 23}" y="40" font-family="Segoe UI, Arial, sans-serif" font-size="10" fill="#334e68">{html.escape(s_name)}</text>')
        lx += max(95, len(s_name) * 6 + 38)

    # Zero baseline & grid
    for frac in (0.0, 0.5, 1.0):
        gv = min_v + (max_v - min_v) * frac
        _, gy = _xy(0, gv)
        parts.append(f'<line x1="{left_pad}" y1="{gy:.1f}" x2="{left_pad + plot_w}" y2="{gy:.1f}" stroke="#e2e8f0" stroke-width="1"/>')
        parts.append(f'<text x="{left_pad - 6}" y="{gy + 4:.1f}" text-anchor="end" font-family="Segoe UI, Arial, sans-serif" font-size="10" fill="#486581">{gv:.0f}</text>')
    if show_zero_line or (min_v < 0 < max_v):
        _, zy = _xy(0, 0.0)
        parts.append(f'<line x1="{left_pad}" y1="{zy:.1f}" x2="{left_pad + plot_w}" y2="{zy:.1f}" stroke="#b91c1c" stroke-width="1.3" stroke-dasharray="4,3"/>')
        if show_zero_line:
            parts.append(f'<text x="{left_pad + plot_w - 4}" y="{zy - 3:.1f}" text-anchor="end" font-family="Segoe UI, Arial, sans-serif" font-size="9.5" font-weight="600" fill="#b91c1c">0.00 Zero Reference</text>')

    # Draw series
    for _, vals, s_col, dashed in series:
        pts: List[str] = []
        dash = ' stroke-dasharray="6,4"' if dashed else ""
        for idx, raw_v in enumerate(vals):
            if raw_v is None:
                if len(pts) >= 2:
                    parts.append(f'<polyline fill="none" stroke="{s_col}" stroke-width="2.2"{dash} points="{" ".join(pts)}"/>')
                pts = []
                continue
            x, y = _xy(idx, _to_float_safe(raw_v))
            pts.append(f"{x:.1f},{y:.1f}")
        if len(pts) >= 2:
            parts.append(f'<polyline fill="none" stroke="{s_col}" stroke-width="2.2"{dash} points="{" ".join(pts)}"/>')
        elif len(pts) == 1:
            px, py = pts[0].split(",")
            parts.append(f'<circle cx="{px}" cy="{py}" r="3.5" fill="{s_col}"/>')

    # Optional vertical actual-to-forecast transition marker
    if transition_index is not None and 0 <= transition_index < n:
        tx_x, _ = _xy(transition_index, min_v)
        parts.append(
            f'<line x1="{tx_x:.1f}" y1="{top_pad}" x2="{tx_x:.1f}" y2="{top_pad + plot_h}" '
            f'stroke="#475569" stroke-width="1.2" stroke-dasharray="4,3"/>'
        )
        t_lbl = transition_label or f"Transition {x_labels[transition_index]}"
        anchor = "end" if tx_x > left_pad + plot_w * 0.72 else "start"
        lbl_x = tx_x - 4 if anchor == "end" else tx_x + 4
        parts.append(
            f'<text x="{lbl_x:.1f}" y="{top_pad + 12}" text-anchor="{anchor}" '
            f'font-family="Segoe UI, Arial, sans-serif" font-size="9.5" fill="#334e68">{html.escape(t_lbl)}</text>'
        )

    # First & last X labels
    parts.append(f'<text x="{left_pad}" y="{height - 12}" font-family="Segoe UI, Arial, sans-serif" font-size="10" fill="#486581">{html.escape(str(x_labels[0]))}</text>')
    if n > 1:
        parts.append(f'<text x="{left_pad + plot_w}" y="{height - 12}" text-anchor="end" font-family="Segoe UI, Arial, sans-serif" font-size="10" fill="#486581">{html.escape(str(x_labels[-1]))}</text>')
    parts.append("</svg>")
    return "\n".join(parts)


def render_svg_progress_bars(
    title: str,
    rows: Sequence[Tuple[str, str, str, str, str]],
    *,
    currency: str,
    width: int = 700,
) -> str:
    """Render progress bars for budgets or savings goals: `(label, actual/alloc, target/budget, pct_str, color)`."""
    if not rows:
        return f"<p><em>{html.escape(title)}: no items configured.</em></p>"
    row_h = 34
    top_pad = 36
    left_pad = 170
    right_pad = 175
    bar_w = max(120, width - left_pad - right_pad)
    height = top_pad + len(rows) * row_h + 14
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" '
        f'viewBox="0 0 {width} {height}" role="img" aria-label="{html.escape(title)}">',
        f'<rect width="{width}" height="{height}" fill="#ffffff" stroke="#d9e2ec" rx="6"/>',
        f'<text x="14" y="23" font-family="Segoe UI, Arial, sans-serif" font-size="13" font-weight="700" fill="#102a43">{html.escape(title)}</text>',
    ]
    for i, (lbl, cur_v, tgt_v, pct_s, col) in enumerate(rows):
        y = top_pad + i * row_h
        cur_f = _to_float_safe(cur_v)
        raw_tgt_f = _to_float_safe(tgt_v)
        if raw_tgt_f <= 0.0:
            fill_frac = 1.0 if cur_f > 0.0 else 0.0
        else:
            fill_frac = min(1.0, max(0.0, cur_f / raw_tgt_f))
        pct_disp = f"{pct_s}%" if (pct_s is not None and str(pct_s) not in ("", "N/A")) else "N/A"
        short_lbl = lbl if len(lbl) <= 23 else lbl[:20] + "..."
        parts.append(
            f'<text x="{left_pad - 8}" y="{y + 16}" text-anchor="end" font-family="Segoe UI, Arial, sans-serif" font-size="11" fill="#334e68">{html.escape(short_lbl)}</text>'
        )
        parts.append(f'<rect x="{left_pad}" y="{y + 4}" width="{bar_w}" height="18" fill="#e2e8f0" rx="4"/>')
        parts.append(f'<rect x="{left_pad}" y="{y + 4}" width="{bar_w * fill_frac:.1f}" height="18" fill="{col}" rx="4"/>')
        parts.append(
            f'<text x="{left_pad + bar_w + 8}" y="{y + 16}" font-family="Segoe UI, Arial, sans-serif" font-size="10.5" fill="#102a43">'
            f'{html.escape(cur_v)} / {html.escape(tgt_v)} {html.escape(currency)} ({html.escape(pct_disp)})</text>'
        )
    parts.append("</svg>")
    return "\n".join(parts)


def _render_travel_html_section(tr: Dict[str, Any]) -> str:
    """Render Section 7 (Travel Expenditure Analysis) offline HTML tables & SVG charts."""
    out = ["<h2>7. Travel Expenditure Analysis <span class='badge actual'>VERIFIED LOCATION</span></h2>"]
    if tr.get("status", "ok") != "ok":
        out.append(f"<p><strong>Status ({html.escape(str(tr.get('status')))}):</strong> {html.escape(str(tr.get('error') or ''))}</p>")
        return "\n".join(out)

    charts = tr.get("charts") or {}
    countries = tr.get("countries") or {}
    if countries:
        out.append(
            "<h3>Expenditure by Physical Country &amp; Currency</h3>"
            "<table><tr><th>Country</th><th>Currency</th><th>Personal Net Spend</th><th>Gross Outflow</th>"
            "<th>Confirmed Stay Days</th><th>Verified Daily Avg</th><th>Active Days</th>"
            "<th>Spend / Active Day (Unverified Basis)</th><th>Prepaid for Other Trips</th>"
            "<th>Unconfirmed Period Spend</th><th>Tx Count</th></tr>"
        )
        for ct, cdata in sorted(countries.items()):
            ver_days = cdata.get("verified_confirmed_stay_days")
            ver_days_txt = str(ver_days) if ver_days is not None else "Unknown"
            for ccy, b in sorted((cdata.get("currencies") or {}).items()):
                vd_txt = str(b["verified_daily_average_spend"]) if b.get("verified_daily_average_spend") is not None else "Unknown"
                ad_txt = str(b["spend_per_transaction_active_day"]) if b.get("spend_per_transaction_active_day") is not None else "Unknown"
                out.append(
                    f"<tr><td>{html.escape(ct)}</td><td>{html.escape(ccy)}</td>"
                    f"<td>{html.escape(str(b['personal_net_spend']))}</td><td>{html.escape(str(b['gross_outflow']))}</td>"
                    f"<td>{html.escape(ver_days_txt)}</td><td>{html.escape(vd_txt)}</td>"
                    f"<td>{int(b.get('active_spending_days') or 0)}</td><td>{html.escape(ad_txt)}</td>"
                    f"<td>{html.escape(str(b.get('prepaid_for_other_trips_spend', '0.00')))}</td>"
                    f"<td>{html.escape(str(b.get('unconfirmed_period_personal_net_spend', '0.00')))}</td>"
                    f"<td>{int(b.get('tx_count') or 0)}</td></tr>"
                )
        out.append("</table>")

    for ccy, ch in sorted((charts.get("country_comparison_by_currency") or {}).items()):
        out.append(render_svg_bar_chart(ch["title"], ch["countries"], ch["personal_net_values"], currency=ccy, bar_color="palette"))

    # Confirmed Trips & Cumulative Trip Expenditure
    trips = tr.get("trips") or []
    if trips:
        out.append(
            "<h3>Confirmed Travel Periods / Trips</h3>"
            "<table><tr><th>Trip ID</th><th>Trip</th><th>Country</th><th>Window</th><th>Status</th>"
            "<th>Confirmed Days</th><th>Currency</th><th>In-Trip Net</th><th>Prepaid Attributed</th>"
            "<th>Total Attributed</th><th>Verified Daily Avg</th><th>Spend / Active Day</th><th>Source</th></tr>"
        )
        trip_cap = 100
        for t in trips[:trip_cap]:
            ccy_items = sorted((t.get("currencies") or {}).items())
            if not ccy_items:
                out.append(
                    f"<tr><td>{html.escape(str(t['trip_id']))}</td><td>{html.escape(str(t['name']))}</td>"
                    f"<td>{html.escape(str(t['country']))}</td><td>{html.escape(str(t['start_date']))} to {html.escape(str(t['end_date']))}</td>"
                    f"<td>{html.escape(str(t.get('period_status', '')))}</td><td>{int(t.get('verified_stay_days') or 0)}</td>"
                    f"<td>—</td><td>0.00</td><td>0.00</td><td>0.00</td><td>Unknown</td><td>Unknown</td>"
                    f"<td>{html.escape(str(t.get('boundary_source', '')))}</td></tr>"
                )
            for ccy, b in ccy_items:
                vd_txt = str(b["verified_daily_average_spend"]) if b.get("verified_daily_average_spend") is not None else "Unknown"
                ad_txt = str(b["spend_per_transaction_active_day"]) if b.get("spend_per_transaction_active_day") is not None else "Unknown"
                out.append(
                    f"<tr><td>{html.escape(str(t['trip_id']))}</td><td>{html.escape(str(t['name']))}</td>"
                    f"<td>{html.escape(str(t['country']))}</td><td>{html.escape(str(t['start_date']))} to {html.escape(str(t['end_date']))}</td>"
                    f"<td>{html.escape(str(t.get('period_status', '')))}</td><td>{int(t.get('verified_stay_days') or 0)}</td>"
                    f"<td>{html.escape(ccy)}</td><td>{html.escape(str(b['in_trip_personal_net_spend']))}</td>"
                    f"<td>{html.escape(str(b['prepaid_attributed_spend']))}</td><td>{html.escape(str(b['total_attributed_trip_spend']))}</td>"
                    f"<td>{html.escape(vd_txt)}</td><td>{html.escape(ad_txt)}</td>"
                    f"<td>{html.escape(str(t.get('boundary_source', '')))}</td></tr>"
                )
        out.append("</table>")
        if len(trips) > trip_cap:
            out.append(f"<p><em>Truncated: showing {trip_cap} of {len(trips)} confirmed trips (complete totals preserved in JSON).</em></p>")

    cum_trips = charts.get("cumulative_trip_expenditure") or {}
    rendered_cum = 0
    for ccy, tmap in sorted(cum_trips.items()):
        for _tid, ch in sorted(tmap.items()):
            if rendered_cum >= 8:
                break
            c_dates, c_vals = ch["dates"], ch["cumulative_values"]
            if len(c_dates) > 365:
                c_dates, c_vals = c_dates[-365:], c_vals[-365:]
            out.append(render_svg_line_chart(ch["title"], c_dates, [("Cumulative In-Trip", c_vals, "#1D4ED8", False)], currency=ccy))
            rendered_cum += 1

    fut_pre = tr.get("future_trips_with_prepaid_expenses") or []
    if fut_pre:
        out.append(
            "<h3>Future Scheduled Trips with Verified Prepaid Expenses <span class='badge advisory'>0 VERIFIED STAY DAYS</span></h3>"
            "<table><tr><th>Trip ID</th><th>Trip</th><th>Country</th><th>Scheduled Dates</th><th>Currency</th><th>Prepaid Attributed</th></tr>"
        )
        for fp in fut_pre[:50]:
            for ccy, b in sorted((fp.get("currencies") or {}).items()):
                out.append(
                    f"<tr><td>{html.escape(str(fp['trip_id']))}</td><td>{html.escape(str(fp['name']))}</td>"
                    f"<td>{html.escape(str(fp['country']))}</td>"
                    f"<td>{html.escape(str(fp.get('scheduled_start_date', '')))} to {html.escape(str(fp.get('scheduled_end_date') or 'Open'))}</td>"
                    f"<td>{html.escape(ccy)}</td><td>{html.escape(str(b['prepaid_attributed_spend']))}</td></tr>"
                )
        out.append("</table>")

    # Travel Expenditure by Category (approved catalog buckets)
    for ccy, ch in sorted((charts.get("travel_category_by_currency") or {}).items()):
        out.append(render_svg_bar_chart(ch["title"], ch["categories"], ch["values"], currency=ccy, bar_color="palette"))

    # Daily Expenditure Charts & Table
    by_day = tr.get("by_day") or {}
    for ccy, ch in sorted((charts.get("daily_expenditure_by_currency") or {}).items()):
        out.append(render_svg_bar_chart(ch["title"], ch["dates"], ch["personal_net_values"], currency=ccy, keep_tail=True))
    day_ccys = by_day.get("currencies") or {}
    if day_ccys:
        out.append("<h3>Daily Expenditure Table</h3>")
        if by_day.get("truncated"):
            out.append(f"<p><em>Showing latest {by_day.get('displayed_days', 0)} of {by_day.get('total_calendar_days_in_span', 0)} calendar days (summary totals remain complete).</em></p>")
        out.append("<table><tr><th>Currency</th><th>Date</th><th>Personal Net</th><th>Gross Outflow</th><th>Locations Active</th></tr>")
        shown_d, total_d = 0, sum(len(rows) for rows in day_ccys.values())
        for ccy, rows in sorted(day_ccys.items()):
            for r_item in rows[-60:]:
                if shown_d >= 120:
                    break
                locs = ", ".join(r_item.get("locations_active") or [])
                out.append(
                    f"<tr><td>{html.escape(ccy)}</td><td>{html.escape(str(r_item['date']))}</td>"
                    f"<td>{html.escape(str(r_item['personal_net_spend']))}</td><td>{html.escape(str(r_item['gross_outflow']))}</td>"
                    f"<td>{html.escape(locs)}{' (Multi-Country)' if r_item.get('multi_country_day') else ''}</td></tr>"
                )
                shown_d += 1
        out.append("</table>")
        if total_d > shown_d:
            out.append(f"<p><em>HTML daily table capped at {shown_d} of {total_d} displayed active rows (complete totals preserved).</em></p>")

    # Inferred Location Periods (strictly NOT verified travel history)
    inferred = tr.get("inferred_location_periods") or []
    if inferred:
        out.append(
            "<h3>Inferred Location Periods <span class='badge advisory'>INFERRED — NOT VERIFIED TRAVEL HISTORY</span></h3>"
            "<table><tr><th>Period ID</th><th>Country</th><th>Observed Span</th><th>Currency</th><th>Personal Net</th>"
            "<th>Active Days</th><th>Verified Daily Avg</th><th>Spend / Active Day</th></tr>"
        )
        for ip in inferred[:50]:
            for ccy, b in sorted((ip.get("currencies") or {}).items()):
                out.append(
                    f"<tr><td>{html.escape(str(ip['period_id']))}</td><td>{html.escape(str(ip['country']))}</td>"
                    f"<td>{html.escape(str(ip['observed_start_date']))} to {html.escape(str(ip['observed_end_date']))} ({ip['observed_span_days']}d observed)</td>"
                    f"<td>{html.escape(ccy)}</td><td>{html.escape(str(b['personal_net_spend']))}</td>"
                    f"<td>{int(b.get('active_spending_days') or 0)}</td><td>Unknown</td>"
                    f"<td>{html.escape(str(b.get('spend_per_transaction_active_day') or 'Unknown'))}</td></tr>"
                )
        out.append("</table>")

    # Disclosures: Transit, Unknown Location, Ambiguous Overlapping, Unassigned Trip Expenditure
    disc_rows = []
    for lbl, key_name in (
        ("Transit Expenditure", "transit_expenditure"),
        ("Unknown-Location Expenditure", "unknown_location_disclosure"),
        ("Ambiguous Overlapping Trip Expenditure", "ambiguous_trip_expenditure"),
        ("Unassigned Trip Expenditure", "unassigned_trip_expenditure"),
    ):
        sec = tr.get(key_name) or {}
        by_c = sec.get("by_currency") or {}
        if by_c or sec.get("total_count", 0) > 0:
            tot_txt = "; ".join(f"{b['personal_net_spend']} {c} ({b['tx_count']} tx)" for c, b in sorted(by_c.items())) or "0.00"
            trunc_txt = f"showing {sec.get('displayed_count', 0)} of {sec.get('total_count', 0)} refs" + (" [truncated]" if sec.get("truncated") else "")
            disc_rows.append((lbl, tot_txt, trunc_txt))
    if disc_rows:
        out.append("<h3>Unassigned, Ambiguous, Transit &amp; Unknown-Location Disclosures</h3><table><tr><th>Category</th><th>Complete Currency Totals</th><th>Detail References</th></tr>")
        for lbl, tot_txt, trunc_txt in disc_rows:
            out.append(f"<tr><td>{html.escape(lbl)}</td><td>{html.escape(tot_txt)}</td><td>{html.escape(trunc_txt)}</td></tr>")
        out.append("</table>")

    # Optional Validated Currency-Normalized Comparison
    fx_cmp = tr.get("optional_fx_converted_comparison")
    if isinstance(fx_cmp, dict):
        tgt = str(fx_cmp.get("target_currency") or "")
        out.append(
            f"<h3>Optional Validated Currency-Normalized Comparison ({html.escape(tgt)}) <span class='badge est'>OWNER FX RATES</span></h3>"
            "<table><tr><th>Country</th><th>Original Currency Totals</th><th>Converted Net Spend</th>"
            "<th>Converted Verified Daily Avg</th><th>Converted Active-Day Avg</th><th>Missing FX Pairs</th></tr>"
        )
        for row in fx_cmp.get("countries") or []:
            orig_txt = "; ".join(f"{v} {c}" for c, v in sorted((row.get("original_currency_totals") or {}).items()))
            miss_txt = ", ".join(row.get("missing_fx_pairs") or []) or "None"
            out.append(
                f"<tr><td>{html.escape(str(row['country']))}</td><td>{html.escape(orig_txt)}</td>"
                f"<td>{html.escape(str(row['converted_personal_net_spend']) if row.get('converted_personal_net_spend') is not None else 'Unknown')} {html.escape(tgt)}</td>"
                f"<td>{html.escape(str(row['converted_verified_daily_average']) if row.get('converted_verified_daily_average') is not None else 'Unknown')}</td>"
                f"<td>{html.escape(str(row['converted_active_day_average']) if row.get('converted_active_day_average') is not None else 'Unknown')}</td>"
                f"<td>{html.escape(miss_txt)}</td></tr>"
            )
        out.append("</table>")

    tr_notes = list(tr.get("warnings") or []) + list(tr.get("limitations") or [])
    if tr_notes:
        out.append("<ul>" + "".join(f"<li>{html.escape(str(n))}</li>" for n in tr_notes) + "</ul>")
    return "\n".join(out)


# =============================================================================
# Offline HTML Report Exporter
# =============================================================================


def export_intelligence_html_report(report: Dict[str, Any], output_path: Path) -> Path:
    """Write a 100% self-contained offline HTML report with inline SVG vector charts."""
    feats = report["features"]
    sections: List[str] = []

    # 1. Spending Analysis
    sp = feats["1_spending_analysis"]
    sp_html = ["<h2>1. Spending Analysis <span class='badge actual'>ACTUAL</span></h2>"]
    for ccy, cdata in sorted((sp.get("currencies") or {}).items()):
        t = cdata["totals"]
        sp_html.append(
            f"<h3>{html.escape(ccy)} — Net Personal: {t['personal_net_spend']} | Gross Outflow: {t['gross_outflow']} "
            f"| Essential: {t['essential_net_spend']} | Discretionary: {t['discretionary_net_spend']}</h3>"
        )
        ch = (sp.get("charts") or {}).get(ccy, {})
        cb = ch.get("category_breakdown") or {}
        if cb.get("labels"):
            sp_html.append(render_svg_pie_chart(cb["title"], cb["labels"], cb["personal_net_values"], currency=ccy))
        ic = ch.get("income_cycle_comparison") or {}
        if ic.get("labels"):
            sp_html.append(render_svg_bar_chart(ic["title"], ic["labels"], ic["personal_net_values"], currency=ccy, keep_tail=True))
        iv = ch.get("interval_totals") or {}
        if iv.get("labels"):
            sp_html.append(render_svg_bar_chart(iv["title"], iv["labels"], iv["personal_net_values"], currency=ccy, bar_color="#047857", keep_tail=True))
        cs = ch.get("cumulative_spending") or {}
        if cs.get("dates"):
            sp_html.append(
                render_svg_line_chart(
                    cs["title"],
                    cs["dates"],
                    [
                        ("Cumulative Personal Net", cs["personal_net_cumulative"], "#1D4ED8", False),
                        ("Cumulative Gross Outflow", cs["gross_outflow_cumulative"], "#64748B", True),
                    ],
                    currency=ccy,
                )
            )
    sections.append("\n".join(sp_html))

    # 2. Spending Forecasts
    sf = feats["2_spending_forecasts"]
    sf_html = ["<h2>2. Spending Forecasts <span class='badge forecast'>ACTUAL + FORECAST</span></h2>"]
    if sf.get("status") == "target_cycle_not_found" and not (sf.get("currencies") or {}):
        sf_html.append(f"<p>{html.escape(str(sf.get('error', 'Target income cycle not found.')))}</p>")
    for ccy, cdata in sorted((sf.get("currencies") or {}).items()):
        if cdata.get("status") != "ok":
            sf_html.append(f"<p>{html.escape(ccy)}: {html.escape(str(cdata.get('message', 'Insufficient data')))}</p>")
            continue
        pr = cdata["predicted_remaining"]
        ft = cdata["forecast_cycle_total"]
        nf = cdata["next_full_cycle_forecast"]
        ha = cdata["historical_accuracy"]
        dc = cdata.get("data_completeness") or {}
        unc = cdata.get("uncertainty") or {}
        trans_d = cdata.get("actual_to_forecast_transition_date") or cdata["as_of_date"]
        sf_html.append(
            f"<h3>{html.escape(ccy)} — Cycle {html.escape(cdata['target_cycle'])}: Actual to Date {cdata['actual_to_date']} "
            f"| Expected Remaining {pr['expected']} "
            f"(Variable {pr.get('variable_expenses_expected', '0.00')} + Recurring {pr['recurring_subscriptions_included']} + Commitments {pr['known_commitments_included']}) "
            f"| Forecast Total {ft['expected']} "
            f"(Lower Scenario: {ft['lower_bound']} – Higher Scenario: {ft['upper_bound']})</h3>"
        )
        sf_html.append(
            f"<p><strong>Actual-to-Forecast Transition:</strong> {html.escape(trans_d)} &nbsp;|&nbsp; "
            f"<strong>Cycle End Date:</strong> {html.escape(cdata['projected_cycle_end_date'])} "
            f"({html.escape(str(cdata.get('cycle_boundary_status', cdata.get('duration_source', ''))))}) &nbsp;|&nbsp; "
            f"<strong>Elapsed / Remaining:</strong> {cdata['elapsed_days']}d / {cdata['remaining_days']}d &nbsp;|&nbsp; "
            f"<strong>Data Completeness:</strong> {html.escape(str(dc.get('status', 'unknown')))} "
            f"({dc.get('completed_full_cycles_prior', unc.get('completed_cycles_used', 0))} completed prior cycles)</p>"
        )
        sf_html.append(
            f"<p><strong>Next Full Cycle ({html.escape(str(nf.get('estimated_start_date', '')))} – "
            f"{html.escape(str(nf.get('estimated_end_date', '')))}, {nf['estimated_days']}d):</strong> "
            f"Expected {nf['expected']} {html.escape(ccy)} "
            f"(Lower: {nf['lower_bound']}, Higher: {nf['upper_bound']}; "
            f"with commitments: {nf.get('expected_including_commitments', nf['expected'])}) &nbsp;|&nbsp; "
            f"<strong>Historical Accuracy (Out-of-Sample, {ha['cycles_evaluated']} cycles):</strong> "
            f"Model MAE {ha['mae'] or 'N/A'} / MAPE {ha['mape_pct'] or 'N/A'}% vs "
            f"Median Baseline MAE {(ha.get('median_baseline') or {}).get('mae') or 'N/A'} / "
            f"MAPE {(ha.get('median_baseline') or {}).get('mape_pct') or 'N/A'}%</p>"
        )
        ch = ((sf.get("charts") or {}).get(ccy) or {}).get("cumulative_actual_vs_forecast") or {}
        if ch.get("dates"):
            ch_dates = ch["dates"]
            t_idx = ch_dates.index(trans_d) if trans_d in ch_dates else None
            sf_html.append(
                render_svg_line_chart(
                    ch["title"],
                    ch_dates,
                    [
                        ("Actual Spending", ch["actual_series"], "#1D4ED8", False),
                        ("Forecast Expected", ch["forecast_expected_series"], "#047857", True),
                        ("Lower Scenario", ch["forecast_lower_series"], "#64748B", True),
                        ("Higher Scenario", ch["forecast_upper_series"], "#B45309", True),
                    ],
                    currency=ccy,
                    transition_index=t_idx,
                    transition_label=f"As-of {trans_d}",
                )
            )
        up_rec = cdata.get("upcoming_recurring_expenses") or []
        if up_rec:
            sf_html.append("<table><tr><th>Upcoming Recurring Payment</th><th>Expected Date</th><th>Amount</th><th>Cadence</th><th>Rule Basis</th></tr>")
            for item in up_rec[:50]:
                sf_html.append(
                    f"<tr><td>{html.escape(str(item['service']))}</td><td>{html.escape(str(item['expected_date']))}</td>"
                    f"<td>{html.escape(str(item['amount']))} {html.escape(ccy)}</td>"
                    f"<td>{html.escape(str(item.get('cadence') or ''))}</td>"
                    f"<td>{html.escape(str(item.get('rule_kind') or ''))}</td></tr>"
                )
            sf_html.append("</table>")
            if len(up_rec) > 50:
                sf_html.append(f"<p><em>Showing first 50 of {len(up_rec)} recurring occurrences (full list in JSON report).</em></p>")
        up_cm = cdata.get("upcoming_known_commitments") or []
        if up_cm:
            sf_html.append("<table><tr><th>Confirmed Future Expense</th><th>Expected Date</th><th>Amount</th><th>Category</th></tr>")
            for item in up_cm[:50]:
                sf_html.append(
                    f"<tr><td>{html.escape(str(item['name']))}</td><td>{html.escape(str(item['expected_date']))}</td>"
                    f"<td>{html.escape(str(item['amount']))} {html.escape(ccy)}</td>"
                    f"<td>{html.escape(str(item.get('category') or ''))}</td></tr>"
                )
            sf_html.append("</table>")
            if len(up_cm) > 50:
                sf_html.append(f"<p><em>Showing first 50 of {len(up_cm)} commitments (full list in JSON report).</em></p>")
        assump = list(cdata.get("assumptions") or [])
        if unc.get("scenario_note"):
            assump.append(str(unc["scenario_note"]))
        if assump:
            sf_html.append("<ul>" + "".join(f"<li>{html.escape(str(a))}</li>" for a in assump) + "</ul>")
    sections.append("\n".join(sf_html))

    # 3. Subscription Intelligence
    sub = feats["3_subscription_intelligence"]
    sub_html = ["<h2>3. Subscription Intelligence <span class='badge est'>VERIFIED + EQUIVALENT</span></h2>"]
    for w_msg in sub.get("warnings") or []:
        sub_html.append(f"<p><em>Warning: {html.escape(str(w_msg))}</em></p>")
    for ccy, cdata in sorted((sub.get("currencies") or {}).items()):
        t = cdata["totals"]
        sub_html.append(
            f"<h3>{html.escape(ccy)} — Active Personal Monthly Eq: {t.get('active_personal_monthly_equivalent', t['personal_monthly_equivalent'])} "
            f"(Annual: {t.get('active_personal_annual_equivalent', t['personal_annual_equivalent'])}) | "
            f"Potentially Lapsed (Missing Renewal) Monthly Eq: {t.get('missing_renewal_personal_monthly_equivalent', '0.00')} | "
            f"Historical Actual Personal Spend: {t.get('historical_personal_net_spend', '0.00')} | "
            f"Outstanding Shared Reimbursements: {t['outstanding_shared_reimbursements']}</h3>"
        )
        ch = ((sub.get("charts") or {}).get(ccy) or {}).get("recurring_subscription_costs") or {}
        if ch.get("labels"):
            sub_html.append(render_svg_bar_chart(ch["title"], ch["labels"], ch["personal_monthly_values"], currency=f"{ccy}/mo", bar_color="palette"))
        subs_rows = cdata.get("subscriptions") or []
        if subs_rows:
            sub_html.append(
                "<table><tr><th>Service</th><th>Plan</th><th>Account</th><th>Cadence</th>"
                "<th>Latest Gross</th><th>Personal/Cycle</th><th>Personal Mo Eq</th>"
                "<th>Personal Yr Eq</th><th>Next Renewal</th><th>Shared Owed</th><th>Status</th></tr>"
            )
            for s in subs_rows[:100]:
                plan_lbl = s.get("verified_plan") or (f"{s['inferred_plan']} (inferred)" if s.get("inferred_plan") else "Unknown")
                sub_html.append(
                    f"<tr><td>{html.escape(str(s['service']))}</td>"
                    f"<td>{html.escape(str(plan_lbl))}</td>"
                    f"<td>{html.escape(str(s['account_display']))}</td>"
                    f"<td>{html.escape(str(s['cadence']))} ({html.escape(str(s.get('detection_confidence', s.get('cadence_confidence', ''))))})</td>"
                    f"<td>{html.escape(str(s['latest_amount']))}</td>"
                    f"<td>{html.escape(str(s['personal_net_cost_per_cycle']))}</td>"
                    f"<td>{html.escape(str(s['personal_monthly_equivalent'] if s['personal_monthly_equivalent'] is not None else 'N/A'))}</td>"
                    f"<td>{html.escape(str(s['personal_annual_equivalent'] if s['personal_annual_equivalent'] is not None else 'N/A'))}</td>"
                    f"<td>{html.escape(str(s['expected_next_renewal_date'] or 'Unknown'))}</td>"
                    f"<td>{html.escape(str(s['outstanding_reimbursements']))}</td>"
                    f"<td>{html.escape(str(s['status']))}</td></tr>"
                )
            sub_html.append("</table>")
            if len(subs_rows) > 100:
                sub_html.append(f"<p><em>Showing first 100 of {len(subs_rows)} subscriptions (full registry in JSON report).</em></p>")

        alert_blocks: List[Tuple[str, List[str]]] = [
            (
                "Upcoming Expected Renewals",
                [
                    f"{u['service']}: {u['expected_next_renewal_date']} (in {u['days_until_renewal']}d, personal {u['expected_personal_amount']} / gross {u['expected_gross_amount']} {ccy})"
                    for u in (cdata.get("upcoming_renewals") or [])[:50]
                ],
            ),
            (
                "Price &amp; Shared Contribution Changes",
                [
                    f"{p['service']} ({p['previous_date']} → {p['latest_date']}): {p['previous_amount']} → {p['latest_amount']} {ccy} ({p['attribution']})"
                    for p in (cdata.get("price_changes") or [])[:50]
                ]
                + [
                    f"{sc['service']} ({sc['previous_date']} → {sc['latest_date']}): personal share {sc['previous_personal_amount']} → {sc['latest_personal_amount']} {ccy} (shared contribution change)"
                    for sc in (cdata.get("shared_contribution_changes") or [])[:50]
                ],
            ),
            (
                "Missing Expected Renewals",
                [
                    f"{m['service']}: expected {m['expected_next_renewal_date']} ({m['days_past_expected']}d past, last {m['last_amount']} {ccy})"
                    for m in (cdata.get("missing_expected_renewals") or [])[:50]
                ],
            ),
            (
                "Unexpected / Duplicate Charges",
                [
                    f"{u['service']} on {u['charge_date']} ({u['amount']} {ccy}, Tx {u['transaction_id']}): {u['reason']}"
                    for u in (cdata.get("unexpected_charges") or [])[:50]
                ],
            ),
            (
                "Possible Overlaps (Owner Review Required)",
                [
                    f"{', '.join(o.get('services') or [])} [{o.get('overlap_classification', o.get('overlap_type', ''))}]: {o.get('note', '')}"
                    for o in (cdata.get("possible_overlaps") or [])[:50]
                ],
            ),
            (
                "Outstanding Shared Contributions",
                [
                    f"{o['service']}: owed to owner {o['outstanding_reimbursements']} {ccy}, owner owes {o['outstanding_payables']} {ccy}"
                    for o in (cdata.get("outstanding_shared_contributions") or [])[:50]
                ],
            ),
        ]
        for lbl, items_txt in alert_blocks:
            if items_txt:
                sub_html.append(f"<p><strong>{lbl}:</strong></p><ul>" + "".join(f"<li>{html.escape(x)}</li>" for x in items_txt) + "</ul>")
    sections.append("\n".join(sub_html))

    # 4. Personal Inflation
    inf = feats["4_personal_inflation"]
    inf_html = ["<h2>4. Personal Inflation &amp; Purchasing Power <span class='badge actual'>VERIFIED BASKET</span></h2>"]
    if inf.get("warnings"):
        inf_html.append("<ul>" + "".join(f"<li>{html.escape(str(w))}</li>" for w in inf["warnings"]) + "</ul>")
    for mkt_lbl, mdata in sorted((inf.get("markets") or {}).items()):
        fb = mdata["fixed_basket"]
        cov = mdata["coverage"]
        attr = mdata.get("attribution_summary") or {}
        exp_sum = mdata.get("actual_expenditure_summary") or {}
        ccy = mdata["currency"]
        inf_html.append(
            f"<h3>{html.escape(mkt_lbl)} ({html.escape(str(mdata.get('baseline_period') or ''))} → "
            f"{html.escape(str(mdata.get('comparison_period') or ''))}) — "
            f"Basket: {html.escape(str(fb['baseline_cost']))} → {html.escape(str(fb['current_cost']))} {html.escape(ccy)} "
            f"(Inflation: {html.escape(str(fb['personal_inflation_pct'] or 'N/A'))}%, "
            f"Purchasing Power: {html.escape(str(fb['purchasing_power_change_pct'] or 'N/A'))}%, "
            f"Coverage: {html.escape(str(cov['status']))} {html.escape(str(cov['spend_coverage_pct']))}% of spend, "
            f"{cov['matched_items']}/{cov['total_baseline_items']} items)</h3>"
        )
        inf_html.append(
            f"<p><em>{html.escape(str(fb.get('basket_scope_note') or ''))}</em> "
            f"Baseline spend: <strong>{html.escape(str(cov.get('total_relevant_baseline_expenditure', fb['baseline_cost'])))} {html.escape(ccy)}</strong> | "
            f"Matched: <strong>{html.escape(str(cov.get('matched_baseline_expenditure', fb['baseline_cost'])))} {html.escape(ccy)}</strong> | "
            f"Excluded missing metadata: <strong>{html.escape(str(cov.get('excluded_missing_metadata_expenditure', '0.00')))} {html.escape(ccy)}</strong> | "
            f"Quotes share: <strong>{html.escape(str(cov.get('quote_share_of_matched_basket_pct', '0.00')))}%</strong> | "
            f"Stale observations: <strong>{cov.get('stale_observation_count', 0)}</strong> | "
            f"Exact/Inferred/Equivalent: <strong>{cov.get('exact_match_items', 0)}/{cov.get('inferred_match_items', 0)}/{cov.get('equivalent_match_items', 0)}</strong></p>"
        )
        if attr:
            inf_html.append(
                f"<p>Actual matched spend change ({html.escape(str(attr.get('actual_matched_spend_change', '0.00')))} {html.escape(ccy)}): "
                f"Price {html.escape(str(attr.get('pure_price_effect', '0.00')))} + "
                f"Quantity {html.escape(str(attr.get('consumption_quantity_effect', '0.00')))} + "
                f"Interaction {html.escape(str(attr.get('price_quantity_interaction_effect', '0.00')))} "
                f"(Reconciled: {attr.get('expenditure_decomposition_reconciled', True)}). "
                f"Bank fees: {html.escape(str(exp_sum.get('baseline_bank_fees', '0.00')))} → {html.escape(str(exp_sum.get('comparison_bank_fees', '0.00')))} {html.escape(ccy)}.</p>"
            )
        ch = ((inf.get("charts") or {}).get(mkt_lbl) or {}).get("comparable_basket_comparison") or {}
        if ch.get("basket_costs"):
            inf_html.append(render_svg_bar_chart(ch["title"], ch["periods"], ch["basket_costs"], currency=ccy, bar_color="#B45309", keep_tail=True))
        timeline = mdata.get("basket_timeline") or []
        if timeline:
            if len(timeline) > 30:
                inf_html.append(f"<p><em>Showing latest 30 of {len(timeline)} timeline periods (full series in JSON report).</em></p>")
            inf_html.append(
                "<table><tr><th>Period</th><th>Basket Cost</th><th>Index (Base=100)</th>"
                "<th>Fresh Items</th><th>Carried-Forward</th><th>Max Carried-Forward Age (d)</th><th>Freshness</th></tr>"
            )
            for pt in timeline[-30:]:
                inf_html.append(
                    f"<tr><td>{html.escape(str(pt['period']))}</td>"
                    f"<td>{html.escape(str(pt['basket_cost']))} {html.escape(ccy)}</td>"
                    f"<td>{html.escape(str(pt.get('index_base_100') or 'N/A'))}</td>"
                    f"<td>{pt.get('fresh_items_observed', 0)}/{pt.get('total_basket_items', 0)}</td>"
                    f"<td>{pt.get('carried_forward_items', 0)}</td>"
                    f"<td>{pt.get('max_carried_forward_age_days', 0)}</td>"
                    f"<td>{html.escape(str(pt.get('freshness_status', 'fresh_verified')))}</td></tr>"
                )
            inf_html.append("</table>")
        if mdata.get("by_category"):
            inf_html.append(
                "<table><tr><th>Category</th><th>Baseline</th><th>Current</th><th>Change</th>"
                "<th>Inflation %</th><th>Purchasing Power %</th><th>Category Coverage %</th></tr>"
            )
            for c in mdata["by_category"]:
                inf_html.append(
                    f"<tr><td>{html.escape(str(c['category']))}</td>"
                    f"<td>{html.escape(str(c['baseline_cost']))}</td>"
                    f"<td>{html.escape(str(c['current_cost']))}</td>"
                    f"<td>{html.escape(str(c['monetary_change']))}</td>"
                    f"<td>{html.escape(str(c['inflation_pct'] if c.get('inflation_pct') is not None else 'N/A'))}</td>"
                    f"<td>{html.escape(str(c.get('purchasing_power_change_pct') if c.get('purchasing_power_change_pct') is not None else 'N/A'))}</td>"
                    f"<td>{html.escape(str(c.get('category_spend_coverage_pct', 'N/A')))}%</td></tr>"
                )
            inf_html.append("</table>")
        if mdata.get("shrinkflation_alerts"):
            inf_html.append(
                "<p><strong>Possible Shrinkflation Alerts (observed package-size reduction, not confirmed manufacturer-wide change):</strong></p>"
                "<table><tr><th>Product</th><th>Package Size</th><th>Size Change %</th><th>Unit Price</th><th>Unit Price %</th><th>References</th></tr>"
            )
            for sf in mdata["shrinkflation_alerts"][:50]:
                cur_ref = sf.get("current_tx_id") or sf.get("current_quote_id") or "N/A"
                inf_html.append(
                    f"<tr><td>{html.escape(str(sf['display_name']))}</td>"
                    f"<td>{html.escape(str(sf['baseline_package_qty']))} → {html.escape(str(sf['current_package_qty']))} {html.escape(str(sf['base_unit']))}</td>"
                    f"<td>{html.escape(str(sf['size_change_pct']))}%</td>"
                    f"<td>{html.escape(str(sf['baseline_unit_price']))} → {html.escape(str(sf['current_unit_price']))}</td>"
                    f"<td>{html.escape(str(sf['unit_price_increase_pct']))}%</td>"
                    f"<td>Tx {html.escape(str(sf['baseline_tx_id']))} → {html.escape(str(cur_ref))}</td></tr>"
                )
            inf_html.append("</table>")
            if len(mdata["shrinkflation_alerts"]) > 50:
                inf_html.append(f"<p><em>Showing first 50 of {len(mdata['shrinkflation_alerts'])} shrinkflation alerts.</em></p>")
    if inf.get("geographic_price_differences"):
        inf_html.append("<h3>Cross-Country Price Comparisons (Native Currencies Separate)</h3><table><tr><th>Product</th><th>Unit</th><th>Native Prices</th><th>Disclosed FX Comparison</th></tr>")
        for geo in inf["geographic_price_differences"][:50]:
            nat_txt = "; ".join(f"{e['country']}: {e['latest_unit_price']} {e['currency']} ({e['observed_date']})" for e in geo["native_currency_prices"])
            conv = geo.get("optional_converted_comparison")
            conv_txt = (
                "; ".join(f"{e['country']}: {e['converted_unit_price']} {e['target_currency']} (FX {e['fx_rate_used']} @ {e['fx_as_of']})" for e in conv["entries"])
                if conv
                else "Not converted (no verified dated FX rate)"
            )
            inf_html.append(
                f"<tr><td>{html.escape(str(geo['display_name']))}</td><td>{html.escape(str(geo['base_unit']))}</td>"
                f"<td>{html.escape(nat_txt)}</td><td>{html.escape(conv_txt)}</td></tr>"
            )
        inf_html.append("</table>")
    if inf.get("goal_repricing_impacts"):
        inf_html.append(
            "<h3>Savings Goal Repricing Impacts (Advisory — Owner Approval Required)</h3>"
            "<table><tr><th>Goal</th><th>Currency</th><th>Original Target</th><th>Revised Target</th>"
            "<th>Difference</th><th>Allocated</th><th>Remaining (Rev)</th><th>Cycles (Orig → Rev)</th>"
            "<th>Required Contrib to Keep Timeline</th><th>Source</th></tr>"
        )
        for gi in inf["goal_repricing_impacts"][:50]:
            cyc_txt = f"{gi['cycles_needed_original'] if gi['cycles_needed_original'] is not None else 'N/A'} → {gi['cycles_needed_revised'] if gi['cycles_needed_revised'] is not None else 'N/A'}"
            inf_html.append(
                f"<tr><td>{html.escape(str(gi['name']))}</td><td>{html.escape(str(gi['currency']))}</td>"
                f"<td>{html.escape(str(gi['original_target']))}</td><td>{html.escape(str(gi['revised_target']))}</td>"
                f"<td>{html.escape(str(gi['price_difference']))} ({html.escape(str(gi.get('price_difference_pct') or 'N/A'))}%)</td>"
                f"<td>{html.escape(str(gi['allocated_savings']))}</td><td>{html.escape(str(gi.get('remaining_amount_revised') or 'N/A'))}</td>"
                f"<td>{html.escape(cyc_txt)}</td>"
                f"<td>{html.escape(str(gi.get('contribution_required_to_maintain_timeline') or 'N/A'))}</td>"
                f"<td>{html.escape(str(gi['repricing_source']))}</td></tr>"
            )
        inf_html.append("</table>")
    sections.append("\n".join(inf_html))

    # 5. Budget Recommendations
    bud = feats["5_budget_recommendations"]
    bud_html = ["<h2>5. Budget Recommendations <span class='badge advisory'>ADVISORY ONLY</span></h2>"]
    if bud.get("status") == "target_cycle_not_found" and not (bud.get("currencies") or {}):
        bud_html.append(f"<p>{html.escape(str(bud.get('error', 'Target income cycle not found.')))}</p>")
    for ccy, cdata in sorted((bud.get("currencies") or {}).items()):
        if cdata.get("status") != "ok":
            bud_html.append(f"<p>{html.escape(ccy)}: {html.escape(str(cdata.get('message', 'Insufficient data')))}</p>")
            continue
        fnd = cdata.get("funding") or {}
        als = cdata.get("allocation_summary") or {}
        tot = cdata.get("totals") or {}
        cb = cdata.get("cycle_boundaries") or {}
        dc = cdata.get("data_completeness") or {}
        if fnd.get("funding_status") == "unknown":
            badge_cls, badge_lbl = "advisory", "FUNDING UNKNOWN"
        elif fnd.get("funding_is_projected"):
            badge_cls, badge_lbl = "forecast", "PROJECTED FUNDING"
        else:
            badge_cls, badge_lbl = "actual", "ACTUAL FUNDING"
        bud_html.append(
            f"<h3>{html.escape(ccy)} — Cycle {html.escape(cdata['target_cycle'])} "
            f"({html.escape(str(cb.get('start_date', '')))} to {html.escape(str(cb.get('end_date', '')))}, "
            f"{cdata['income_cycle_days']}d, {html.escape(str(cb.get('boundary_status', '')))}) "
            f"<span class='badge {badge_cls}'>{badge_lbl}</span></h3>"
        )
        bud_html.append(
            "<table><tr><th>Funding &amp; Allocation Metric</th><th>Amount</th><th>Notes / Status</th></tr>"
            f"<tr><td>Actual Verified Cycle Income</td><td>{html.escape(str(fnd.get('actual_verified_cycle_income', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Regular: {html.escape(str(fnd.get('actual_regular_allowance_received', '0.00')))} | Additional: {html.escape(str(fnd.get('actual_additional_income_received', '0.00')))} | Gifts (sep): {html.escape(str(fnd.get('actual_monetary_gifts_received', '0.00')))}</td></tr>"
            f"<tr><td>Projected / Available Cycle Funding</td><td>{html.escape(str(fnd.get('available_funding_for_budget') or 'Unknown'))} {html.escape(ccy)}</td>"
            f"<td>Basis: {html.escape(str(fnd.get('funding_basis', 'unknown')))} | Pending Allowance: {html.escape(str(fnd.get('expected_regular_allowance_pending') or 'None'))}</td></tr>"
            f"<tr><td>Existing Unallocated Funds (Separate Reserve)</td><td>{html.escape(str(fnd.get('existing_unallocated_funds') if fnd.get('existing_unallocated_funds') is not None else 'Unknown'))} {html.escape(ccy)}</td>"
            f"<td>Held Funds Excl: {html.escape(str(fnd.get('held_third_party_funds_excluded', '0.00')))} | Earmarked Savings: {html.escape(str(fnd.get('existing_savings_allocations_earmarked', '0.00')))}</td></tr>"
            f"<tr><td>Essential Expenditure Need / Feasible</td><td>{html.escape(str(als.get('unconstrained_essential_need', '0.00')))} / {html.escape(str(als.get('feasible_essential_allocation', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Essential Deficit: {html.escape(str(als.get('essential_deficit', '0.00')))}</td></tr>"
            f"<tr><td>Debt Due in Cycle / Feasible</td><td>{html.escape(str(als.get('unconstrained_debt_due', '0.00')))} / {html.escape(str(als.get('feasible_debt_allocation', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Unpaid Due: {html.escape(str(cdata.get('debt_repayments_due_in_cycle', '0.00')))}</td></tr>"
            f"<tr><td>Planned Savings / Recommended</td><td>{html.escape(str(als.get('unconstrained_savings_planned', '0.00')))} / {html.escape(str(als.get('feasible_savings_allocation', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Unfunded Savings: {html.escape(str(als.get('unfunded_savings_shortfall', '0.00')))}</td></tr>"
            f"<tr><td>Discretionary Desired / Feasible</td><td>{html.escape(str(als.get('unconstrained_discretionary_need', '0.00')))} / {html.escape(str(als.get('feasible_discretionary_allocation', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Unfunded Difference: {html.escape(str(als.get('unfunded_discretionary_shortfall', '0.00')))}</td></tr>"
            f"<tr><td>Total Shortfall / Unallocated Cycle Funds</td><td>{html.escape(str(als.get('total_unfunded_shortfall', '0.00')))} / {html.escape(str(als.get('unallocated_cycle_funds') if als.get('unallocated_cycle_funds') is not None else 'Unknown'))} {html.escape(ccy)}</td>"
            f"<td>Status: {html.escape(str(als.get('funding_status', 'unknown')))} | Completeness: {html.escape(str(dc.get('status', 'unknown')))} ({dc.get('prior_completed_full_cycles', 0)} prior cycles)</td></tr>"
            f"<tr><td>Effective Budget vs Actual &amp; Upcoming</td><td>{html.escape(str(tot.get('total_effective_budget', '0.00')))} vs {html.escape(str(tot.get('total_actual_spend', '0.00')))} + {html.escape(str(tot.get('total_upcoming_commitments', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Net Balance: {html.escape(str(tot.get('aggregate_net_budget_balance', '0.00')))} | Sum Category Overspent: {html.escape(str(tot.get('sum_category_overspent', tot.get('total_overspent', '0.00'))))}</td></tr>"
            "</table>"
        )
        if cdata.get("tradeoff_note"):
            bud_html.append(f"<p><strong>Trade-off &amp; Funding Note:</strong> {html.escape(str(cdata['tradeoff_note']))}</p>")
        if als.get("alternatives"):
            bud_html.append("<p><strong>Alternatives:</strong> " + " | ".join(html.escape(a) for a in als["alternatives"]) + "</p>")
        if als.get("decisions_requiring_owner_approval"):
            bud_html.append("<p><strong>Owner Approval Required:</strong> " + " | ".join(html.escape(d) for d in als["decisions_requiring_owner_approval"]) + "</p>")
        ch = ((bud.get("charts") or {}).get(ccy) or {}).get("budget_progress") or {}
        rows = []
        for cat in cdata["categories"]:
            col = "#BE123C" if cat["status"] in ("overspent", "projected_overspend") else ("#B45309" if cat["status"] == "near_limit" else "#047857")
            rows.append((cat["category"], cat["actual_spend"], cat["effective_budget"], cat["utilization_pct"] if cat["utilization_pct"] is not None else "N/A", col))
        if rows:
            bud_html.append(render_svg_progress_bars(ch.get("title", f"Budget Progress ({ccy})"), rows, currency=ccy))
            bud_html.append(
                "<table><tr><th>Category</th><th>Tier</th><th>Baseline</th><th>Recommended</th><th>Approved</th>"
                "<th>Effective (Source)</th><th>Actual</th><th>Upcoming</th><th>Remaining</th>"
                "<th>Uncommitted</th><th>Overspent</th><th>Util %</th><th>Status</th><th>Rationale</th></tr>"
            )
            for cat in cdata["categories"][:100]:
                bud_html.append(
                    f"<tr><td>{html.escape(cat['category'])}</td><td>{html.escape(cat['priority_tier'])}</td>"
                    f"<td>{html.escape(str(cat.get('historical_baseline_spend') or 'N/A'))}</td>"
                    f"<td>{html.escape(cat['recommended_budget'])}</td>"
                    f"<td>{html.escape(str(cat['owner_approved_budget']) if cat.get('has_owner_approved_budget') else 'None')}</td>"
                    f"<td>{html.escape(cat['effective_budget'])} ({html.escape(str(cat.get('effective_budget_source', 'recommended')))})</td>"
                    f"<td>{html.escape(cat['actual_spend'])}</td>"
                    f"<td>{html.escape(str(cat.get('upcoming_commitments', '0.00')))}</td>"
                    f"<td>{html.escape(cat['remaining_budget'])}</td>"
                    f"<td>{html.escape(str(cat.get('uncommitted_remaining', cat['remaining_budget'])))}</td>"
                    f"<td>{html.escape(cat['overspent_amount'])}</td>"
                    f"<td>{html.escape(str(cat['utilization_pct']) + '%' if cat['utilization_pct'] is not None else 'N/A')}</td>"
                    f"<td>{html.escape(cat['status'])}</td>"
                    f"<td>{html.escape(str(cat.get('rationale', '')))}</td></tr>"
                )
            bud_html.append("</table>")
    sections.append("\n".join(bud_html))

    # 6. Anomaly Detection
    an = feats["6_anomaly_detection"]
    an_sum = an.get("summary") or {}
    an_sev = an_sum.get("by_severity") or {}
    an_rule = an_sum.get("by_rule") or {}
    an_rev = an_sum.get("by_review_category") or {}
    an_mode = str(an.get("evaluation_mode") or "point_in_time")
    sev_str = ", ".join(f"{k}: {v}" for k, v in sorted(an_sev.items())) or "none"
    rule_str = ", ".join(f"{k}: {v}" for k, v in sorted(an_rule.items())) or "none"
    an_html = [
        f"<h2>6. Financial Anomaly Detection <span class='badge advisory'>REVIEW ALERTS ({html.escape(an_mode)})</span></h2>",
        f"<p><em>{html.escape(an['disclaimer'])}</em></p>",
        (
            f"<p>Total anomalies: <strong>{an_sum.get('total_alerts', 0)}</strong> | "
            f"Unresolved for review: <strong>{an_sum.get('unresolved_alerts', an_sum.get('total_alerts', 0))}</strong> | "
            f"Confirmed legitimate: <strong>{an_rev.get('confirmed_legitimate', 0)}</strong> | "
            f"False positive: <strong>{an_rev.get('false_positive', 0)}</strong> | "
            f"Confirmed issue: <strong>{an_rev.get('confirmed_issue', 0)}</strong></p>"
        ),
        f"<p><strong>Severity breakdown:</strong> {html.escape(sev_str)} &nbsp;|&nbsp; <strong>Rule breakdown:</strong> {html.escape(rule_str)}</p>",
    ]
    if an_rule:
        an_html.append(
            render_svg_bar_chart(
                "Anomalies by Detection Rule (Review Candidates)",
                list(sorted(an_rule.keys())),
                [str(an_rule[k]) for k in sorted(an_rule.keys())],
                currency="alerts",
                bar_color="palette",
            )
        )
    if an_sum.get("alerts_truncated"):
        an_html.append(
            f"<p><strong>Report display cap:</strong> Showing {an_sum.get('alerts_returned', 0)} of "
            f"{an_sum.get('total_alerts', 0)} total unique alerts (exact summary counts preserved).</p>"
        )
    an_cov = an_sum.get("detection_coverage") or {}
    if an_cov:
        ex_cov = an_cov.get("exact_evidence_detection") or {}
        mw_cov = an_cov.get("merchant_window_heuristic") or {}
        an_html.append(
            f"<p><strong>Detection coverage:</strong> Exact evidence = "
            f"{'unbounded' if not ex_cov.get('bounded') else 'bounded'} "
            f"({html.escape(str(ex_cov.get('unique_bank_references_tracked', 0)))} bank refs, "
            f"{html.escape(str(ex_cov.get('unique_receipt_numbers_tracked', 0)))} receipts, "
            f"{html.escape(str(ex_cov.get('unique_evidence_hashes_tracked', 0)))} hashes) &nbsp;|&nbsp; "
            f"Merchant baseline heuristic = bounded {html.escape(str(mw_cov.get('max_active_windows_per_scope', 4096)))}/scope "
            f"(evictions: {html.escape(str(mw_cov.get('evicted_merchant_windows', 0)))}, "
            f"returning evicted txs: {html.escape(str(mw_cov.get('evicted_merchant_returns', 0)))})</p>"
        )
    if an.get("alerts"):
        an_alerts = an["alerts"]
        html_alert_cap = 100
        an_html.append(
            "<table><tr><th>ID</th><th>Severity</th><th>Rule</th><th>Tx / Ref</th><th>Date</th>"
            "<th>Amount</th><th>Review Status</th><th>Evidence</th><th>Explanation</th></tr>"
        )
        for a in an_alerts[:html_alert_cap]:
            ev = a.get("evidence_ref") or {}
            ev_txt = str(ev.get("html_proof_rel") or ev.get("workbook_rel") or "aggregate")
            an_html.append(
                f"<tr><td>{html.escape(a['alert_id'])}</td><td>{html.escape(a['severity'])}</td>"
                f"<td>{html.escape(a['rule'])}</td><td>{html.escape(a['transaction_id'])}</td>"
                f"<td>{html.escape(a['local_date'])}</td><td>{html.escape(a['amount'])} {html.escape(a['currency'])}</td>"
                f"<td>{html.escape(str(a.get('review_status', 'pending_review')))}</td>"
                f"<td>{html.escape(ev_txt)}</td>"
                f"<td>{html.escape(a['explanation'])}</td></tr>"
            )
        an_html.append("</table>")
        if len(an_alerts) > html_alert_cap:
            an_html.append(
                f"<p><em>HTML preview truncated to first {html_alert_cap} of {len(an_alerts)} returned alerts "
                f"({an_sum.get('total_alerts', len(an_alerts))} total unique alerts).</em></p>"
            )
    an_notes = list(an.get("warnings") or []) + list(an.get("limitations") or [])
    if an_notes:
        an_html.append("<ul>" + "".join(f"<li>{html.escape(str(n))}</li>" for n in an_notes) + "</ul>")
    sections.append("\n".join(an_html))

    # 7. Travel Expenditure Analysis
    sections.append(_render_travel_html_section(feats["7_travel_expenditure_analysis"]))

    # 8. Financial Forecasting & Runway
    sections.append(_render_financial_forecast_html_section(feats["8_financial_forecasting"]))

    # 9. Debt Intelligence & Settlement History
    sections.append(_render_debt_html_section(feats["9_debt_intelligence"]))

    # 10. Savings Goals
    sections.append(_render_savings_goals_html_section(feats["10_savings_goals"]))

    cutoff_str = report.get("canonical_start_date")
    hist_label = f"Historical Excluded (&lt;{html.escape(str(cutoff_str))}):" if cutoff_str else "Historical Excluded:"
    doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<title>Money and Accounting — Financial Intelligence Report ({html.escape(report['as_of_date'])})</title>
<style>
  body {{ font-family: "Segoe UI", Arial, sans-serif; max-width: 960px; margin: 24px auto; padding: 0 18px; color: #102a43; background: #f8fafc; }}
  h1 {{ border-bottom: 2px solid #1e3a5f; padding-bottom: 8px; }}
  h2 {{ margin-top: 28px; color: #1e3a5f; }}
  h3 {{ font-size: 14px; color: #334e68; }}
  .meta {{ background: #e2e8f0; padding: 10px 14px; border-radius: 6px; font-size: 13px; }}
  .badge {{ display: inline-block; padding: 2px 8px; border-radius: 4px; font-size: 11px; vertical-align: middle; margin-left: 8px; color: #fff; }}
  .actual {{ background: #047857; }} .forecast {{ background: #1d4ed8; }} .est {{ background: #7c3aed; }} .advisory {{ background: #b45309; }}
  svg {{ display: block; margin: 12px 0; max-width: 100%; height: auto; }}
  table {{ border-collapse: collapse; width: 100%; background: #fff; font-size: 12px; margin: 10px 0; }}
  th, td {{ border: 1px solid #cbd5e1; padding: 6px 8px; text-align: left; }}
  th {{ background: #1e3a5f; color: #fff; }}
</style>
</head>
<body>
<h1>Money and Accounting — Financial Intelligence Report</h1>
<div class="meta">
  <strong>As-of Date:</strong> {html.escape(report['as_of_date'])} &nbsp;|&nbsp;
  <strong>Canonical Transactions Analyzed:</strong> {report['canonical_transactions_analyzed']} &nbsp;|&nbsp;
  <strong>{hist_label}</strong> {report['historical_transactions_excluded']} &nbsp;|&nbsp;
  <strong>Source:</strong> Read-only canonical Excel workbooks (100% offline, zero AI required)
</div>
{''.join(sections)}
</body>
</html>
"""
    atomic_write_text(output_path, doc)
    return output_path


# =============================================================================
# Derived Native OpenPyXL Report Workbook with Native Charts
# =============================================================================


def _fmt_unknown(val: Any, suffix: str = "") -> str:
    if val is None or val == "":
        return "Unknown"
    return f"{val}{suffix}"


def _render_financial_forecast_html_section(ff: Dict[str, Any]) -> str:
    """Render Feature 8 (Financial Forecasting & Cash Runway) HTML + SVG with full JSON/Excel parity."""
    parts = [
        "<h2>8. Financial Forecasting &amp; Cash Runway <span class='badge forecast'>PROJECTION</span></h2>",
        f"<p><em>{html.escape(str(ff.get('estimate_disclaimer') or 'Deterministic estimate, not a guarantee.'))}</em></p>",
    ]
    if ff.get("warnings"):
        parts.append("<ul>" + "".join(f"<li>{html.escape(str(w))}</li>" for w in ff["warnings"]) + "</ul>")

    for ccy, cdata in sorted((ff.get("currencies") or {}).items()):
        sp = cdata.get("starting_position") or {}
        assump = cdata.get("assumptions") or {}
        if cdata.get("status") != "ok":
            parts.append(
                f"<h3>{html.escape(ccy)} — Starting Position <span class='badge advisory'>UNKNOWN BALANCE</span></h3>"
                "<table><tr><th>Metric</th><th>Value</th></tr>"
                f"<tr><td>Total Active Cash</td><td>{html.escape(_fmt_unknown(sp.get('total_active_cash_balance'), f' {ccy}'))}</td></tr>"
                f"<tr><td>Held Funds Excluded</td><td>{html.escape(str(sp.get('held_funds_for_others_excluded', '0.00')))} {html.escape(ccy)}</td></tr>"
                f"<tr><td>Starting Spendable Cash</td><td>{html.escape(_fmt_unknown(sp.get('starting_spendable_balance'), f' {ccy}'))}</td></tr>"
                f"<tr><td>Unallocated Spendable Liquidity</td><td>{html.escape(_fmt_unknown(sp.get('unallocated_spendable_liquidity'), f' {ccy}'))}</td></tr>"
                f"<tr><td>Expected Net Cash Flow Over Horizon</td><td>{html.escape(_fmt_unknown(cdata.get('expected_net_cashflow_over_horizon'), f' {ccy}'))}</td></tr></table>"
            )
            if assump.get("uncertainty_notes"):
                parts.append("<ul>" + "".join(f"<li>{html.escape(str(n))}</li>" for n in assump["uncertainty_notes"]) + "</ul>")
            continue

        rs = cdata.get("runway_summary") or {}
        exp = (cdata.get("scenarios") or {}).get("expected") or {}
        dc = cdata.get("data_completeness") or {}
        ig = cdata.get("inflation_and_geography") or {}
        parts.append(
            f"<h3>{html.escape(ccy)} — Starting Spendable: {html.escape(_fmt_unknown(sp.get('starting_spendable_balance')))} | "
            f"Unallocated: {html.escape(_fmt_unknown(sp.get('unallocated_spendable_liquidity')))} | "
            f"Runway (No New Income): {html.escape(_fmt_unknown(rs.get('runway_days_without_additional_income'), ' days'))} | "
            f"End Unallocated (Expected): {html.escape(_fmt_unknown(exp.get('final_projected_balance')))}</h3>"
        )
        # 1. Starting Position Breakdown (Total Cash vs Available Cash)
        unk_txt = ", ".join(a["display_name"] for a in (sp.get("unknown_balance_accounts") or ())) or "None"
        parts.append(
            "<table><tr><th>Starting Financial Position (ACTUAL)</th><th>Amount</th><th>Notes</th></tr>"
            f"<tr><td>Total Verified Active Cash</td><td>{html.escape(_fmt_unknown(sp.get('total_active_cash_balance'), f' {ccy}'))}</td>"
            f"<td>Physical Cash: {html.escape(_fmt_unknown(sp.get('physical_cash_balance')))} | Bank/E-Wallet: {html.escape(_fmt_unknown(sp.get('bank_and_ewallet_balance')))}</td></tr>"
            f"<tr><td>Held Funds for Others (Excluded)</td><td>{html.escape(str(sp.get('held_funds_for_others_excluded', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Advances Held: {html.escape(str(sp.get('held_advances_for_others', '0.00')))} | Received Deposits: {html.escape(str(sp.get('received_refundable_deposits', '0.00')))}</td></tr>"
            f"<tr><td>Starting Spendable Cash</td><td>{html.escape(_fmt_unknown(sp.get('starting_spendable_balance'), f' {ccy}'))}</td><td>Total Verified Cash minus Held Funds</td></tr>"
            f"<tr><td>Existing Earmarked Savings</td><td>{html.escape(str(sp.get('allocated_savings_earmarked', '0.00')))} {html.escape(ccy)}</td><td>Reserved for active savings goals</td></tr>"
            f"<tr><td>Unallocated Spendable Liquidity</td><td>{html.escape(_fmt_unknown(sp.get('unallocated_spendable_liquidity'), f' {ccy}'))}</td><td>Freely available starting cash for runway</td></tr>"
            f"<tr><td>Receivables &amp; Deposits Paid (Not Yet Cash)</td><td>{html.escape(str(sp.get('outstanding_receivables_total', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Refundable Deposits Paid: {html.escape(str(sp.get('refundable_deposits_paid_to_others', '0.00')))} | Other Receivables: {html.escape(str(sp.get('outstanding_receivables_non_deposit', '0.00')))}</td></tr>"
            f"<tr><td>Outstanding Payables</td><td>{html.escape(str(sp.get('outstanding_payables_total', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Overdue: {html.escape(str(sp.get('overdue_payables_total', '0.00')))} | Dated: {html.escape(str(sp.get('dated_upcoming_payables_total', '0.00')))} | Undated: {html.escape(str(sp.get('undated_payables_total', '0.00')))}</td></tr>"
            f"<tr><td>Unknown-Balance Active Accounts</td><td>{len(sp.get('unknown_balance_accounts') or ())}</td><td>{html.escape(unk_txt)}</td></tr></table>"
        )
        # 2. Cash Runway & Shortfall Summary
        parts.append(
            "<table><tr><th>Cash Runway &amp; Shortfall Metric</th><th>Value</th><th>Basis / Detail</th></tr>"
            f"<tr><td>Runway Without Additional Income</td><td>{html.escape(_fmt_unknown(rs.get('runway_days_without_additional_income'), ' days'))}</td><td>{html.escape(str(rs.get('runway_basis_without_additional_income') or ''))}</td></tr>"
            f"<tr><td>Runway With Expected Income</td><td>{html.escape(str(rs.get('runway_with_expected_income') or 'Unknown'))}</td><td>{html.escape(str(exp.get('horizon_statement') or ''))}</td></tr>"
            f"<tr><td>First Projected Shortfall Date</td><td>{html.escape(str(rs.get('first_shortfall_date_expected') or 'None within horizon'))}</td>"
            f"<td>Days until shortfall: {html.escape(str(rs.get('days_until_first_shortfall_expected') if rs.get('days_until_first_shortfall_expected') is not None else 'N/A'))} | Max Shortfall: {html.escape(str(rs.get('max_funding_shortfall_expected', '0.00')))} {html.escape(ccy)}</td></tr>"
            f"<tr><td>Lowest Projected Balance</td><td>{html.escape(str(rs.get('lowest_projected_balance_expected', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>On {html.escape(str(rs.get('lowest_projected_balance_date_expected') or ''))} | Intraday Low: {html.escape(str(exp.get('intraday_lowest_balance', '0.00')))} ({html.escape(str(exp.get('intraday_ordering_assumption') or ''))})</td></tr>"
            f"<tr><td>Projected Savings Contribution Capacity</td><td>{html.escape(str(rs.get('projected_savings_contribution_capacity', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Advisory Allocated: {html.escape(str(exp.get('total_advisory_savings_allocated', '0.00')))} {html.escape(ccy)}</td></tr>"
            f"<tr><td>Horizon-End Projected Balances</td><td>Unalloc: {html.escape(str(rs.get('ending_unallocated_balance_expected', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Spendable: {html.escape(str(rs.get('ending_spendable_cash_expected', '0.00')))} | Earmarked Savings: {html.escape(str(rs.get('ending_earmarked_savings_expected', '0.00')))}</td></tr></table>"
        )
        # 3. Three-scenario balance chart WITH explicit 0.00 zero-balance reference line
        ch = ((ff.get("charts") or {}).get(ccy) or {}).get("balance_projection_runway") or {}
        if ch.get("dates"):
            parts.append(
                render_svg_line_chart(
                    ch["title"], ch["dates"],
                    [
                        ("Expected", ch["expected_balances"], "#1D4ED8", False),
                        ("Lower Spending", ch["lower_spending_balances"], "#047857", True),
                        ("Higher Spending", ch["higher_spending_balances"], "#BE123C", True),
                    ],
                    currency=ccy, show_zero_line=True,
                )
            )
        # 4. Expected Income & Expenditure Timeline
        proj_rows = exp.get("projection") or []
        if proj_rows:
            parts.append(
                "<table><tr><th>Cycle</th><th>Window</th><th>Start</th><th>Income</th><th>Spending</th><th>Oblig Out/In</th>"
                "<th>Commitments</th><th>Shock</th><th>Advisory Savings</th><th>End Unalloc</th><th>Spendable</th><th>Earmarked</th><th>Cycle Low</th><th>Shortfall</th></tr>"
            )
            for pt in proj_rows[:60]:
                parts.append(
                    f"<tr><td>{html.escape(str(pt['label']))}</td><td>{html.escape(str(pt.get('start_date', pt['date'])))}..{html.escape(str(pt['date']))}</td>"
                    f"<td>{html.escape(str(pt['starting_balance']))}</td><td>{html.escape(str(pt['expected_income']))}</td>"
                    f"<td>{html.escape(str(pt['expected_spending']))}</td><td>{html.escape(str(pt['scheduled_obligation_outflows']))} / {html.escape(str(pt['scheduled_obligation_inflows']))}</td>"
                    f"<td>{html.escape(str(pt['known_commitments']))}</td><td>{html.escape(str(pt['unexpected_shock']))}</td>"
                    f"<td>{html.escape(str(pt['planned_savings_contribution']))}</td><td>{html.escape(str(pt['ending_balance']))}</td>"
                    f"<td>{html.escape(str(pt.get('projected_spendable_cash', pt['ending_balance'])))}</td><td>{html.escape(str(pt.get('projected_earmarked_savings', '0.00')))}</td>"
                    f"<td>{html.escape(str(pt.get('lowest_balance_in_cycle', pt['ending_balance'])))}</td><td>{html.escape(str(pt['shortfall']))}</td></tr>"
                )
            parts.append("</table>")
            if len(proj_rows) > 60:
                parts.append(f"<p><em>Showing first 60 of {len(proj_rows)} cycle timeline rows (complete projection in JSON report).</em></p>")
        # 5. Delayed-Income, Unexpected-Expenditure & What-If Scenario Comparisons
        wi = cdata.get("what_if_scenarios") or {}
        if wi:
            parts.append(
                "<table><tr><th>What-If / Stress Scenario</th><th>End Unallocated</th><th>Lowest Balance</th><th>Lowest Date</th>"
                "<th>First Shortfall</th><th>Max Shortfall</th><th>Status</th></tr>"
            )
            for wi_k, wi_v in wi.items():
                parts.append(
                    f"<tr><td>{html.escape(wi_k)}</td><td>{html.escape(str(wi_v.get('final_projected_balance', '')))} {html.escape(ccy)}</td>"
                    f"<td>{html.escape(str(wi_v.get('lowest_projected_balance', '')))}</td><td>{html.escape(str(wi_v.get('lowest_projected_balance_date', '')))}</td>"
                    f"<td>{html.escape(str(wi_v.get('shortfall_date') or 'None'))}</td><td>{html.escape(str(wi_v.get('max_shortfall_amount', '0.00')))}</td>"
                    f"<td>{html.escape(str(wi_v.get('shortfall_status', '')))}</td></tr>"
                )
            parts.append("</table>")
        # 6. Upcoming Commitments & Cash-Flow Events (bounded)
        up_evs = cdata.get("upcoming_events") or []
        if up_evs:
            parts.append("<table><tr><th>Date</th><th>Event</th><th>Classification</th><th>Cash Flow</th><th>Personal Net</th><th>Source</th></tr>")
            for ev in up_evs[:60]:
                parts.append(
                    f"<tr><td>{html.escape(str(ev['date']))}</td><td>{html.escape(str(ev['name']))}</td><td>{html.escape(str(ev['classification']))}</td>"
                    f"<td>{html.escape(str(ev['amount']))} {html.escape(ccy)}</td><td>{html.escape(str(ev['personal_amount']) if ev.get('personal_amount') is not None else '')}</td>"
                    f"<td>{html.escape(str(ev['source']))}</td></tr>"
                )
            parts.append("</table>")
            if len(up_evs) > 60 or cdata.get("upcoming_events_truncated"):
                parts.append(f"<p><em>Showing first {min(60, len(up_evs))} of {cdata.get('upcoming_events_total_count', len(up_evs))} scheduled cash-flow events.</em></p>")
        # 7. Savings Allocation Projections (Advisory)
        sg_proj = exp.get("savings_goal_projections") or []
        if sg_proj:
            parts.append("<table><tr><th>Savings Goal (Advisory)</th><th>Priority</th><th>Starting</th><th>Projected Added</th><th>Deferred</th><th>Ending Alloc</th><th>Remaining Target</th></tr>")
            for g in sg_proj:
                parts.append(
                    f"<tr><td>{html.escape(str(g['name']))}</td><td>{g['priority']}</td><td>{html.escape(str(g['starting_allocation']))}</td>"
                    f"<td>{html.escape(str(g['projected_contributions']))}</td><td>{html.escape(str(g['deferred_contributions']))}</td>"
                    f"<td>{html.escape(str(g['projected_ending_allocation']))}</td><td>{html.escape(str(g['remaining_target_at_horizon_end']))}</td></tr>"
                )
            parts.append("</table>")
        # 8. Assumptions, Inflation/Geography, Backtest & Warnings
        bt = cdata.get("historical_backtest") or {}
        parts.append(
            f"<p><strong>Assumptions &amp; Completeness:</strong> Income: {html.escape(_fmt_unknown(assump.get('expected_income_per_cycle'), f' {ccy}'))} ({html.escape(str(assump.get('income_source') or ''))}) | "
            f"Spending: {html.escape(str(assump.get('spending_history_status') or ''))} | Completed Prior Cycles: {dc.get('completed_prior_full_cycles', 0)} | "
            f"Observed Inflation (context only): {html.escape(_fmt_unknown(ig.get('observed_historical_inflation_pct'), '%'))} | "
            f"Owner Future Inflation: {html.escape(_fmt_unknown(ig.get('owner_future_inflation_assumption_pct'), '%'))} | "
            f"Out-of-Sample Backtest ({bt.get('cycles_evaluated', 0)} cycles) MAE: {html.escape(_fmt_unknown(bt.get('balance_mae'), f' {ccy}'))}</p>"
        )
        if assump.get("uncertainty_notes"):
            parts.append("<ul>" + "".join(f"<li>{html.escape(str(n))}</li>" for n in assump["uncertainty_notes"]) + "</ul>")

    cons = ff.get("optional_consolidated_view")
    if isinstance(cons, dict):
        parts.append(
            f"<h3>Optional Consolidated FX View ({html.escape(str(cons.get('target_currency', '')))}) <span class='badge advisory'>HYPOTHETICAL</span></h3>"
            f"<p><em>{html.escape(str(cons.get('disclaimer') or ''))}</em></p>"
            f"<p>Starting Unallocated: {html.escape(_fmt_unknown(cons.get('consolidated_starting_unallocated')))} | "
            f"Expected Ending: {html.escape(_fmt_unknown(cons.get('consolidated_expected_ending_unallocated')))} | "
            f"Transfer Fee Assumption: {html.escape(str(cons.get('transfer_fee_pct_assumption', '0')))}%</p>"
        )
    return "\n".join(parts)


def _num_or_none(val: Any) -> Optional[float]:
    if val is None or val == "":
        return None
    return float(Decimal(str(val)))


def _write_financial_forecast_excel_sheet(ws_ff, ff: Dict[str, Any]) -> None:
    """Populate derived Excel sheet `8 Financial Forecast` with exact JSON/HTML parity & native LineChart."""
    r = 1
    set_text_cell(ws_ff, r, 1, "Financial Forecasting & Cash Runway — Deterministic Estimates (Currency Isolated)").font = _TITLE_FONT
    r += 1
    set_text_cell(ws_ff, r, 1, str(ff.get("estimate_disclaimer") or ""))
    r += 2

    for ccy, cdata in sorted((ff.get("currencies") or {}).items()):
        sp = cdata.get("starting_position") or {}
        assump = cdata.get("assumptions") or {}
        # 1. Starting Position Breakdown (unknown numeric cells left blank None!)
        set_text_cell(ws_ff, r, 1, f"Starting Financial Position ({ccy}) — ACTUAL").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_ff, r, ["Metric", "Amount", "Notes"])
        r += 1
        sp_rows = [
            ("Total Verified Active Cash", _num_or_none(sp.get("total_active_cash_balance")), "Active accounts with verified balance"),
            ("Physical Cash Balance", _num_or_none(sp.get("physical_cash_balance")), "Physical Cash accounts"),
            ("Bank & E-Wallet Balance", _num_or_none(sp.get("bank_and_ewallet_balance")), "Non-cash active accounts"),
            ("Held Advances for Others (Excluded)", _num_or_none(sp.get("held_advances_for_others")), "Not spendable"),
            ("Received Refundable Deposits (Excluded)", _num_or_none(sp.get("received_refundable_deposits")), "Not spendable"),
            ("Total Held Funds Excluded", _num_or_none(sp.get("held_funds_for_others_excluded")), "Deducted once from Total Cash"),
            ("Starting Spendable Cash", _num_or_none(sp.get("starting_spendable_balance")), "Total Cash minus Held Funds"),
            ("Existing Earmarked Savings", _num_or_none(sp.get("allocated_savings_earmarked")), "Reserved for active savings goals"),
            ("Unallocated Spendable Liquidity", _num_or_none(sp.get("unallocated_spendable_liquidity")), "Available cash before future flows"),
            ("Refundable Deposits Paid to Others", _num_or_none(sp.get("refundable_deposits_paid_to_others")), "Not immediately spendable"),
            ("Outstanding Receivables (Non-Deposit)", _num_or_none(sp.get("outstanding_receivables_non_deposit")), "Not yet received cash"),
            ("Outstanding Payables Total", _num_or_none(sp.get("outstanding_payables_total")), f"Overdue: {sp.get('overdue_payables_total', '0.00')} | Dated: {sp.get('dated_upcoming_payables_total', '0.00')} | Undated: {sp.get('undated_payables_total', '0.00')}"),
            ("Unknown-Balance Active Accounts", len(sp.get("unknown_balance_accounts") or ()), ", ".join(a["display_name"] for a in (sp.get("unknown_balance_accounts") or ())) or "None"),
        ]
        for lbl, val, note in sp_rows:
            set_text_cell(ws_ff, r, 1, lbl)
            ws_ff.cell(r, 2, val)
            set_text_cell(ws_ff, r, 3, note)
            r += 1
        r += 1

        if cdata.get("status") != "ok":
            set_text_cell(ws_ff, r, 1, f"Status ({ccy}): {cdata.get('status')} — Starting cash unknown; balance projections omitted.").font = _BOLD_FONT
            r += 1
            for n in (assump.get("uncertainty_notes") or ())[:20]:
                set_text_cell(ws_ff, r, 1, str(n))
                r += 1
            r += 1
            continue

        rs = cdata.get("runway_summary") or {}
        exp = (cdata.get("scenarios") or {}).get("expected") or {}
        # 2. Cash Runway & Shortfall Summary
        set_text_cell(ws_ff, r, 1, f"Cash Runway & Shortfall Summary ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_ff, r, ["Metric", "Value", "Basis / Detail"])
        r += 1
        rw_rows = [
            ("Runway Without Additional Income (Days)", rs.get("runway_days_without_additional_income"), str(rs.get("runway_basis_without_additional_income") or "")),
            ("Runway With Expected Income", str(rs.get("runway_with_expected_income") or ""), str(exp.get("horizon_statement") or "")),
            ("First Shortfall Date (Expected)", rs.get("first_shortfall_date_expected") or "None within horizon", f"Days until shortfall: {rs.get('days_until_first_shortfall_expected') if rs.get('days_until_first_shortfall_expected') is not None else 'N/A'}"),
            ("Lowest Projected Balance (Expected)", _num_or_none(rs.get("lowest_projected_balance_expected")), f"On {rs.get('lowest_projected_balance_date_expected') or ''} | Intraday Low: {exp.get('intraday_lowest_balance', '0.00')}"),
            ("Max Funding Shortfall (Expected)", _num_or_none(rs.get("max_funding_shortfall_expected")), str(exp.get("intraday_ordering_assumption") or "")),
            ("Projected Savings Contribution Capacity", _num_or_none(rs.get("projected_savings_contribution_capacity")), f"Advisory Allocated: {exp.get('total_advisory_savings_allocated', '0.00')}"),
            ("Ending Unallocated Liquidity (Expected)", _num_or_none(rs.get("ending_unallocated_balance_expected")), f"Spendable: {rs.get('ending_spendable_cash_expected', '0.00')} | Earmarked: {rs.get('ending_earmarked_savings_expected', '0.00')}"),
        ]
        for lbl, val, note in rw_rows:
            set_text_cell(ws_ff, r, 1, lbl)
            if isinstance(val, (int, float)) or val is None:
                ws_ff.cell(r, 2, val)
            else:
                set_text_cell(ws_ff, r, 2, str(val))
            set_text_cell(ws_ff, r, 3, note)
            r += 1
        r += 1

        # 3. Three-Scenario Projected Balance Chart + Zero-Balance Reference Line
        ch = ((ff.get("charts") or {}).get(ccy) or {}).get("balance_projection_runway") or {}
        if ch.get("dates"):
            set_text_cell(ws_ff, r, 1, f"Balance Projection & Runway ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_ff, r, ["Date", "Expected Balance", "Lower-Spend Balance", "Higher-Spend Balance", "Zero Reference (0.00)"])
            hdr_r = r
            r += 1
            start_r = r
            for dt_s, eb, lb, hb in zip(ch["dates"], ch["expected_balances"], ch["lower_spending_balances"], ch["higher_spending_balances"]):
                set_text_cell(ws_ff, r, 1, dt_s)
                ws_ff.cell(r, 2, float(Decimal(eb)))
                ws_ff.cell(r, 3, float(Decimal(lb)))
                ws_ff.cell(r, 4, float(Decimal(hb)))
                ws_ff.cell(r, 5, 0.0)
                r += 1
            end_r = r - 1
            if end_r >= start_r:
                lc = LineChart()
                lc.title = f"Balance Projection ({ccy})"
                lc.add_data(Reference(ws_ff, min_col=2, max_col=5, min_row=hdr_r, max_row=end_r), titles_from_data=True)
                lc.set_categories(Reference(ws_ff, min_col=1, min_row=start_r, max_row=end_r))
                ws_ff.add_chart(lc, f"G{hdr_r}")
            r += 2

        # 4. Expected Income & Expenditure Timeline
        proj_rows = exp.get("projection") or []
        if proj_rows:
            set_text_cell(ws_ff, r, 1, f"Expected Income & Expenditure Timeline ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_ff, r, ["Cycle", "Start", "End", "Opening", "Income", "Spending", "Oblig Out", "Oblig In", "Commitments", "Shock", "Advisory Savings", "End Unalloc", "Spendable", "Earmarked", "Cycle Low", "Shortfall"])
            r += 1
            for pt in proj_rows[:125]:
                set_text_cell(ws_ff, r, 1, str(pt["label"]))
                set_text_cell(ws_ff, r, 2, str(pt.get("start_date", pt["date"])))
                set_text_cell(ws_ff, r, 3, str(pt["date"]))
                for c_i, k_f in enumerate(("starting_balance", "expected_income", "expected_spending", "scheduled_obligation_outflows", "scheduled_obligation_inflows", "known_commitments", "unexpected_shock", "planned_savings_contribution", "ending_balance", "projected_spendable_cash", "projected_earmarked_savings", "lowest_balance_in_cycle", "shortfall"), start=4):
                    ws_ff.cell(r, c_i, _num_or_none(pt.get(k_f)))
                r += 1
            if len(proj_rows) > 125:
                set_text_cell(ws_ff, r, 1, f"Truncated: showing first 125 of {len(proj_rows)} cycle timeline rows (complete projection in JSON).")
                r += 1
            r += 1

        # 5. What-If & Stress-Test Comparisons (Delayed Income, Unexpected Expenditure, etc.)
        wi = cdata.get("what_if_scenarios") or {}
        if wi:
            set_text_cell(ws_ff, r, 1, f"What-If & Stress-Test Comparisons ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_ff, r, ["Scenario", "End Unallocated", "Lowest Balance", "Lowest Date", "First Shortfall", "Max Shortfall", "Status"])
            r += 1
            for wi_k, wi_v in wi.items():
                set_text_cell(ws_ff, r, 1, wi_k)
                ws_ff.cell(r, 2, _num_or_none(wi_v.get("final_projected_balance")))
                ws_ff.cell(r, 3, _num_or_none(wi_v.get("lowest_projected_balance")))
                set_text_cell(ws_ff, r, 4, str(wi_v.get("lowest_projected_balance_date") or ""))
                set_text_cell(ws_ff, r, 5, str(wi_v.get("shortfall_date") or "None"))
                ws_ff.cell(r, 6, _num_or_none(wi_v.get("max_shortfall_amount")))
                set_text_cell(ws_ff, r, 7, str(wi_v.get("shortfall_status") or ""))
                r += 1
            r += 1

        # 6. Upcoming Commitments & Cash-Flow Events (bounded)
        up_evs = cdata.get("upcoming_events") or []
        if up_evs:
            set_text_cell(ws_ff, r, 1, f"Upcoming Cash-Flow Events & Commitments ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_ff, r, ["Date", "Event", "Classification", "Cash Flow", "Personal Net", "Source"])
            r += 1
            for ev in up_evs[:200]:
                set_text_cell(ws_ff, r, 1, str(ev["date"]))
                set_text_cell(ws_ff, r, 2, str(ev["name"]))
                set_text_cell(ws_ff, r, 3, str(ev["classification"]))
                ws_ff.cell(r, 4, _num_or_none(ev.get("amount")))
                ws_ff.cell(r, 5, _num_or_none(ev.get("personal_amount")))
                set_text_cell(ws_ff, r, 6, str(ev["source"]))
                r += 1
            if len(up_evs) > 200 or cdata.get("upcoming_events_truncated"):
                set_text_cell(ws_ff, r, 1, f"Truncated: showing first {min(200, len(up_evs))} of {cdata.get('upcoming_events_total_count', len(up_evs))} events (complete list in JSON).")
                r += 1
            r += 1

        # 7. Savings Allocation Projections (Advisory Only)
        sg_proj = exp.get("savings_goal_projections") or []
        if sg_proj:
            set_text_cell(ws_ff, r, 1, f"Advisory Savings Allocation Projections ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_ff, r, ["Goal", "Priority", "Starting", "Projected Added", "Deferred", "Ending Allocation", "Remaining Target"])
            r += 1
            for g in sg_proj:
                set_text_cell(ws_ff, r, 1, str(g["name"]))
                ws_ff.cell(r, 2, int(g["priority"]))
                ws_ff.cell(r, 3, _num_or_none(g.get("starting_allocation")))
                ws_ff.cell(r, 4, _num_or_none(g.get("projected_contributions")))
                ws_ff.cell(r, 5, _num_or_none(g.get("deferred_contributions")))
                ws_ff.cell(r, 6, _num_or_none(g.get("projected_ending_allocation")))
                ws_ff.cell(r, 7, _num_or_none(g.get("remaining_target_at_horizon_end")))
                r += 1
            r += 1

        # 8. Assumptions & Warnings
        notes = list(assump.get("uncertainty_notes") or ())
        if notes:
            set_text_cell(ws_ff, r, 1, f"Assumptions & Data-Completeness Warnings ({ccy})").font = _BOLD_FONT
            r += 1
            for n in notes[:40]:
                set_text_cell(ws_ff, r, 1, str(n))
                r += 1
            r += 1

    cons = ff.get("optional_consolidated_view")
    if isinstance(cons, dict):
        set_text_cell(ws_ff, r, 1, f"Optional Consolidated FX View ({cons.get('target_currency', '')}) — HYPOTHETICAL").font = _BOLD_FONT
        r += 1
        set_text_cell(ws_ff, r, 1, str(cons.get("disclaimer") or ""))
        r += 1
        _write_table_header(ws_ff, r, ["Currency", "Native Starting Unalloc", "Native Expected Ending", "FX Pair", "FX Rate", "FX As-Of", "Converted Starting", "Converted Ending"])
        r += 1
        for nr in cons.get("native_currencies") or ():
            set_text_cell(ws_ff, r, 1, str(nr["currency"]))
            ws_ff.cell(r, 2, _num_or_none(nr.get("native_unallocated_starting")))
            ws_ff.cell(r, 3, _num_or_none(nr.get("native_expected_ending")))
            set_text_cell(ws_ff, r, 4, str(nr.get("fx_pair") or ""))
            ws_ff.cell(r, 5, _num_or_none(nr.get("fx_rate_used")))
            set_text_cell(ws_ff, r, 6, str(nr.get("fx_as_of") or ""))
            ws_ff.cell(r, 7, _num_or_none(nr.get("converted_starting")))
            ws_ff.cell(r, 8, _num_or_none(nr.get("converted_ending")))
            r += 1
        set_text_cell(ws_ff, r, 1, f"Consolidated Total ({cons.get('target_currency', '')})").font = _BOLD_FONT
        ws_ff.cell(r, 7, _num_or_none(cons.get("consolidated_starting_unallocated")))
        ws_ff.cell(r, 8, _num_or_none(cons.get("consolidated_expected_ending_unallocated")))


def _clip_excel_text(text: str, max_len: int = 32_000) -> str:
    if len(text) <= max_len:
        return text
    suffix = " … [truncated]"
    return text[: max_len - len(suffix)] + suffix


def _format_debt_event_links(ob: Dict[str, Any]) -> str:
    parts: List[str] = []
    for s in ob.get("repayment_history") or ():
        parts.append(f"Tx {s.get('settlement_tx_id', '?')} ({s.get('local_date', '?')}: {s.get('amount', '0.00')})")
    for a in ob.get("adjustment_history") or ():
        tag = "FORFEITED" if a.get("event_type") == "forfeiture" else "WRITTEN OFF"
        parts.append(f"[{tag}] Tx {a.get('settlement_tx_id', '?')} ({a.get('local_date', '?')}: {a.get('amount', '0.00')})")
    return "; ".join(parts) if parts else "None"


def _render_debt_html_section(db: Dict[str, Any]) -> str:
    """Render Feature 9 (Debt Intelligence & Settlement History) HTML + SVG with JSON/Excel parity."""
    max_html_obs = 200
    parts = [
        "<h2>9. Debt Intelligence &amp; Settlement History <span class='badge actual'>OBLIGATIONS</span></h2>",
        f"<p><em>{html.escape(str(db.get('overdue_rule') or ''))}</em></p>",
    ]
    if db.get("net_position_disclaimer"):
        parts.append(f"<p><em>{html.escape(str(db['net_position_disclaimer']))}</em></p>")
    if db.get("warnings"):
        parts.append("<ul>" + "".join(f"<li>{html.escape(str(w))}</li>" for w in db["warnings"]) + "</ul>")

    currencies = db.get("currencies") or {}
    if not currencies:
        parts.append("<p>No obligations recorded on or before the report as-of date.</p>")
        return "\n".join(parts)

    for ccy, cdata in sorted(currencies.items()):
        s = cdata["summary"]
        trunc = cdata.get("drilldown_truncation") or {}
        parts.append(
            f"<h3>{html.escape(ccy)} — Owed to Owner: {html.escape(str(s['owed_to_owner_open']))} | "
            f"Owner Owes: {html.escape(str(s['owner_owes_open']))} | "
            f"Held for Others: {html.escape(str(s['held_funds_for_others_open']))} | "
            f"Overdue Count: {s['overdue_count']}</h3>"
        )
        parts.append(
            "<table><tr><th>Metric</th><th>Amount / Count</th><th>Notes</th></tr>"
            f"<tr><td>Owed to Owner (Open Gross)</td><td>{html.escape(str(s['owed_to_owner_open']))} {html.escape(ccy)}</td>"
            f"<td>Overdue: {html.escape(str(s['overdue_receivables']))} | Undated: {html.escape(str(s.get('undated_open_receivables', '0.00')))}</td></tr>"
            f"<tr><td>Owner Owes (Open Gross)</td><td>{html.escape(str(s['owner_owes_open']))} {html.escape(ccy)}</td>"
            f"<td>Overdue Direct: {html.escape(str(s.get('overdue_payables_direct', s['overdue_payables'])))} | Undated: {html.escape(str(s.get('undated_open_payables', '0.00')))}</td></tr>"
            f"<tr><td>Held Funds for Others (Open Gross)</td><td>{html.escape(str(s['held_funds_for_others_open']))} {html.escape(ccy)}</td>"
            f"<td>Not spendable cash | Overdue Held: {html.escape(str(s.get('overdue_held_funds', '0.00')))}</td></tr>"
            f"<tr><td>Net Position (Informational Only)</td><td>{html.escape(str(s['net_position_for_owner']))} {html.escape(ccy)}</td>"
            "<td>Gross balances &amp; individual obligations remain intact</td></tr>"
            f"<tr><td>Settled / Forfeited / Written Off</td><td>{html.escape(str(s['settled_total']))} / {html.escape(str(s['forfeited_total']))} / {html.escape(str(s['written_off_total']))} {html.escape(ccy)}</td>"
            f"<td>Repayments Received: {html.escape(str(s.get('repayments_received_total', '0.00')))} | Paid: {html.escape(str(s.get('repayments_paid_total', '0.00')))} | Held Settled: {html.escape(str(s.get('held_funds_settled_total', '0.00')))}</td></tr>"
            f"<tr><td>Counts (Open / Closed / Overdue / Due Today+Approaching / Undated)</td>"
            f"<td>{s.get('open_obligation_count', 0)} / {s.get('closed_obligation_count', 0)} / {s['overdue_count']} / {s['approaching_or_due_today_count']} / {s.get('due_date_unknown_open_count', 0) + s.get('due_date_unverified_historically_count', 0)}</td>"
            f"<td>Treats (No Repayment): {s.get('treat_count', 0)} ({html.escape(str(s.get('treat_total', '0.00')))} {html.escape(ccy)})</td></tr>"
            "</table>"
        )
        ch = ((db.get("charts") or {}).get(ccy) or {}).get("debt_position_summary") or {}
        if ch.get("labels"):
            parts.append(render_svg_bar_chart(ch["title"], ch["labels"], ch["values"], currency=ccy, bar_color="palette"))

        by_cat = cdata.get("by_category") or {}
        if by_cat:
            rows = [
                f"<tr><td>{html.escape(cat)}</td><td>{html.escape(str(v['original_total']))}</td>"
                f"<td>{html.escape(str(v['settled_total']))}</td><td>{html.escape(str(v['forfeited_total']))}</td>"
                f"<td>{html.escape(str(v['written_off_total']))}</td><td>{html.escape(str(v['remaining_total']))}</td>"
                f"<td>{v['open_count']} / {v['closed_count']} / {v['overdue_count']}</td></tr>"
                for cat, v in sorted(by_cat.items())
            ]
            parts.append(
                f"<h4>By Obligation Category ({html.escape(ccy)})</h4>"
                "<table><tr><th>Category</th><th>Original</th><th>Settled</th><th>Forfeited</th><th>Written Off</th>"
                "<th>Remaining</th><th>Open / Closed / Overdue</th></tr>" + "".join(rows) + "</table>"
            )

        by_cp = cdata.get("by_counterparty") or []
        if by_cp:
            rows = [
                f"<tr><td>{html.escape(str(cp['counterparty']))}</td>"
                f"<td>{html.escape(str(cp['owed_to_owner']))}</td><td>{html.escape(str(cp['owner_owes']))}</td>"
                f"<td>{html.escape(str(cp['held_for_counterparty']))}</td>"
                f"<td>{html.escape(str(cp.get('repayments_received', '0.00')))} / {html.escape(str(cp.get('repayments_paid', '0.00')))}</td>"
                f"<td>{html.escape(str(cp['net_for_owner']))}</td>"
                f"<td>{html.escape(str(cp['overdue_to_owner']))} / {html.escape(str(cp['overdue_by_owner']))}</td></tr>"
                for cp in by_cp
            ]
            parts.append(
                f"<h4>By Counterparty — Gross Positions &amp; Informational Net ({html.escape(ccy)})</h4>"
                "<table><tr><th>Counterparty</th><th>Owed to Owner</th><th>Owner Owes</th><th>Held for Counterparty</th>"
                "<th>Repayments Recv / Paid</th><th>Net (Info Only)</th><th>Overdue Recv / Pay</th></tr>"
                + "".join(rows) + "</table>"
            )

        obs_list = cdata.get("obligations") or []
        shown_obs = obs_list[:max_html_obs]
        total_matching = int(trunc.get("total_matching_count", len(obs_list)))
        if shown_obs:
            rows = []
            for ob in shown_obs:
                otx = ob.get("original_transaction") or {}
                orig_ref = f"Tx {otx.get('transaction_id', '?')} ({otx.get('local_date', '?')}, {otx.get('account_display', '?')})"
                if ob.get("due_date"):
                    due_disp = ob["due_date"]
                elif ob.get("due_status") == "closed":
                    due_disp = "—"
                elif ob.get("due_status") == "due_date_unverified_historically":
                    due_disp = "Unverified"
                else:
                    due_disp = "Unknown"
                hist_txt = _format_debt_event_links(ob)
                unc_txt = "; ".join(ob.get("uncertainty_notes") or ()) or ""
                rows.append(
                    f"<tr><td>{html.escape(str(ob['obligation_id']))}</td>"
                    f"<td>{html.escape(str(ob['debt_category']))}</td>"
                    f"<td>{html.escape(str(ob['counterparty']))}</td>"
                    f"<td>{html.escape(str(ob['original_amount']))}</td>"
                    f"<td>{html.escape(str(ob['settled_amount']))}</td>"
                    f"<td>{html.escape(str(ob['forfeited_amount']))} / {html.escape(str(ob['written_off_amount']))}</td>"
                    f"<td>{html.escape(str(ob['remaining_amount']))}</td>"
                    f"<td>{html.escape(str(ob['status']))}</td>"
                    f"<td>{html.escape(str(due_disp))} ({html.escape(str(ob['due_status']))})</td>"
                    f"<td>{html.escape(orig_ref)}</td>"
                    f"<td>{html.escape(hist_txt)}</td>"
                    f"<td>{html.escape(unc_txt)}</td></tr>"
                )
            parts.append(
                f"<h4>Obligations &amp; Linked Settlement History ({html.escape(ccy)})</h4>"
                "<table><tr><th>ID</th><th>Category</th><th>Counterparty</th><th>Original</th><th>Settled</th>"
                "<th>Forf / W-Off</th><th>Remaining</th><th>Status</th><th>Due Date</th><th>Originating Tx</th>"
                "<th>Linked Events</th><th>Uncertainty</th></tr>" + "".join(rows) + "</table>"
            )
        if len(shown_obs) < total_matching:
            parts.append(
                f"<p><em>Drilldown truncated: showing {len(shown_obs)} of {total_matching} matching {html.escape(ccy)} "
                "obligations (summary, category, and counterparty totals above reflect all obligations).</em></p>"
            )

        unc_list = cdata.get("uncertainty_disclosures") or []
        rep_list = cdata.get("replayed_events_detected") or []
        if unc_list or rep_list:
            shown_unc = unc_list[:30]
            shown_rep = rep_list[:30]
            items: List[str] = []
            for u in shown_unc:
                items.append(
                    f"<li><strong>{html.escape(str(u['obligation_id']))} ({html.escape(str(u['counterparty']))}):</strong> "
                    f"{html.escape(' '.join(u.get('notes') or ()))}</li>"
                )
            for rv in shown_rep:
                items.append(
                    f"<li><strong>Replayed Event ({html.escape(str(rv['obligation_id']))}):</strong> "
                    f"{html.escape(str(rv.get('reason', '')))}</li>"
                )
            parts.append(f"<h4>Uncertainty &amp; Integrity Disclosures ({html.escape(ccy)})</h4><ul>{''.join(items)}</ul>")
            tot_unc = max(int(s.get("historical_uncertainty_count", 0)), len(unc_list))
            tot_rep = max(int(s.get("replayed_events_count", 0)), len(rep_list))
            if len(shown_unc) < tot_unc or len(shown_rep) < tot_rep:
                parts.append(
                    f"<p><em>Disclosures truncated: showing {len(shown_unc)} of {tot_unc} uncertainty disclosures "
                    f"and {len(shown_rep)} of {tot_rep} replayed-event disclosures.</em></p>"
                )

    return "\n".join(parts)


def _format_goal_completion_display(g: Dict[str, Any]) -> str:
    if g.get("estimated_completion_date"):
        if g.get("verified_completion_date"):
            return f"{g['estimated_completion_date']} (verified)"
        return str(g["estimated_completion_date"])
    pstat = str(g.get("projection_status") or "")
    if pstat == "fully_funded_completion_date_unverified":
        return "Funded (date unknown)"
    if pstat == "paused":
        return "Paused"
    if pstat == "unknown_starting_balance":
        return "Unknown (balance unverified)"
    if pstat == "no_feasible_contribution_in_horizon":
        return "No Feasible Contrib."
    if pstat == "beyond_forecast_horizon" or g.get("exceeds_forecast_horizon"):
        return "Beyond Horizon"
    return "Unknown"


def _render_savings_goals_html_section(sg: Dict[str, Any]) -> str:
    """Render Feature 10 (Savings Goals & Approved Allocations) HTML + SVG with full JSON/Excel parity."""
    parts = [
        "<h2>10. Savings Goals &amp; Approved Allocations <span class='badge advisory'>OWNER TARGETS</span></h2>",
        "<p><em>Approved allocations and targets are never modified automatically; projected contributions are forecast-supported estimates bounded by verified spendable cash.</em></p>",
    ]
    if sg.get("warnings"):
        parts.append("<ul>" + "".join(f"<li>{html.escape(str(w))}</li>" for w in sg["warnings"]) + "</ul>")
    if sg.get("allocation_errors"):
        parts.append(
            "<p><strong>Allocation Integrity Review Required:</strong></p><ul>"
            + "".join(f"<li>{html.escape(str(e))}</li>" for e in sg["allocation_errors"])
            + "</ul>"
        )

    currencies = sg.get("currencies") or {}
    if not currencies:
        parts.append("<p>No savings goals or verified currency balances recorded as of report cutoff.</p>")
        return "\n".join(parts)

    for ccy, cdata in sorted(currencies.items()):
        ai = cdata.get("allocation_integrity") or {}
        cc = cdata.get("contribution_capacity") or {}
        rec = cdata.get("reconciliation") or {}
        tots = cdata.get("totals") or {}
        glist = cdata.get("goals") or []
        closed_list = cdata.get("closed_goals") or []

        badge_cls = "actual" if ai.get("valid") else "advisory"
        badge_txt = "RECONCILED" if ai.get("valid") else "REVIEW REQUIRED"
        parts.append(
            f"<h3>{html.escape(ccy)} — Spendable Cash: {html.escape(_fmt_unknown(ai.get('available_spendable_balance')))} | "
            f"Earmarked: {html.escape(str(ai.get('total_allocated_to_goals', '0.00')))} | "
            f"Underfunded Gap: {html.escape(str(ai.get('underfunded_gap', '0.00')))} "
            f"<span class='badge {badge_cls}'>{badge_txt}</span></h3>"
        )

        unk_names = ", ".join(a["display_name"] for a in (ai.get("unknown_balance_accounts") or ())) or "None"
        parts.append(
            "<table><tr><th>Allocation &amp; Capacity Integrity</th><th>Amount / Status</th><th>Notes</th></tr>"
            f"<tr><td>Verified Active Cash</td><td>{html.escape(_fmt_unknown(ai.get('active_cash_balance'), f' {ccy}'))}</td>"
            f"<td>Unknown-balance accounts excluded: {html.escape(unk_names)}</td></tr>"
            f"<tr><td>Held Funds Excluded (Others)</td><td>{html.escape(str(ai.get('held_funds_excluded', '0.00')))} {html.escape(ccy)}</td>"
            "<td>Third-party advances &amp; repayable deposits</td></tr>"
            f"<tr><td>Available Verified Spendable Cash</td><td>{html.escape(_fmt_unknown(ai.get('available_spendable_balance'), f' {ccy}'))}</td>"
            f"<td>Uncertain receivables excluded: {html.escape(str(ai.get('uncertain_receivables_excluded', '0.00')))} {html.escape(ccy)}</td></tr>"
            f"<tr><td>Total Earmarked to Active Goals</td><td>{html.escape(str(ai.get('total_allocated_to_goals', '0.00')))} {html.escape(ccy)}</td>"
            f"<td>Active/Paused goals: {tots.get('goal_count', 0)} | Closed: {tots.get('closed_goal_count', 0)}</td></tr>"
            f"<tr><td>Unallocated Spendable Cash</td><td>{html.escape(_fmt_unknown(ai.get('unallocated_spendable_balance'), f' {ccy}'))}</td>"
            f"<td>Underfunded gap: {html.escape(str(ai.get('underfunded_gap', '0.00')))} {html.escape(ccy)}</td></tr>"
            f"<tr><td>Confirmed Safe Horizon Capacity</td><td>{html.escape(_fmt_unknown(cc.get('safe_horizon_capacity_confirmed'), f' {ccy}'))}</td>"
            f"<td>Horizon end: {html.escape(_fmt_unknown(cc.get('horizon_end_date')))} | Next opp: {html.escape(_fmt_unknown(cc.get('next_opportunity_date')))} | "
            f"Uncertain reimb. excluded: {html.escape(str(cc.get('uncertain_reimbursements_excluded_from_capacity', '0.00')))}</td></tr>"
            f"<tr><td>Planned vs Feasible (Next Opp / Horizon)</td>"
            f"<td>Planned/cycle: {html.escape(str(cc.get('total_planned_per_cycle', '0.00')))} | "
            f"Feasible Next: {html.escape(_fmt_unknown(cc.get('total_feasible_next_opportunity')))} | "
            f"Feasible Horizon: {html.escape(_fmt_unknown(cc.get('total_feasible_in_horizon')))}</td>"
            f"<td>Cent-exact reconciliation: {'PASS' if rec.get('all_invariants_reconciled') else 'CHECK'}</td></tr>"
            "</table>"
        )

        if glist:
            rows = [
                (g["name"], g["allocated_amount"], g["target_amount"], g["progress_pct"] or "0", "#1D4ED8")
                for g in glist
            ]
            parts.append(render_svg_progress_bars(f"Savings Goals Progress ({ccy})", rows, currency=ccy))

            t_rows = []
            for g in glist:
                comp_disp = _format_goal_completion_display(g)
                dl_disp = g.get("target_date") or "None"
                req_disp = _fmt_unknown(g.get("required_contribution_per_cycle"))
                plan_disp = _fmt_unknown(g.get("planned_cycle_contribution"))
                feas_disp = f"{_fmt_unknown(g.get('feasible_next_contribution'))} / {_fmt_unknown(g.get('feasible_contribution_in_horizon'))}"
                repr_disp = str(g["repriced_target_amount"])
                if g.get("repricing_verified_date"):
                    repr_disp += f" ({g['repricing_verified_date']})"
                sf_disp = (
                    f"{g['deadline_status']} (gap {g['deadline_shortfall']})"
                    if g.get("deadline_shortfall") not in (None, "0.00")
                    else str(g.get("deadline_status") or "no_deadline")
                )
                t_rows.append(
                    f"<tr><td>{html.escape(str(g['name']))}</td>"
                    f"<td>{html.escape(str(g.get('lifecycle_status', 'active')))} / {html.escape(str(g.get('funding_status', '')))}</td>"
                    f"<td>{g.get('priority', 1)}</td>"
                    f"<td>{html.escape(str(g['allocated_amount']))}</td>"
                    f"<td>{html.escape(str(g['remaining_amount']))}</td>"
                    f"<td>{html.escape(str(g['target_amount']))}</td>"
                    f"<td>{html.escape(repr_disp)}</td>"
                    f"<td>{html.escape(str(g.get('progress_pct') or '0.00'))}%</td>"
                    f"<td>{html.escape(dl_disp)}</td>"
                    f"<td>{html.escape(req_disp)}</td>"
                    f"<td>{html.escape(plan_disp)}</td>"
                    f"<td>{html.escape(feas_disp)}</td>"
                    f"<td>{html.escape(comp_disp)}</td>"
                    f"<td>{html.escape(sf_disp)}</td></tr>"
                )
            parts.append(
                f"<h4>Savings Goals Detail ({html.escape(ccy)})</h4>"
                "<table><tr><th>Goal</th><th>Status</th><th>Prio</th><th>Funded</th><th>Remaining</th>"
                "<th>Approved Target</th><th>Repriced Estimate</th><th>Progress</th><th>Deadline</th>"
                "<th>Req/Cycle</th><th>Planned/Cycle</th><th>Feasible Next / Horizon</th>"
                "<th>Completion</th><th>Deadline Status</th></tr>"
                + "".join(t_rows)
                + "</table>"
            )
        else:
            parts.append(f"<p><em>No active savings goals configured in {html.escape(ccy)}.</em></p>")

        if closed_list:
            c_rows = [
                f"<tr><td>{html.escape(str(cg['name']))}</td><td>{html.escape(str(cg['lifecycle_status']))}</td>"
                f"<td>{html.escape(str(cg['target_amount']))}</td><td>{html.escape(_fmt_unknown(cg.get('verified_completion_date')))}</td></tr>"
                for cg in closed_list
            ]
            parts.append(
                f"<h4>Closed Savings Goals ({html.escape(ccy)})</h4>"
                "<table><tr><th>Goal</th><th>Status</th><th>Target</th><th>Verified Completion Date</th></tr>"
                + "".join(c_rows)
                + "</table>"
            )

        all_notes = _collect_savings_goal_notes(cdata, glist)
        if all_notes:
            parts.append("<ul>" + "".join(f"<li>{html.escape(str(n))}</li>" for n in all_notes[:50]) + "</ul>")

    return "\n".join(parts)


def _collect_savings_goal_notes(cdata: Dict[str, Any], glist: Sequence[Dict[str, Any]]) -> List[str]:
    notes: List[str] = list(cdata.get("disclosures") or [])
    for g in glist:
        for d_msg in g.get("shortfall_disclosures") or ():
            notes.append(f"{g['name']}: {d_msg}")
        if g.get("horizon_limit_disclosure"):
            notes.append(f"{g['name']}: {g['horizon_limit_disclosure']}")
        for u_msg in g.get("uncertainty_notes") or ():
            notes.append(f"{g['name']}: {u_msg}")
    for qi in cdata.get("quote_validation_issues") or ():
        notes.append(f"Quote excluded ({qi.get('goal_id', '?')}): {qi.get('reason', 'invalid')}")
    return notes


def _write_savings_goals_excel_sheet(ws_sg, sg: Dict[str, Any]) -> None:
    """Populate derived Excel sheet `10 Savings Goals` with full JSON/HTML parity & stacked BarChart."""
    r = 1
    set_text_cell(ws_sg, r, 1, f"Savings Goals & Approved Allocations (As of {sg.get('as_of_date', '')})").font = _TITLE_FONT
    r += 1
    set_text_cell(
        ws_sg,
        r,
        1,
        "Approved goal targets and allocations remain unchanged unless explicitly authorized by the owner.",
    )
    r += 1
    for w in sg.get("warnings") or ():
        set_text_cell(ws_sg, r, 1, _clip_excel_text(f"Warning: {w}"))
        r += 1
    for e in sg.get("allocation_errors") or ():
        set_text_cell(ws_sg, r, 1, _clip_excel_text(f"Allocation Review: {e}"))
        r += 1
    r += 1

    currencies = sg.get("currencies") or {}
    if not currencies:
        set_text_cell(ws_sg, r, 1, "No savings goals or verified currency balances recorded.")
        return

    for ccy, cdata in sorted(currencies.items()):
        ai = cdata.get("allocation_integrity") or {}
        cc = cdata.get("contribution_capacity") or {}
        rec = cdata.get("reconciliation") or {}
        glist = cdata.get("goals") or []
        closed_list = cdata.get("closed_goals") or []

        # 1. Allocation Integrity & Capacity Summary
        set_text_cell(ws_sg, r, 1, f"Allocation & Capacity Summary ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_sg, r, ["Metric", "Amount", "Notes"])
        r += 1
        unk_txt = ", ".join(a["display_name"] for a in (ai.get("unknown_balance_accounts") or ())) or "None"
        summary_rows = [
            ("Verified Active Cash", ai.get("active_cash_balance"), f"Unknown accounts excluded: {unk_txt}"),
            ("Held Funds Excluded", ai.get("held_funds_excluded"), "Third-party advances & repayable deposits"),
            ("Available Spendable Cash", ai.get("available_spendable_balance"), f"Uncertain receivables excluded: {ai.get('uncertain_receivables_excluded', '0.00')}"),
            ("Total Earmarked to Goals", ai.get("total_allocated_to_goals"), "Active & paused goals only"),
            ("Unallocated Spendable Cash", ai.get("unallocated_spendable_balance"), f"Allocation valid: {'Yes' if ai.get('valid') else 'No'}"),
            ("Underfunded Gap", ai.get("underfunded_gap"), "Owner review required if > 0; approved amounts kept"),
            ("Confirmed Safe Horizon Capacity", cc.get("safe_horizon_capacity_confirmed"), f"Horizon end: {_fmt_unknown(cc.get('horizon_end_date'))}; uncertain reimb. excluded: {cc.get('uncertain_reimbursements_excluded_from_capacity', '0.00')}"),
            ("Planned Contributions / Cycle", cc.get("total_planned_per_cycle"), f"Next opportunity: {_fmt_unknown(cc.get('next_opportunity_date'))}"),
            ("Feasible Next Opportunity", cc.get("total_feasible_next_opportunity"), f"Cent-exact reconciled: {'Yes' if rec.get('all_invariants_reconciled') else 'No'}"),
            ("Feasible Total In Horizon", cc.get("total_feasible_in_horizon"), f"Opportunities: {cc.get('opportunity_count', 0)}"),
        ]
        for lbl, val, note in summary_rows:
            set_text_cell(ws_sg, r, 1, lbl)
            ws_sg.cell(r, 2, _num_or_none(val))
            set_text_cell(ws_sg, r, 3, _clip_excel_text(note))
            r += 1
        r += 1

        # 2. Active/Paused Savings Goals Table + Stacked BarChart
        if glist:
            set_text_cell(ws_sg, r, 1, f"Savings Goals ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(
                ws_sg,
                r,
                [
                    "Goal",
                    "Allocated",
                    "Remaining",
                    "Target",
                    "Repriced Target",
                    "Progress %",
                    "Est. Completion",
                    "Status",
                    "Priority",
                    "Original Target",
                    "Target Date",
                    "Req/Cycle",
                    "Planned/Cycle",
                    "Feasible Next",
                    "Feasible Horizon",
                    "Deadline Shortfall",
                    "Deadline Status",
                    "Repricing Date",
                ],
            )
            hdr_r = r
            r += 1
            start_r = r
            for g in glist:
                set_text_cell(ws_sg, r, 1, str(g["name"]))
                ws_sg.cell(r, 2, _num_or_none(g.get("allocated_amount")))
                ws_sg.cell(r, 3, _num_or_none(g.get("remaining_amount")))
                ws_sg.cell(r, 4, _num_or_none(g.get("target_amount")))
                ws_sg.cell(r, 5, _num_or_none(g.get("repriced_target_amount")))
                ws_sg.cell(r, 6, _num_or_none(g.get("progress_pct")))
                set_text_cell(ws_sg, r, 7, _format_goal_completion_display(g))
                set_text_cell(ws_sg, r, 8, f"{g.get('lifecycle_status', 'active')} / {g.get('funding_status', '')}")
                ws_sg.cell(r, 9, int(g.get("priority", 1)))
                ws_sg.cell(r, 10, _num_or_none(g.get("original_target_amount")))
                if g.get("target_date"):
                    set_text_cell(ws_sg, r, 11, str(g["target_date"]))
                else:
                    ws_sg.cell(r, 11, None)
                ws_sg.cell(r, 12, _num_or_none(g.get("required_contribution_per_cycle")))
                ws_sg.cell(r, 13, _num_or_none(g.get("planned_cycle_contribution")))
                ws_sg.cell(r, 14, _num_or_none(g.get("feasible_next_contribution")))
                ws_sg.cell(r, 15, _num_or_none(g.get("feasible_contribution_in_horizon")))
                ws_sg.cell(r, 16, _num_or_none(g.get("deadline_shortfall")))
                set_text_cell(ws_sg, r, 17, str(g.get("deadline_status") or "no_deadline"))
                if g.get("repricing_verified_date"):
                    set_text_cell(ws_sg, r, 18, str(g["repricing_verified_date"]))
                else:
                    ws_sg.cell(r, 18, None)
                r += 1
            end_r = r - 1
            if end_r >= start_r:
                bc = BarChart()
                bc.type = "bar"
                bc.grouping = "stacked"
                bc.overlap = 100
                bc.title = f"Savings Goal Progress ({ccy})"
                bc.add_data(Reference(ws_sg, min_col=2, max_col=3, min_row=hdr_r, max_row=end_r), titles_from_data=True)
                bc.set_categories(Reference(ws_sg, min_col=1, min_row=start_r, max_row=end_r))
                ws_sg.add_chart(bc, f"T{hdr_r}")
            r += 1
        else:
            set_text_cell(ws_sg, r, 1, f"No active savings goals configured in {ccy}.")
            r += 1

        if closed_list:
            set_text_cell(ws_sg, r, 1, f"Closed Savings Goals ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_sg, r, ["Goal", "Status", "Target", "Verified Completion Date"])
            r += 1
            for cg in closed_list:
                set_text_cell(ws_sg, r, 1, str(cg["name"]))
                set_text_cell(ws_sg, r, 2, str(cg["lifecycle_status"]))
                ws_sg.cell(r, 3, _num_or_none(cg.get("target_amount")))
                if cg.get("verified_completion_date"):
                    set_text_cell(ws_sg, r, 4, str(cg["verified_completion_date"]))
                else:
                    ws_sg.cell(r, 4, None)
                r += 1
            r += 1

        all_notes = _collect_savings_goal_notes(cdata, glist)
        if all_notes:
            set_text_cell(ws_sg, r, 1, f"Disclosures & Limitations ({ccy})").font = _BOLD_FONT
            r += 1
            for note in all_notes[:50]:
                set_text_cell(ws_sg, r, 1, _clip_excel_text(str(note)))
                r += 1
        r += 1


def _write_debt_excel_sheet(ws_db, db: Dict[str, Any]) -> None:
    """Populate derived Excel sheet `9 Debt Intelligence` with exact JSON/HTML parity & native BarChart."""
    max_excel_obs = 2_000
    r = 1
    set_text_cell(ws_db, r, 1, f"Debt Intelligence & Settlement History (As-of {db.get('as_of_date', '')})").font = _TITLE_FONT
    r += 1
    set_text_cell(ws_db, r, 1, str(db.get("overdue_rule") or ""))
    r += 1
    if db.get("net_position_disclaimer"):
        set_text_cell(ws_db, r, 1, str(db["net_position_disclaimer"]))
        r += 1
    for w in db.get("warnings") or ():
        set_text_cell(ws_db, r, 1, f"Warning: {w}")
        r += 1
    r += 1

    currencies = db.get("currencies") or {}
    if not currencies:
        set_text_cell(ws_db, r, 1, "No obligations recorded on or before the report as-of date.")
        return

    for ccy, cdata in sorted(currencies.items()):
        s = cdata["summary"]
        trunc = cdata.get("drilldown_truncation") or {}
        ch = ((db.get("charts") or {}).get(ccy) or {}).get("debt_position_summary") or {}

        # 1. Summary position + BarChart
        set_text_cell(ws_db, r, 1, f"Debt & Obligation Position ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_db, r, ["Metric", "Amount", "Notes"])
        hdr_r = r
        r += 1
        start_r = r
        for lbl, val in zip(ch.get("labels", []), ch.get("values", [])):
            set_text_cell(ws_db, r, 1, lbl)
            ws_db.cell(r, 2, _num_or_none(val))
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Debt Summary ({ccy})"
            bc.add_data(Reference(ws_db, min_col=2, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_db, min_col=1, min_row=start_r, max_row=end_r))
            ws_db.add_chart(bc, f"E{hdr_r}")

        undated_cnt = int(s.get("due_date_unknown_open_count", 0)) + int(s.get("due_date_unverified_historically_count", 0))
        extra_metrics = [
            ("Net Position (Informational Only)", s["net_position_for_owner"], "Gross balances & obligations preserved"),
            ("Overdue Payables (Direct)", s.get("overdue_payables_direct", s["overdue_payables"]), ""),
            ("Overdue Held Funds", s.get("overdue_held_funds", "0.00"), ""),
            ("Undated Open Receivables", s.get("undated_open_receivables", "0.00"), "Never marked overdue"),
            ("Undated Open Payables", s.get("undated_open_payables", "0.00"), "Never marked overdue"),
            ("Undated Open Held Funds", s.get("undated_open_held_funds", "0.00"), "Never marked overdue"),
            (
                "Settled Total",
                s["settled_total"],
                f"Recv: {s.get('repayments_received_total', '0.00')} | Paid: {s.get('repayments_paid_total', '0.00')} | Held Settled: {s.get('held_funds_settled_total', '0.00')}",
            ),
            ("Forfeited Total", s["forfeited_total"], f"Legacy undated: {s.get('legacy_undated_forfeited_total', '0.00')}"),
            ("Written Off Total", s["written_off_total"], f"Legacy undated: {s.get('legacy_undated_written_off_total', '0.00')}"),
            ("Treats Total (No Repayment)", s.get("treat_total", "0.00"), f"Count: {s.get('treat_count', 0)}"),
        ]
        for lbl, val, note in extra_metrics:
            set_text_cell(ws_db, r, 1, lbl)
            ws_db.cell(r, 2, _num_or_none(val))
            if note:
                set_text_cell(ws_db, r, 3, note)
            r += 1
        set_text_cell(ws_db, r, 1, "Obligation Counts (Open / Closed / Overdue / Approaching / Undated)")
        set_text_cell(
            ws_db,
            r,
            2,
            f"{s.get('open_obligation_count', 0)} / {s.get('closed_obligation_count', 0)} / {s['overdue_count']} / {s['approaching_or_due_today_count']} / {undated_cnt}",
        )
        r += 2

        # 2. Category Breakdown
        by_cat = cdata.get("by_category") or {}
        if by_cat:
            set_text_cell(ws_db, r, 1, f"By Obligation Category ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_db, r, ["Category", "Original", "Settled", "Forfeited", "Written Off", "Remaining", "Open", "Closed", "Overdue"])
            r += 1
            for cat, v in sorted(by_cat.items()):
                set_text_cell(ws_db, r, 1, cat)
                ws_db.cell(r, 2, _num_or_none(v["original_total"]))
                ws_db.cell(r, 3, _num_or_none(v["settled_total"]))
                ws_db.cell(r, 4, _num_or_none(v["forfeited_total"]))
                ws_db.cell(r, 5, _num_or_none(v["written_off_total"]))
                ws_db.cell(r, 6, _num_or_none(v["remaining_total"]))
                ws_db.cell(r, 7, int(v["open_count"]))
                ws_db.cell(r, 8, int(v["closed_count"]))
                ws_db.cell(r, 9, int(v["overdue_count"]))
                r += 1
            r += 1

        # 3. Counterparty Gross & Informational Net Summary
        by_cp = cdata.get("by_counterparty") or []
        if by_cp:
            set_text_cell(ws_db, r, 1, f"By Counterparty ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(
                ws_db, r,
                ["Counterparty", "Owed to Owner", "Owner Owes", "Held for Counterparty", "Repayments Received", "Repayments Paid", "Net (Info Only)", "Overdue Recv", "Overdue Pay", "Treats Total"],
            )
            r += 1
            for cp in by_cp:
                set_text_cell(ws_db, r, 1, str(cp["counterparty"]))
                ws_db.cell(r, 2, _num_or_none(cp["owed_to_owner"]))
                ws_db.cell(r, 3, _num_or_none(cp["owner_owes"]))
                ws_db.cell(r, 4, _num_or_none(cp["held_for_counterparty"]))
                ws_db.cell(r, 5, _num_or_none(cp.get("repayments_received", "0.00")))
                ws_db.cell(r, 6, _num_or_none(cp.get("repayments_paid", "0.00")))
                ws_db.cell(r, 7, _num_or_none(cp["net_for_owner"]))
                ws_db.cell(r, 8, _num_or_none(cp["overdue_to_owner"]))
                ws_db.cell(r, 9, _num_or_none(cp["overdue_by_owner"]))
                ws_db.cell(r, 10, _num_or_none(cp.get("treats_total", "0.00")))
                r += 1
            r += 1

        # 4. Obligations & Linked Settlement/Adjustment History
        obs_list = cdata.get("obligations") or []
        shown_obs = obs_list[:max_excel_obs]
        total_matching = int(trunc.get("total_matching_count", len(obs_list)))
        if shown_obs:
            set_text_cell(ws_db, r, 1, f"Obligations & Linked History ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(
                ws_db, r,
                ["Obligation ID", "Category", "Direction", "Counterparty", "Original", "Settled", "Forfeited", "Written Off", "Remaining", "Status", "Due Date", "Due Status", "Originating Tx", "Linked Events", "Uncertainty Notes"],
            )
            r += 1
            for ob in shown_obs:
                otx = ob.get("original_transaction") or {}
                set_text_cell(ws_db, r, 1, str(ob["obligation_id"]))
                set_text_cell(ws_db, r, 2, str(ob["debt_category"]))
                set_text_cell(ws_db, r, 3, str(ob["direction"]))
                set_text_cell(ws_db, r, 4, str(ob["counterparty"]))
                ws_db.cell(r, 5, _num_or_none(ob["original_amount"]))
                ws_db.cell(r, 6, _num_or_none(ob["settled_amount"]))
                ws_db.cell(r, 7, _num_or_none(ob["forfeited_amount"]))
                ws_db.cell(r, 8, _num_or_none(ob["written_off_amount"]))
                ws_db.cell(r, 9, _num_or_none(ob["remaining_amount"]))
                set_text_cell(ws_db, r, 10, str(ob["status"]))
                if ob.get("due_date"):
                    set_text_cell(ws_db, r, 11, str(ob["due_date"]))
                else:
                    ws_db.cell(r, 11, None)
                set_text_cell(ws_db, r, 12, str(ob["due_status"]))
                set_text_cell(ws_db, r, 13, _clip_excel_text(f"Tx {otx.get('transaction_id', '?')} ({otx.get('local_date', '?')}, {otx.get('account_display', '?')})"))
                set_text_cell(ws_db, r, 14, _clip_excel_text(_format_debt_event_links(ob)))
                set_text_cell(ws_db, r, 15, _clip_excel_text("; ".join(ob.get("uncertainty_notes") or ())))
                r += 1
        if len(shown_obs) < total_matching:
            set_text_cell(
                ws_db, r, 1,
                f"Truncated: showing {len(shown_obs)} of {total_matching} matching {ccy} obligations "
                "(summary, category, and counterparty totals above reflect all obligations).",
            )
            r += 1
        if shown_obs or len(shown_obs) < total_matching:
            r += 1

        # 5. Uncertainty & Replayed-Event Disclosures
        unc_list = cdata.get("uncertainty_disclosures") or []
        rep_list = cdata.get("replayed_events_detected") or []
        if unc_list or rep_list:
            shown_unc = unc_list[:50]
            shown_rep = rep_list[:50]
            set_text_cell(ws_db, r, 1, f"Uncertainty & Integrity Disclosures ({ccy})").font = _BOLD_FONT
            r += 1
            for u in shown_unc:
                set_text_cell(ws_db, r, 1, _clip_excel_text(f"{u['obligation_id']} ({u['counterparty']}): {' '.join(u.get('notes') or ())}"))
                r += 1
            for rv in shown_rep:
                set_text_cell(ws_db, r, 1, _clip_excel_text(f"Replayed Event ({rv['obligation_id']}): {rv.get('reason', '')}"))
                r += 1
            tot_unc = max(int(s.get("historical_uncertainty_count", 0)), len(unc_list))
            tot_rep = max(int(s.get("replayed_events_count", 0)), len(rep_list))
            if len(shown_unc) < tot_unc or len(shown_rep) < tot_rep:
                set_text_cell(
                    ws_db,
                    r,
                    1,
                    f"Disclosures truncated: showing {len(shown_unc)} of {tot_unc} uncertainty disclosures "
                    f"and {len(shown_rep)} of {tot_rep} replayed-event disclosures.",
                )
                r += 1
            r += 1


def _write_travel_excel_sheet(ws_tr, tr: Dict[str, Any]) -> None:
    """Populate derived Excel sheet `7 Travel` with exact JSON/HTML parity & native charts."""
    r = 1
    set_text_cell(ws_tr, r, 1, "Travel Expenditure Analysis — Verified Physical Location (Currency Isolated)").font = _TITLE_FONT
    r += 1
    if tr.get("status", "ok") != "ok":
        set_text_cell(ws_tr, r, 1, f"Status: {tr.get('status')} — {tr.get('error', '')}")
        return

    charts = tr.get("charts") or {}
    countries = tr.get("countries") or {}

    # 1. Expenditure by Country & Currency + Native BarChart per currency
    ccy_country_rows: Dict[str, List[Tuple[str, Dict[str, Any], Optional[int]]]] = {}
    for ct, cdata in sorted(countries.items()):
        ver_days = cdata.get("verified_confirmed_stay_days")
        for ccy, b in sorted((cdata.get("currencies") or {}).items()):
            ccy_country_rows.setdefault(ccy, []).append((ct, b, ver_days))

    for ccy, rows in sorted(ccy_country_rows.items()):
        set_text_cell(ws_tr, r, 1, f"Expenditure by Physical Country ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(
            ws_tr,
            r,
            [
                "Country",
                "Personal Net Spend",
                "Gross Outflow",
                "Confirmed Stay Days",
                "Verified Daily Avg",
                "Active Days",
                "Spend / Active Day",
                "Prepaid Other Trips",
                "Unconfirmed Period Spend",
                "Tx Count",
            ],
        )
        hdr_r = r
        r += 1
        start_r = r
        for ct, b, ver_days in rows:
            set_text_cell(ws_tr, r, 1, ct)
            ws_tr.cell(r, 2, float(Decimal(b["personal_net_spend"])))
            ws_tr.cell(r, 3, float(Decimal(b["gross_outflow"])))
            ws_tr.cell(r, 4, int(ver_days) if ver_days is not None else None)
            ws_tr.cell(r, 5, float(Decimal(b["verified_daily_average_spend"])) if b.get("verified_daily_average_spend") is not None else None)
            ws_tr.cell(r, 6, int(b.get("active_spending_days") or 0))
            ws_tr.cell(r, 7, float(Decimal(b["spend_per_transaction_active_day"])) if b.get("spend_per_transaction_active_day") is not None else None)
            ws_tr.cell(r, 8, float(Decimal(b.get("prepaid_for_other_trips_spend", "0.00"))))
            ws_tr.cell(r, 9, float(Decimal(b.get("unconfirmed_period_personal_net_spend", "0.00"))))
            ws_tr.cell(r, 10, int(b.get("tx_count") or 0))
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Country Spend ({ccy})"
            bc.add_data(Reference(ws_tr, min_col=2, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_tr, min_col=1, min_row=start_r, max_row=end_r))
            ws_tr.add_chart(bc, f"L{hdr_r}")
        r += 2

    # 2. Confirmed Trips Table
    trips = tr.get("trips") or []
    if trips:
        set_text_cell(ws_tr, r, 1, "Confirmed Travel Periods / Trips").font = _BOLD_FONT
        r += 1
        _write_table_header(
            ws_tr,
            r,
            [
                "Trip ID",
                "Trip Name",
                "Country",
                "Start Date",
                "End Date",
                "Status",
                "Confirmed Days",
                "Currency",
                "In-Trip Net Spend",
                "Prepaid Attributed",
                "Total Attributed",
                "Verified Daily Avg",
                "Spend / Active Day",
                "Source",
            ],
        )
        r += 1
        trip_cap = 500
        for t in trips[:trip_cap]:
            ccy_items = sorted((t.get("currencies") or {}).items())
            if not ccy_items:
                set_text_cell(ws_tr, r, 1, str(t["trip_id"]))
                set_text_cell(ws_tr, r, 2, str(t["name"]))
                set_text_cell(ws_tr, r, 3, str(t["country"]))
                set_text_cell(ws_tr, r, 4, str(t["start_date"]))
                set_text_cell(ws_tr, r, 5, str(t["end_date"]))
                set_text_cell(ws_tr, r, 6, str(t.get("period_status", "")))
                ws_tr.cell(r, 7, int(t.get("verified_stay_days") or 0))
                set_text_cell(ws_tr, r, 8, "")
                ws_tr.cell(r, 9, 0.0)
                ws_tr.cell(r, 10, 0.0)
                ws_tr.cell(r, 11, 0.0)
                ws_tr.cell(r, 12, None)
                ws_tr.cell(r, 13, None)
                set_text_cell(ws_tr, r, 14, str(t.get("boundary_source", "")))
                r += 1
            for ccy, b in ccy_items:
                set_text_cell(ws_tr, r, 1, str(t["trip_id"]))
                set_text_cell(ws_tr, r, 2, str(t["name"]))
                set_text_cell(ws_tr, r, 3, str(t["country"]))
                set_text_cell(ws_tr, r, 4, str(t["start_date"]))
                set_text_cell(ws_tr, r, 5, str(t["end_date"]))
                set_text_cell(ws_tr, r, 6, str(t.get("period_status", "")))
                ws_tr.cell(r, 7, int(t.get("verified_stay_days") or 0))
                set_text_cell(ws_tr, r, 8, ccy)
                ws_tr.cell(r, 9, float(Decimal(b["in_trip_personal_net_spend"])))
                ws_tr.cell(r, 10, float(Decimal(b["prepaid_attributed_spend"])))
                ws_tr.cell(r, 11, float(Decimal(b["total_attributed_trip_spend"])))
                ws_tr.cell(r, 12, float(Decimal(b["verified_daily_average_spend"])) if b.get("verified_daily_average_spend") is not None else None)
                ws_tr.cell(r, 13, float(Decimal(b["spend_per_transaction_active_day"])) if b.get("spend_per_transaction_active_day") is not None else None)
                set_text_cell(ws_tr, r, 14, str(t.get("boundary_source", "")))
                r += 1
        if len(trips) > trip_cap:
            set_text_cell(ws_tr, r, 1, f"Truncated: showing first {trip_cap} of {len(trips)} confirmed trips (complete totals in JSON).")
            r += 1
        r += 1

    # 3. Cumulative Trip Expenditure + Native LineChart (up to 6 trips)
    cum_trips = charts.get("cumulative_trip_expenditure") or {}
    cum_written = 0
    for ccy, tmap in sorted(cum_trips.items()):
        for tid, ch in sorted(tmap.items()):
            if cum_written >= 6:
                break
            set_text_cell(ws_tr, r, 1, f"Cumulative Trip Spend — {ch['trip_name']} ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_tr, r, ["Date", "Cumulative In-Trip Spend"])
            hdr_r = r
            r += 1
            start_r = r
            c_dates, c_vals = ch["dates"], ch["cumulative_values"]
            c_trunc = len(c_dates) > 365
            disp_dates = c_dates[-365:] if c_trunc else c_dates
            disp_vals = c_vals[-365:] if c_trunc else c_vals
            for dt_s, val_s in zip(disp_dates, disp_vals):
                set_text_cell(ws_tr, r, 1, dt_s)
                ws_tr.cell(r, 2, float(Decimal(val_s)))
                r += 1
            end_r = r - 1
            if end_r >= start_r:
                lc = LineChart()
                lc.title = f"Cumulative {tid} ({ccy})"
                lc.add_data(Reference(ws_tr, min_col=2, min_row=hdr_r, max_row=end_r), titles_from_data=True)
                lc.set_categories(Reference(ws_tr, min_col=1, min_row=start_r, max_row=end_r))
                ws_tr.add_chart(lc, f"D{hdr_r}")
            if c_trunc:
                set_text_cell(ws_tr, r, 1, f"Truncated: showing latest 365 of {len(c_dates)} cumulative points (complete series in JSON).")
                r += 1
            r += 2
            cum_written += 1

    # 4. Travel Expenditure by Category + Native BarChart per currency
    for ccy, ch in sorted((charts.get("travel_category_by_currency") or {}).items()):
        set_text_cell(ws_tr, r, 1, f"Travel Expenditure by Category ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_tr, r, ["Category Bucket", "Personal Net Spend"])
        hdr_r = r
        r += 1
        start_r = r
        for cat_lbl, val_s in zip(ch["categories"], ch["values"]):
            set_text_cell(ws_tr, r, 1, cat_lbl)
            ws_tr.cell(r, 2, float(Decimal(val_s)))
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Travel Categories ({ccy})"
            bc.add_data(Reference(ws_tr, min_col=2, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_tr, min_col=1, min_row=start_r, max_row=end_r))
            ws_tr.add_chart(bc, f"D{hdr_r}")
        r += 2

    # 5. Daily Expenditure Table + Native BarChart per currency
    by_day = tr.get("by_day") or {}
    for ccy, rows in sorted((by_day.get("currencies") or {}).items()):
        if not rows:
            continue
        set_text_cell(ws_tr, r, 1, f"Daily Expenditure ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_tr, r, ["Date", "Personal Net Spend", "Gross Outflow", "Locations Active", "Multi-Country Day"])
        hdr_r = r
        r += 1
        start_r = r
        for item in rows[:365]:
            set_text_cell(ws_tr, r, 1, str(item["date"]))
            ws_tr.cell(r, 2, float(Decimal(item["personal_net_spend"])))
            ws_tr.cell(r, 3, float(Decimal(item["gross_outflow"])))
            set_text_cell(ws_tr, r, 4, ", ".join(item.get("locations_active") or []))
            set_text_cell(ws_tr, r, 5, "Yes" if item.get("multi_country_day") else "No")
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Daily Spend ({ccy})"
            bc.add_data(Reference(ws_tr, min_col=2, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_tr, min_col=1, min_row=start_r, max_row=end_r))
            ws_tr.add_chart(bc, f"G{hdr_r}")
        if by_day.get("truncated") or len(rows) > 365:
            set_text_cell(
                ws_tr,
                r,
                1,
                f"Truncated: showing {min(len(rows), 365)} active day rows from latest {by_day.get('displayed_days', len(rows))} of {by_day.get('total_calendar_days_in_span', len(rows))} calendar days.",
            )
            r += 1
        r += 1

    # 6. Disclosures (Inferred, Transit, Unknown, Ambiguous, Unassigned & Optional FX Comparison)
    set_text_cell(ws_tr, r, 1, "Disclosures — Unassigned, Ambiguous, Transit, Unknown & Inferred Periods").font = _BOLD_FONT
    r += 1
    _write_table_header(ws_tr, r, ["Disclosure", "Currency", "Personal Net Spend", "Tx Count", "Notes / Truncation"])
    r += 1
    for lbl, key_name in (
        ("Transit Expenditure", "transit_expenditure"),
        ("Unknown-Location Expenditure", "unknown_location_disclosure"),
        ("Ambiguous Overlapping Trip", "ambiguous_trip_expenditure"),
        ("Unassigned Trip Expenditure", "unassigned_trip_expenditure"),
    ):
        sec = tr.get(key_name) or {}
        for ccy, b in sorted((sec.get("by_currency") or {}).items()):
            set_text_cell(ws_tr, r, 1, lbl)
            set_text_cell(ws_tr, r, 2, ccy)
            ws_tr.cell(r, 3, float(Decimal(b["personal_net_spend"])))
            ws_tr.cell(r, 4, int(b.get("tx_count") or 0))
            set_text_cell(ws_tr, r, 5, f"Refs displayed: {sec.get('displayed_count', 0)}/{sec.get('total_count', 0)} (truncated={bool(sec.get('truncated'))})")
            r += 1
    for ip in (tr.get("inferred_location_periods") or [])[:100]:
        for ccy, b in sorted((ip.get("currencies") or {}).items()):
            set_text_cell(ws_tr, r, 1, f"Inferred (Unverified): {ip['country']} ({ip['observed_start_date']}..{ip['observed_end_date']})")
            set_text_cell(ws_tr, r, 2, ccy)
            ws_tr.cell(r, 3, float(Decimal(b["personal_net_spend"])))
            ws_tr.cell(r, 4, int(b.get("tx_count") or 0))
            set_text_cell(ws_tr, r, 5, f"NOT verified stay; Active-day avg={b.get('spend_per_transaction_active_day') or 'Unknown'}")
            r += 1

    fx_cmp = tr.get("optional_fx_converted_comparison")
    if isinstance(fx_cmp, dict):
        r += 1
        tgt = str(fx_cmp.get("target_currency") or "")
        set_text_cell(ws_tr, r, 1, f"Optional Validated FX Comparison ({tgt} — Owner Rates Only)").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_tr, r, ["Country", "Original Currency Totals", f"Converted Net ({tgt})", f"Converted Verified Daily ({tgt})", f"Converted Active-Day ({tgt})", "Missing FX Pairs"])
        r += 1
        for row in fx_cmp.get("countries") or []:
            set_text_cell(ws_tr, r, 1, str(row["country"]))
            set_text_cell(ws_tr, r, 2, "; ".join(f"{v} {c}" for c, v in sorted((row.get("original_currency_totals") or {}).items())))
            ws_tr.cell(r, 3, float(Decimal(row["converted_personal_net_spend"])) if row.get("converted_personal_net_spend") is not None else None)
            ws_tr.cell(r, 4, float(Decimal(row["converted_verified_daily_average"])) if row.get("converted_verified_daily_average") is not None else None)
            ws_tr.cell(r, 5, float(Decimal(row["converted_active_day_average"])) if row.get("converted_active_day_average") is not None else None)
            set_text_cell(ws_tr, r, 6, ", ".join(row.get("missing_fx_pairs") or []) or "None")
            r += 1


def _write_table_header(ws, row: int, headers: Sequence[str]) -> None:
    for c_idx, h in enumerate(headers, start=1):
        cell = set_text_cell(ws, row, c_idx, h)
        cell.fill = _HDR_FILL
        cell.font = _HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def export_intelligence_excel_report(report: Dict[str, Any], output_path: Path) -> Path:
    """Export a derived multi-sheet `.xlsx` report with native OpenPyXL charts.

    Strictly a derived report file — NEVER touches canonical individual account workbooks
    or Master workbooks!
    """
    wb = openpyxl.Workbook()
    feats = report["features"]

    # Sheet 1: Overview
    ws_ov = wb.active
    ws_ov.title = "Overview"
    set_text_cell(ws_ov, 1, 1, "MONEY AND ACCOUNTING — FINANCIAL INTELLIGENCE REPORT").font = _TITLE_FONT
    set_text_cell(ws_ov, 2, 1, f"As-of Date: {report['as_of_date']} | Derived Read-Only Analytics (Excel Canonical Authority Unchanged)")
    set_text_cell(ws_ov, 3, 1, f"Canonical Transactions: {report['canonical_transactions_analyzed']} | Historical Excluded: {report['historical_transactions_excluded']}")

    # Sheet 2: Spending Analysis + PieChart & BarChart
    ws_sp = wb.create_sheet("1 Spending Analysis")
    r = 1
    for ccy, cdata in sorted((feats["1_spending_analysis"].get("currencies") or {}).items()):
        set_text_cell(ws_sp, r, 1, f"Spending by Category ({ccy}) — ACTUAL").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_sp, r, ["Category", "Classification", "Personal Net Spend", "Gross Outflow", "Share %", "Tx Count"])
        hdr_r = r
        r += 1
        start_r = r
        for cat in cdata["by_category"]:
            set_text_cell(ws_sp, r, 1, cat["category"])
            set_text_cell(ws_sp, r, 2, cat["classification"])
            ws_sp.cell(r, 3, float(Decimal(cat["personal_net_spend"])))
            ws_sp.cell(r, 4, float(Decimal(cat["gross_outflow"])))
            ws_sp.cell(r, 5, float(Decimal(cat["share_pct"])) if cat["share_pct"] is not None else 0.0)
            ws_sp.cell(r, 6, int(cat["tx_count"]))
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            pie = PieChart()
            pie.title = f"Personal Spending by Category ({ccy})"
            pie.add_data(Reference(ws_sp, min_col=3, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            pie.set_categories(Reference(ws_sp, min_col=1, min_row=start_r, max_row=end_r))
            ws_sp.add_chart(pie, f"H{hdr_r}")
        r += 2

    sp_interval_key = feats["1_spending_analysis"].get("interval", "month")
    for ccy, cdata in sorted((feats["1_spending_analysis"].get("currencies") or {}).items()):
        intervals_list = cdata.get("by_interval") or []
        if not intervals_list:
            continue
        set_text_cell(ws_sp, r, 1, f"Spending by Interval ({sp_interval_key}, {ccy}) — ACTUAL").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_sp, r, ["Period", "Begin", "End", "Personal Net Spend", "Gross Outflow"])
        hdr_r = r
        r += 1
        start_r = r
        for iv_row in intervals_list:
            set_text_cell(ws_sp, r, 1, iv_row["label"])
            set_text_cell(ws_sp, r, 2, iv_row["begin"])
            set_text_cell(ws_sp, r, 3, iv_row["end_inclusive"])
            ws_sp.cell(r, 4, float(Decimal(iv_row["personal_net_spend"])))
            ws_sp.cell(r, 5, float(Decimal(iv_row["gross_outflow"])))
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Interval Spending ({sp_interval_key}, {ccy})"
            bc.add_data(Reference(ws_sp, min_col=4, max_col=5, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_sp, min_col=1, min_row=start_r, max_row=end_r))
            ws_sp.add_chart(bc, f"H{hdr_r}")
        r += 2

    # Sheet 3: Spending Forecast + Summary + Upcoming Items + LineChart
    ws_sf = wb.create_sheet("2 Spending Forecast")
    r = 1
    for ccy, cdata in sorted((feats["2_spending_forecasts"].get("currencies") or {}).items()):
        if cdata.get("status") != "ok":
            set_text_cell(ws_sf, r, 1, f"Spending Forecast ({ccy}) — {cdata.get('message', 'Insufficient data')}").font = _BOLD_FONT
            r += 2
            continue
        pr = cdata["predicted_remaining"]
        ft = cdata["forecast_cycle_total"]
        nf = cdata["next_full_cycle_forecast"]
        ha = cdata["historical_accuracy"]
        dc = cdata.get("data_completeness") or {}
        unc = cdata.get("uncertainty") or {}
        mb = ha.get("median_baseline") or {}
        set_text_cell(ws_sf, r, 1, f"Spending Forecast Summary — {cdata['target_cycle']} ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_sf, r, ["Metric", "Value", "Notes / Basis"])
        r += 1
        summary_rows = [
            ("Actual Expenditure to Date", float(Decimal(cdata["actual_to_date"])), f"Through transition date {cdata.get('actual_to_forecast_transition_date', cdata['as_of_date'])}"),
            ("Expected Remaining Variable Expenses", float(Decimal(pr.get("variable_expenses_expected", "0.00"))), f"Remaining days: {cdata['remaining_days']}"),
            ("Upcoming Recurring Payments", float(Decimal(pr["recurring_subscriptions_included"])), f"{len(cdata.get('upcoming_recurring_expenses') or [])} scheduled occurrence(s)"),
            ("Confirmed Future Expenses", float(Decimal(pr["known_commitments_included"])), f"{len(cdata.get('upcoming_known_commitments') or [])} commitment(s)"),
            ("Expected Future Expenditure", float(Decimal(pr["expected"])), f"Lower: {pr['lower_bound']} | Higher: {pr['upper_bound']}"),
            ("Expected Cycle Total", float(Decimal(ft["expected"])), f"Lower Scenario: {ft['lower_bound']} | Higher Scenario: {ft['upper_bound']}"),
            ("Actual-to-Forecast Transition Date", cdata.get("actual_to_forecast_transition_date", cdata["as_of_date"]), f"First forecast date: {cdata.get('first_forecast_date') or 'None'}"),
            ("Cycle End Date", cdata["projected_cycle_end_date"], f"{cdata.get('cycle_boundary_status', '')} ({cdata.get('duration_source', '')})"),
            ("Next Complete Cycle Expected", float(Decimal(nf["expected"])), f"{nf.get('estimated_start_date', '')} to {nf.get('estimated_end_date', '')} ({nf['estimated_days']}d; w/ commitments: {nf.get('expected_including_commitments', nf['expected'])})"),
            ("Data Completeness", str(dc.get("status", "unknown")), f"{dc.get('completed_full_cycles_prior', 0)} completed prior full cycle(s); {unc.get('scenario_note', '')}"),
            ("Historical Forecast Accuracy (Model)", ha["mae"] or "N/A", f"Out-of-sample MAE ({ha['cycles_evaluated']} cycles), MAPE: {ha['mape_pct'] or 'N/A'}%"),
            ("Historical Median Baseline Accuracy", mb.get("mae") or "N/A", f"Out-of-sample median MAE, MAPE: {mb.get('mape_pct') or 'N/A'}%"),
        ]
        for m_lbl, m_val, m_note in summary_rows:
            set_text_cell(ws_sf, r, 1, m_lbl)
            if isinstance(m_val, (int, float)):
                ws_sf.cell(r, 2, m_val)
            else:
                set_text_cell(ws_sf, r, 2, str(m_val))
            set_text_cell(ws_sf, r, 3, m_note)
            r += 1
        r += 1

        up_rec = cdata.get("upcoming_recurring_expenses") or []
        if up_rec:
            set_text_cell(ws_sf, r, 1, f"Upcoming Recurring Payments ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_sf, r, ["Service", "Expected Date", "Amount", "Cadence", "Rule Basis"])
            r += 1
            for item in up_rec[:200]:
                set_text_cell(ws_sf, r, 1, str(item["service"]))
                set_text_cell(ws_sf, r, 2, str(item["expected_date"]))
                ws_sf.cell(r, 3, float(Decimal(item["amount"])))
                set_text_cell(ws_sf, r, 4, str(item.get("cadence") or ""))
                set_text_cell(ws_sf, r, 5, str(item.get("rule_kind") or ""))
                r += 1
            if len(up_rec) > 200:
                set_text_cell(ws_sf, r, 1, f"Showing first 200 of {len(up_rec)} occurrences (full list in JSON report).")
                r += 1
            r += 1

        up_cm = cdata.get("upcoming_known_commitments") or []
        if up_cm:
            set_text_cell(ws_sf, r, 1, f"Confirmed Future Expenses ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_sf, r, ["Commitment", "Expected Date", "Amount", "Category"])
            r += 1
            for item in up_cm[:200]:
                set_text_cell(ws_sf, r, 1, str(item["name"]))
                set_text_cell(ws_sf, r, 2, str(item["expected_date"]))
                ws_sf.cell(r, 3, float(Decimal(item["amount"])))
                set_text_cell(ws_sf, r, 4, str(item.get("category") or ""))
                r += 1
            if len(up_cm) > 200:
                set_text_cell(ws_sf, r, 1, f"Showing first 200 of {len(up_cm)} commitments (full list in JSON report).")
                r += 1
            r += 1

        set_text_cell(ws_sf, r, 1, f"Cumulative Actual vs Forecast Spending — {cdata['target_cycle']} ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_sf, r, ["Date", "Kind", "Actual Cumulative", "Forecast Expected", "Lower Scenario", "Higher Scenario"])
        hdr_r = r
        r += 1
        start_r = r
        for pt in cdata["cumulative_daily_series"]:
            set_text_cell(ws_sf, r, 1, pt["date"])
            set_text_cell(ws_sf, r, 2, pt["data_kind"])
            ws_sf.cell(r, 3, float(Decimal(pt["actual_cumulative"])) if pt["actual_cumulative"] is not None else None)
            ws_sf.cell(r, 4, float(Decimal(pt["forecast_expected_cumulative"])) if pt["forecast_expected_cumulative"] is not None else None)
            ws_sf.cell(r, 5, float(Decimal(pt["forecast_lower_cumulative"])) if pt["forecast_lower_cumulative"] is not None else None)
            ws_sf.cell(r, 6, float(Decimal(pt["forecast_upper_cumulative"])) if pt["forecast_upper_cumulative"] is not None else None)
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            lc = LineChart()
            lc.title = f"Cumulative Actual vs Forecast ({ccy})"
            lc.add_data(Reference(ws_sf, min_col=3, max_col=6, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            lc.set_categories(Reference(ws_sf, min_col=1, min_row=start_r, max_row=end_r))
            ws_sf.add_chart(lc, f"H{hdr_r}")
        r += 2

    # Sheet 4: Subscriptions + Summary + Registry + Alerts + BarChart
    ws_sub = wb.create_sheet("3 Subscriptions")
    r = 1
    for ccy, cdata in sorted((feats["3_subscription_intelligence"].get("currencies") or {}).items()):
        t = cdata["totals"]
        set_text_cell(ws_sub, r, 1, f"Subscription Intelligence Summary ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_sub, r, ["Metric", "Amount / Count", "Notes"])
        r += 1
        sub_summary_rows = [
            ("Active Subscriptions (Monthly Personal Eq)", float(Decimal(t.get("active_personal_monthly_equivalent", t["personal_monthly_equivalent"]))), f"{t.get('active_subscription_count', 0)} active ({t.get('upcoming_renewal_count', 0)} upcoming)"),
            ("Active Subscriptions (Annual Personal Eq)", float(Decimal(t.get("active_personal_annual_equivalent", t["personal_annual_equivalent"]))), f"Gross Monthly Eq: {t.get('active_gross_monthly_equivalent', t['gross_monthly_equivalent'])}"),
            ("Missing-Renewal Subscriptions (Monthly Personal Eq)", float(Decimal(t.get("missing_renewal_personal_monthly_equivalent", "0.00"))), f"{t.get('missing_renewal_count', 0)} potentially lapsed (not assumed cancelled)"),
            ("Combined Known-Cadence Monthly Personal Eq", float(Decimal(t["personal_monthly_equivalent"])), f"Active + Missing Renewal | Annual: {t['personal_annual_equivalent']}"),
            ("Historical Actual Personal Net Spend", float(Decimal(t.get("historical_personal_net_spend", "0.00"))), f"Historical Gross Billed: {t.get('historical_gross_billed', '0.00')}"),
            ("Outstanding Shared Reimbursements (Owed to Owner)", float(Decimal(t["outstanding_shared_reimbursements"])), f"Owner Owes Payer: {t.get('outstanding_shared_payables', '0.00')}"),
        ]
        for m_lbl, m_val, m_note in sub_summary_rows:
            set_text_cell(ws_sub, r, 1, m_lbl)
            ws_sub.cell(r, 2, m_val)
            set_text_cell(ws_sub, r, 3, m_note)
            r += 1
        r += 1

        set_text_cell(ws_sub, r, 1, f"Subscriptions ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(
            ws_sub,
            r,
            [
                "Service",
                "Plan",
                "Account",
                "Cadence",
                "Confidence",
                "Latest Gross",
                "Personal/Cycle",
                "Personal Monthly Eq",
                "Personal Annual Eq",
                "Next Renewal",
                "Outstanding Shared",
                "Status",
            ],
        )
        hdr_r = r
        r += 1
        start_r = r
        subs_rows = cdata["subscriptions"]
        for s in subs_rows[:500]:
            plan_lbl = s.get("verified_plan") or (f"{s['inferred_plan']} (inferred)" if s.get("inferred_plan") else "Unknown")
            set_text_cell(ws_sub, r, 1, s["service"])
            set_text_cell(ws_sub, r, 2, str(plan_lbl))
            set_text_cell(ws_sub, r, 3, s["account_display"])
            set_text_cell(ws_sub, r, 4, s["cadence"])
            set_text_cell(ws_sub, r, 5, str(s.get("detection_confidence", s.get("cadence_confidence", ""))))
            ws_sub.cell(r, 6, float(Decimal(s["latest_amount"])))
            ws_sub.cell(r, 7, float(Decimal(s["personal_net_cost_per_cycle"])))
            ws_sub.cell(r, 8, float(Decimal(s["personal_monthly_equivalent"])) if s["personal_monthly_equivalent"] is not None else None)
            ws_sub.cell(r, 9, float(Decimal(s["personal_annual_equivalent"])) if s["personal_annual_equivalent"] is not None else None)
            set_text_cell(ws_sub, r, 10, s["expected_next_renewal_date"] or "Unknown")
            ws_sub.cell(r, 11, float(Decimal(s["outstanding_reimbursements"])))
            set_text_cell(ws_sub, r, 12, s["status"])
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Monthly Subscription Cost ({ccy})"
            bc.add_data(Reference(ws_sub, min_col=8, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_sub, min_col=1, min_row=start_r, max_row=end_r))
            ws_sub.add_chart(bc, f"N{hdr_r}")
        if len(subs_rows) > 500:
            set_text_cell(ws_sub, r, 1, f"Showing first 500 of {len(subs_rows)} subscriptions (full list in JSON report).")
            r += 1
        r += 1

        # Alerts table for this currency (bounded to 200 alerts)
        excel_alerts: List[Tuple[str, str, str, str]] = []
        for u in cdata.get("upcoming_renewals") or []:
            excel_alerts.append(("Upcoming Renewal", u["service"], u["expected_next_renewal_date"], f"Personal {u['expected_personal_amount']} / Gross {u['expected_gross_amount']} {ccy}"))
        for p in cdata.get("price_changes") or []:
            excel_alerts.append(("Price Change", p["service"], p["latest_date"], f"{p['previous_amount']} -> {p['latest_amount']} {ccy} ({p['attribution']})"))
        for sc in cdata.get("shared_contribution_changes") or []:
            excel_alerts.append(("Shared Contribution Change", sc["service"], sc["latest_date"], f"Personal {sc['previous_personal_amount']} -> {sc['latest_personal_amount']} {ccy}"))
        for m in cdata.get("missing_expected_renewals") or []:
            excel_alerts.append(("Missing Renewal", m["service"], m["expected_next_renewal_date"], f"{m['days_past_expected']}d past expected; last {m['last_amount']} {ccy}"))
        for u in cdata.get("unexpected_charges") or []:
            excel_alerts.append(("Unexpected Charge", u["service"], u["charge_date"], f"{u['amount']} {ccy}: {u['reason']}"))
        for o in cdata.get("possible_overlaps") or []:
            excel_alerts.append(("Possible Overlap", ", ".join(o.get("services") or []), "", f"{o.get('overlap_classification', o.get('overlap_type', ''))}: {o.get('note', '')}"))
        for sh in cdata.get("outstanding_shared_contributions") or []:
            excel_alerts.append(("Outstanding Shared", sh["service"], "", f"Owed to owner: {sh['outstanding_reimbursements']} {ccy} | Owner owes: {sh['outstanding_payables']} {ccy}"))
        if excel_alerts:
            set_text_cell(ws_sub, r, 1, f"Subscription Alerts ({ccy})").font = _BOLD_FONT
            r += 1
            _write_table_header(ws_sub, r, ["Alert Type", "Service(s)", "Date", "Details"])
            r += 1
            for a_type, a_svc, a_dt, a_det in excel_alerts[:200]:
                set_text_cell(ws_sub, r, 1, a_type)
                set_text_cell(ws_sub, r, 2, a_svc)
                set_text_cell(ws_sub, r, 3, a_dt)
                set_text_cell(ws_sub, r, 4, a_det)
                r += 1
            r += 1
        r += 1

    # Sheet 5: Personal Inflation + BarChart + Timeline LineChart + Shrinkflation + Geographic + Goals
    ws_inf = wb.create_sheet("4 Personal Inflation")
    inf_data = feats["4_personal_inflation"]
    r = 1
    for mkt_lbl, mdata in sorted((inf_data.get("markets") or {}).items()):
        fb = mdata["fixed_basket"]
        cov = mdata["coverage"]
        attr = mdata.get("attribution_summary") or {}
        set_text_cell(ws_inf, r, 1, f"Personal Fixed-Basket Comparison — {mkt_lbl}").font = _BOLD_FONT
        r += 1
        _write_table_header(
            ws_inf,
            r,
            [
                "Baseline Period",
                "Comparison Period",
                "Coverage Status",
                "Total Baseline Spend",
                "Matched Baseline Spend",
                "Missing Metadata Spend",
                "Spend Coverage %",
                "Quote Share %",
                "Stale Items",
                "Basket Inflation %",
                "Purchasing Power %",
            ],
        )
        r += 1
        set_text_cell(ws_inf, r, 1, str(mdata.get("baseline_period") or ""))
        set_text_cell(ws_inf, r, 2, str(mdata.get("comparison_period") or ""))
        set_text_cell(ws_inf, r, 3, str(cov.get("status") or ""))
        ws_inf.cell(r, 4, float(Decimal(cov.get("total_relevant_baseline_expenditure") or fb["baseline_cost"])))
        ws_inf.cell(r, 5, float(Decimal(fb["baseline_cost"])))
        ws_inf.cell(r, 6, float(Decimal(cov.get("excluded_missing_metadata_expenditure") or "0.00")))
        ws_inf.cell(r, 7, float(Decimal(cov["spend_coverage_pct"])) if cov.get("spend_coverage_pct") is not None else None)
        ws_inf.cell(r, 8, float(Decimal(cov.get("quote_share_of_matched_basket_pct") or "0.00")))
        ws_inf.cell(r, 9, int(cov.get("stale_observation_count") or 0))
        ws_inf.cell(r, 10, float(Decimal(fb["personal_inflation_pct"])) if fb.get("personal_inflation_pct") is not None else None)
        ws_inf.cell(r, 11, float(Decimal(fb["purchasing_power_change_pct"])) if fb.get("purchasing_power_change_pct") is not None else None)
        r += 1
        if attr:
            set_text_cell(
                ws_inf,
                r,
                1,
                f"Attribution Reconciliation: Actual Spend Change {attr.get('actual_matched_spend_change', '0.00')} = "
                f"Price {attr.get('pure_price_effect', '0.00')} + Quantity {attr.get('consumption_quantity_effect', '0.00')} + "
                f"Interaction {attr.get('price_quantity_interaction_effect', '0.00')} "
                f"(Reconciled: {attr.get('expenditure_decomposition_reconciled', True)})",
            )
            r += 1
        r += 1

        _write_table_header(ws_inf, r, ["Category", "Baseline Cost", "Current Cost", "Monetary Change", "Inflation %", "Category Coverage %"])
        hdr_r = r
        r += 1
        start_r = r
        for c in mdata["by_category"]:
            set_text_cell(ws_inf, r, 1, c["category"])
            ws_inf.cell(r, 2, float(Decimal(c["baseline_cost"])))
            ws_inf.cell(r, 3, float(Decimal(c["current_cost"])))
            ws_inf.cell(r, 4, float(Decimal(c["monetary_change"])))
            ws_inf.cell(r, 5, float(Decimal(c["inflation_pct"])) if c["inflation_pct"] is not None else None)
            ws_inf.cell(r, 6, float(Decimal(c["category_spend_coverage_pct"])) if c.get("category_spend_coverage_pct") is not None else None)
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Fixed-Basket Cost ({mkt_lbl})"
            bc.add_data(Reference(ws_inf, min_col=2, max_col=3, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_inf, min_col=1, min_row=start_r, max_row=end_r))
            ws_inf.add_chart(bc, f"H{hdr_r}")
        r += 2

        timeline = mdata.get("basket_timeline") or []
        if timeline:
            set_text_cell(ws_inf, r, 1, f"Historical Basket Timeline — {mkt_lbl}").font = _BOLD_FONT
            r += 1
            _write_table_header(
                ws_inf,
                r,
                ["Period", "Basket Cost", "Index (Base=100)", "Fresh Items", "Carried-Forward Items", "Max Carried-Forward Age (d)", "Freshness Status"],
            )
            tl_hdr_r = r
            r += 1
            tl_start_r = r
            for pt in timeline[:120]:
                set_text_cell(ws_inf, r, 1, str(pt["period"]))
                ws_inf.cell(r, 2, float(Decimal(pt["basket_cost"])))
                ws_inf.cell(r, 3, float(Decimal(pt["index_base_100"])) if pt.get("index_base_100") is not None else None)
                ws_inf.cell(r, 4, int(pt.get("fresh_items_observed") or 0))
                ws_inf.cell(r, 5, int(pt.get("carried_forward_items") or 0))
                ws_inf.cell(r, 6, int(pt.get("max_carried_forward_age_days") or 0))
                set_text_cell(ws_inf, r, 7, str(pt.get("freshness_status") or ""))
                r += 1
            tl_end_r = r - 1
            if tl_end_r > tl_start_r:
                lc = LineChart()
                lc.title = f"Basket Cost Timeline ({mkt_lbl})"
                lc.add_data(Reference(ws_inf, min_col=2, max_col=2, min_row=tl_hdr_r, max_row=tl_end_r), titles_from_data=True)
                lc.set_categories(Reference(ws_inf, min_col=1, min_row=tl_start_r, max_row=tl_end_r))
                ws_inf.add_chart(lc, f"I{tl_hdr_r}")
            r += 2

    all_sf = inf_data.get("shrinkflation_alerts") or []
    if all_sf:
        set_text_cell(ws_inf, r, 1, "Possible Shrinkflation Alerts (Observed Size Reduction)").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_inf, r, ["Product", "Country", "Currency", "Baseline Qty", "Current Qty", "Unit", "Size Change %", "Unit Price %", "Baseline Tx", "Current Ref"])
        r += 1
        for sf in all_sf[:500]:
            set_text_cell(ws_inf, r, 1, str(sf["display_name"]))
            set_text_cell(ws_inf, r, 2, str(sf["country"]))
            set_text_cell(ws_inf, r, 3, str(sf["currency"]))
            ws_inf.cell(r, 4, float(Decimal(sf["baseline_package_qty"])))
            ws_inf.cell(r, 5, float(Decimal(sf["current_package_qty"])))
            set_text_cell(ws_inf, r, 6, str(sf["base_unit"]))
            ws_inf.cell(r, 7, float(Decimal(sf["size_change_pct"])))
            ws_inf.cell(r, 8, float(Decimal(sf["unit_price_increase_pct"])) if sf.get("unit_price_increase_pct") is not None else None)
            set_text_cell(ws_inf, r, 9, str(sf["baseline_tx_id"]))
            set_text_cell(ws_inf, r, 10, str(sf.get("current_tx_id") or sf.get("current_quote_id") or ""))
            r += 1
        if len(all_sf) > 500:
            set_text_cell(ws_inf, r, 1, f"Truncated: showing first 500 of {len(all_sf)} shrinkflation alerts (full list in JSON).")
            r += 1
        r += 2

    all_geo = inf_data.get("geographic_price_differences") or []
    if all_geo:
        set_text_cell(ws_inf, r, 1, "Cross-Country Price Comparisons").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_inf, r, ["Product", "Unit", "Country", "Currency", "Latest Unit Price", "Observed Date", "Disclosed Converted Price"])
        r += 1
        for geo in all_geo[:200]:
            conv_map = {}
            conv = geo.get("optional_converted_comparison")
            if conv:
                for ce in conv.get("entries") or []:
                    conv_map[ce["country"]] = f"{ce['converted_unit_price']} {ce['target_currency']} (FX {ce['fx_rate_used']} @ {ce['fx_as_of']})"
            for ne in geo.get("native_currency_prices") or []:
                set_text_cell(ws_inf, r, 1, str(geo["display_name"]))
                set_text_cell(ws_inf, r, 2, str(geo["base_unit"]))
                set_text_cell(ws_inf, r, 3, str(ne["country"]))
                set_text_cell(ws_inf, r, 4, str(ne["currency"]))
                ws_inf.cell(r, 5, float(Decimal(ne["latest_unit_price"])))
                set_text_cell(ws_inf, r, 6, str(ne["observed_date"]))
                set_text_cell(ws_inf, r, 7, conv_map.get(ne["country"], "Not converted"))
                r += 1
        r += 2

    all_gi = inf_data.get("goal_repricing_impacts") or []
    if all_gi:
        set_text_cell(ws_inf, r, 1, "Savings Goal Repricing Impacts (Advisory)").font = _BOLD_FONT
        r += 1
        _write_table_header(
            ws_inf,
            r,
            ["Goal", "Currency", "Original Target", "Revised Target", "Price Difference", "Diff %", "Allocated", "Remaining (Rev)", "Orig Cycles", "Rev Cycles", "Contrib to Keep Timeline", "Source"],
        )
        r += 1
        for gi in all_gi[:200]:
            set_text_cell(ws_inf, r, 1, str(gi["name"]))
            set_text_cell(ws_inf, r, 2, str(gi["currency"]))
            ws_inf.cell(r, 3, float(Decimal(gi["original_target"])))
            ws_inf.cell(r, 4, float(Decimal(gi["revised_target"])))
            ws_inf.cell(r, 5, float(Decimal(gi["price_difference"])))
            ws_inf.cell(r, 6, float(Decimal(gi["price_difference_pct"])) if gi.get("price_difference_pct") is not None else None)
            ws_inf.cell(r, 7, float(Decimal(gi["allocated_savings"])))
            ws_inf.cell(r, 8, float(Decimal(gi["remaining_amount_revised"])) if gi.get("remaining_amount_revised") is not None else None)
            ws_inf.cell(r, 9, gi["cycles_needed_original"])
            ws_inf.cell(r, 10, gi["cycles_needed_revised"])
            ws_inf.cell(
                r,
                11,
                float(Decimal(gi["contribution_required_to_maintain_timeline"]))
                if gi.get("contribution_required_to_maintain_timeline") is not None
                else None,
            )
            set_text_cell(ws_inf, r, 12, str(gi["repricing_source"]))
            r += 1
        r += 2

    # Sheet 6: Budgets + Summary + Category Progress Table + Native BarChart
    ws_bud = wb.create_sheet("5 Budgets")
    r = 1
    for ccy, cdata in sorted((feats["5_budget_recommendations"].get("currencies") or {}).items()):
        if cdata.get("status") != "ok":
            set_text_cell(ws_bud, r, 1, f"Budget Recommendations ({ccy}) — {cdata.get('message', 'Insufficient data')}").font = _BOLD_FONT
            r += 2
            continue
        fnd = cdata.get("funding") or {}
        als = cdata.get("allocation_summary") or {}
        tot = cdata.get("totals") or {}
        cb = cdata.get("cycle_boundaries") or {}
        dc = cdata.get("data_completeness") or {}
        set_text_cell(ws_bud, r, 1, f"Advisory Budget Summary — {cdata['target_cycle']} ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_bud, r, ["Metric", "Value", "Notes / Basis"])
        r += 1
        bud_summary_rows = [
            ("Actual Verified Cycle Income", float(Decimal(fnd.get("actual_verified_cycle_income", "0.00"))), f"Regular: {fnd.get('actual_regular_allowance_received', '0.00')} | Additional: {fnd.get('actual_additional_income_received', '0.00')} | Gifts (sep): {fnd.get('actual_monetary_gifts_received', '0.00')}"),
            ("Available Cycle Funding", float(Decimal(fnd["available_funding_for_budget"])) if fnd.get("available_funding_for_budget") is not None else None, f"{fnd.get('funding_basis', 'unknown')} (projected={fnd.get('funding_is_projected', False)})"),
            ("Existing Unallocated Funds", float(Decimal(fnd["existing_unallocated_funds"])) if fnd.get("existing_unallocated_funds") is not None else None, f"Held Excl: {fnd.get('held_third_party_funds_excluded', '0.00')} | Earmarked Savings: {fnd.get('existing_savings_allocations_earmarked', '0.00')}"),
            ("Essential Need / Feasible", float(Decimal(als.get("unconstrained_essential_need", "0.00"))), f"Feasible: {als.get('feasible_essential_allocation', '0.00')} | Essential Deficit: {als.get('essential_deficit', '0.00')}"),
            ("Discretionary Need / Feasible", float(Decimal(als.get("unconstrained_discretionary_need", "0.00"))), f"Feasible: {als.get('feasible_discretionary_allocation', '0.00')} | Unfunded: {als.get('unfunded_discretionary_shortfall', '0.00')}"),
            ("Debt Due in Cycle", float(Decimal(als.get("unconstrained_debt_due", "0.00"))), f"Feasible: {als.get('feasible_debt_allocation', '0.00')} | Unpaid Due: {cdata.get('debt_repayments_due_in_cycle', '0.00')}"),
            ("Planned Savings Contributions", float(Decimal(als.get("unconstrained_savings_planned", "0.00"))), f"Recommended: {als.get('feasible_savings_allocation', '0.00')} | Unfunded: {als.get('unfunded_savings_shortfall', '0.00')}"),
            ("Total Unfunded Shortfall", float(Decimal(als.get("total_unfunded_shortfall", "0.00"))), f"Unallocated Cycle Funds: {als.get('unallocated_cycle_funds') if als.get('unallocated_cycle_funds') is not None else 'Unknown'}"),
            ("Aggregate Net Budget Balance", float(Decimal(tot.get("aggregate_net_budget_balance", "0.00"))), f"Sum Category Remaining: {tot.get('sum_category_remaining_budgets', '0.00')} | Sum Category Overspent: {tot.get('sum_category_overspent', '0.00')}"),
            ("Cycle Window & Completeness", f"{cb.get('start_date', '')} to {cb.get('end_date', '')} ({cdata['income_cycle_days']}d)", f"Boundary: {cb.get('boundary_status', '')} | Data: {dc.get('status', 'unknown')} ({dc.get('prior_completed_full_cycles', 0)} prior cycles)"),
        ]
        for m_lbl, m_val, m_note in bud_summary_rows:
            set_text_cell(ws_bud, r, 1, m_lbl)
            if isinstance(m_val, (int, float)):
                ws_bud.cell(r, 2, m_val)
            elif m_val is not None:
                set_text_cell(ws_bud, r, 2, str(m_val))
            set_text_cell(ws_bud, r, 3, m_note)
            r += 1
        r += 1

        set_text_cell(ws_bud, r, 1, f"Advisory Budgets vs Actual ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(
            ws_bud,
            r,
            [
                "Category",
                "Effective Budget",
                "Actual Spend",
                "Recommended Budget",
                "Owner Approved",
                "Upcoming Commitments",
                "Remaining",
                "Uncommitted Remaining",
                "Overspent",
                "Utilization %",
                "Source",
                "Tier",
                "Status",
            ],
        )
        hdr_r = r
        r += 1
        start_r = r
        for c in cdata["categories"][:500]:
            set_text_cell(ws_bud, r, 1, c["category"])
            ws_bud.cell(r, 2, float(Decimal(c["effective_budget"])))
            ws_bud.cell(r, 3, float(Decimal(c["actual_spend"])))
            ws_bud.cell(r, 4, float(Decimal(c["recommended_budget"])))
            ws_bud.cell(r, 5, float(Decimal(c["owner_approved_budget"])) if c.get("has_owner_approved_budget") and c["owner_approved_budget"] is not None else None)
            ws_bud.cell(r, 6, float(Decimal(c.get("upcoming_commitments", "0.00"))))
            ws_bud.cell(r, 7, float(Decimal(c["remaining_budget"])))
            ws_bud.cell(r, 8, float(Decimal(c.get("uncommitted_remaining", c["remaining_budget"]))))
            ws_bud.cell(r, 9, float(Decimal(c["overspent_amount"])))
            ws_bud.cell(r, 10, float(Decimal(c["utilization_pct"])) if c.get("utilization_pct") is not None else None)
            set_text_cell(ws_bud, r, 11, str(c.get("effective_budget_source", "recommended")))
            set_text_cell(ws_bud, r, 12, str(c.get("priority_tier", "")))
            set_text_cell(ws_bud, r, 13, c["status"])
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Budget vs Actual ({ccy})"
            bc.add_data(Reference(ws_bud, min_col=2, max_col=4, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_bud, min_col=1, min_row=start_r, max_row=end_r))
            ws_bud.add_chart(bc, f"O{hdr_r}")
        r += 2

    # Sheet 7: Anomalies (summary + bounded detail table safely under row limits at 800k scale)
    ws_an = wb.create_sheet("6 Anomalies")
    an_rep = feats["6_anomaly_detection"]
    an_sum = an_rep.get("summary") or {}
    an_sev = an_sum.get("by_severity") or {}
    an_rule = an_sum.get("by_rule") or {}
    an_rev = an_sum.get("by_review_category") or {}
    r_an = 1
    set_text_cell(ws_an, r_an, 1, "Financial Anomaly Detection — Review Candidates (Not Fraud Determination)").font = _TITLE_FONT
    r_an += 1
    set_text_cell(ws_an, r_an, 1, str(an_rep.get("disclaimer") or ""))
    r_an += 1
    _write_table_header(ws_an, r_an, ["Metric", "Value"])
    r_an += 1
    an_cov = an_sum.get("detection_coverage") or {}
    ex_cov = an_cov.get("exact_evidence_detection") or {}
    mw_cov = an_cov.get("merchant_window_heuristic") or {}
    cov_str = (
        f"Exact evidence: {'unbounded' if not ex_cov.get('bounded') else 'bounded'} "
        f"(bank_refs={ex_cov.get('unique_bank_references_tracked', 0)}, "
        f"receipts={ex_cov.get('unique_receipt_numbers_tracked', 0)}, "
        f"hashes={ex_cov.get('unique_evidence_hashes_tracked', 0)}); "
        f"Merchant LRU: max={mw_cov.get('max_active_windows_per_scope', 4096)}/scope, "
        f"evictions={mw_cov.get('evicted_merchant_windows', 0)}, "
        f"returning_txs={mw_cov.get('evicted_merchant_returns', 0)}"
    ) if an_cov else "Not reported"
    summary_rows = [
        ("As-Of Date", str(an_rep.get("as_of_date") or "")),
        ("Evaluation Mode", str(an_rep.get("evaluation_mode") or "point_in_time")),
        ("Total Unique Anomalies", str(an_sum.get("total_alerts", 0))),
        ("Unresolved Review Count", str(an_sum.get("unresolved_alerts", an_sum.get("total_alerts", 0)))),
        ("Confirmed Legitimate", str(an_rev.get("confirmed_legitimate", 0))),
        ("False Positive / Dismissed", str(an_rev.get("false_positive", 0))),
        ("Owner-Confirmed Issues", str(an_rev.get("confirmed_issue", 0))),
        ("Alerts Returned", str(an_sum.get("alerts_returned", 0))),
        ("Alerts Truncated (Display Cap)", str(bool(an_sum.get("alerts_truncated", False)))),
        ("Detection Coverage", _clip_excel_text(cov_str)),
        ("Severity Breakdown", ", ".join(f"{k}: {v}" for k, v in sorted(an_sev.items())) or "none"),
        ("Rule Breakdown", ", ".join(f"{k}: {v}" for k, v in sorted(an_rule.items())) or "none"),
        ("Warnings & Limitations", _clip_excel_text(" | ".join(list(an_rep.get("warnings") or []) + list(an_rep.get("limitations") or [])) or "None")),
    ]
    for k_lbl, v_txt in summary_rows:
        set_text_cell(ws_an, r_an, 1, k_lbl)
        set_text_cell(ws_an, r_an, 2, v_txt)
        r_an += 1
    r_an += 1

    _write_table_header(
        ws_an,
        r_an,
        ["Alert ID", "Severity", "Rule", "Tx ID", "Date", "Currency", "Amount", "Review Status", "Review Category", "Evidence Ref", "Explanation"],
    )
    r_an += 1
    all_alerts = an_rep.get("alerts") or []
    max_excel_alerts = 5000
    for a in all_alerts[:max_excel_alerts]:
        ev = a.get("evidence_ref") or {}
        ev_txt = str(ev.get("html_proof_rel") or ev.get("workbook_rel") or "aggregate")
        set_text_cell(ws_an, r_an, 1, a["alert_id"])
        set_text_cell(ws_an, r_an, 2, a["severity"])
        set_text_cell(ws_an, r_an, 3, a["rule"])
        set_text_cell(ws_an, r_an, 4, a["transaction_id"])
        set_text_cell(ws_an, r_an, 5, a["local_date"])
        set_text_cell(ws_an, r_an, 6, a["currency"])
        ws_an.cell(r_an, 7, float(Decimal(a["amount"])))
        set_text_cell(ws_an, r_an, 8, str(a.get("review_status", "pending_review")))
        set_text_cell(ws_an, r_an, 9, str(a.get("review_category", "unresolved")))
        set_text_cell(ws_an, r_an, 10, ev_txt)
        set_text_cell(ws_an, r_an, 11, a["explanation"])
        r_an += 1
    if len(all_alerts) > max_excel_alerts or an_sum.get("alerts_truncated"):
        set_text_cell(
            ws_an,
            r_an,
            1,
            f"Truncated: showing {min(len(all_alerts), max_excel_alerts)} of "
            f"{an_sum.get('total_alerts', len(all_alerts))} total unique alerts (exact summary counts above).",
        )

    # Sheet 8: Travel (Countries, Confirmed Trips, Cumulative Trip Curves, Categories, Daily, Disclosures & Optional FX)
    _write_travel_excel_sheet(wb.create_sheet("7 Travel"), feats["7_travel_expenditure_analysis"])

    # Sheet 9: Financial Forecast & Runway + Native LineChart with Zero-Balance Reference Line
    _write_financial_forecast_excel_sheet(wb.create_sheet("8 Financial Forecast"), feats["8_financial_forecasting"])

    # Sheet 10: Debt Intelligence & Settlement History + BarChart
    _write_debt_excel_sheet(wb.create_sheet("9 Debt Intelligence"), feats["9_debt_intelligence"])

    # Sheet 11: Savings Goals + BarChart
    _write_savings_goals_excel_sheet(wb.create_sheet("10 Savings Goals"), feats["10_savings_goals"])

    atomic_save_workbook(wb, output_path)
    wb.close()
    return output_path


def export_full_report_bundle(
    report: Dict[str, Any],
    output_dir: Path,
    *,
    stem: str = "Financial_Intelligence_Report",
) -> Dict[str, str]:
    """Export JSON, self-contained HTML+SVG, and derived Excel+Charts report bundle."""
    output_dir.mkdir(parents=True, exist_ok=True)
    json_p = output_dir / f"{stem}.json"
    html_p = output_dir / f"{stem}.html"
    xlsx_p = output_dir / f"{stem}.xlsx"
    atomic_write_json(json_p, report)
    export_intelligence_html_report(report, html_p)
    export_intelligence_excel_report(report, xlsx_p)
    return {
        "json_path": str(json_p),
        "html_path": str(html_p),
        "xlsx_path": str(xlsx_p),
    }

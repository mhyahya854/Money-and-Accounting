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
    delayed_income_days: int = 0,
    unexpected_expenditure: Optional[Dict[str, Decimal | str]] = None,
    max_drilldown_refs: Optional[int] = 500,
    interval: str = "month",
    forecast_days_override: Optional[int] = None,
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
    inflation = analyze_personal_inflation(
        dataset, country=country, currency=currency, max_detail_items=max_drilldown_refs
    )
    debts = analyze_debts(dataset, currency=currency)
    budgets = recommend_budgets(
        dataset,
        subscription_report=subs_for_currency_models,
        inflation_report=inflation,
        debt_report=debts,
        currency=currency,
        target_cycle=income_cycle,
    )
    anomalies = detect_anomalies(
        dataset,
        subscription_report=subscriptions,
        currency=currency,
        account_id=account_id,
    )
    travel = analyze_travel_expenditure(
        dataset,
        country=country,
        currency=currency,
        start_date=start_date,
        end_date=end_date,
    )
    fin_forecast = forecast_financial_position(
        dataset,
        spending_forecast_report=spending_forecast,
        subscription_report=subs_for_currency_models,
        inflation_report=inflation,
        debt_report=debts,
        currency=currency,
        horizon_cycles=horizon_cycles,
        delayed_income_days=delayed_income_days,
        unexpected_expenditure=unexpected_expenditure,
    )
    goals = analyze_savings_goals(
        dataset,
        inflation_report=inflation,
        budget_report=budgets,
        financial_forecast_report=fin_forecast,
        currency=currency,
    )

    return {
        "ok": len(dataset.scan_errors) == 0,
        "report_type": "money_and_accounting_financial_intelligence",
        "as_of_date": dataset.as_of_date.isoformat(),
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
    if min_v < 0 < max_v:
        _, zy = _xy(0, 0.0)
        parts.append(f'<line x1="{left_pad}" y1="{zy:.1f}" x2="{left_pad + plot_w}" y2="{zy:.1f}" stroke="#b91c1c" stroke-width="1" stroke-dasharray="3,3"/>')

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
        tgt_f = max(_to_float_safe(tgt_v), 0.01)
        fill_frac = min(1.0, max(0.0, cur_f / tgt_f))
        short_lbl = lbl if len(lbl) <= 23 else lbl[:20] + "..."
        parts.append(
            f'<text x="{left_pad - 8}" y="{y + 16}" text-anchor="end" font-family="Segoe UI, Arial, sans-serif" font-size="11" fill="#334e68">{html.escape(short_lbl)}</text>'
        )
        parts.append(f'<rect x="{left_pad}" y="{y + 4}" width="{bar_w}" height="18" fill="#e2e8f0" rx="4"/>')
        parts.append(f'<rect x="{left_pad}" y="{y + 4}" width="{bar_w * fill_frac:.1f}" height="18" fill="{col}" rx="4"/>')
        parts.append(
            f'<text x="{left_pad + bar_w + 8}" y="{y + 16}" font-family="Segoe UI, Arial, sans-serif" font-size="10.5" fill="#102a43">'
            f'{html.escape(cur_v)} / {html.escape(tgt_v)} {html.escape(currency)} ({html.escape(pct_s)}%)</text>'
        )
    parts.append("</svg>")
    return "\n".join(parts)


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
    for mkt_lbl, mdata in sorted((inf.get("markets") or {}).items()):
        fb = mdata["fixed_basket"]
        cov = mdata["coverage"]
        inf_html.append(
            f"<h3>{html.escape(mkt_lbl)} — Basket: {fb['baseline_cost']} → {fb['current_cost']} "
            f"(Inflation: {fb['personal_inflation_pct'] or 'N/A'}%, Purchasing Power: {fb['purchasing_power_change_pct'] or 'N/A'}%, "
            f"Coverage: {cov['status']} {cov['matched_items']}/{cov['total_baseline_items']})</h3>"
        )
        ch = ((inf.get("charts") or {}).get(mkt_lbl) or {}).get("comparable_basket_comparison") or {}
        if ch.get("basket_costs"):
            inf_html.append(render_svg_bar_chart(ch["title"], ch["periods"], ch["basket_costs"], currency=mdata["currency"], bar_color="#B45309", keep_tail=True))
    sections.append("\n".join(inf_html))

    # 5. Budget Recommendations
    bud = feats["5_budget_recommendations"]
    bud_html = ["<h2>5. Budget Recommendations <span class='badge advisory'>ADVISORY ONLY</span></h2>"]
    for ccy, cdata in sorted((bud.get("currencies") or {}).items()):
        if cdata.get("status") != "ok":
            continue
        ch = ((bud.get("charts") or {}).get(ccy) or {}).get("budget_progress") or {}
        rows = []
        for cat in cdata["categories"]:
            col = "#BE123C" if cat["status"] == "overspent" else ("#B45309" if cat["status"] == "near_limit" else "#047857")
            rows.append((cat["category"], cat["actual_spend"], cat["effective_budget"], cat["utilization_pct"] or "0", col))
        if rows:
            bud_html.append(render_svg_progress_bars(ch.get("title", f"Budget Progress ({ccy})"), rows, currency=ccy))
    sections.append("\n".join(bud_html))

    # 6. Anomaly Detection
    an = feats["6_anomaly_detection"]
    an_html = [
        "<h2>6. Financial Anomaly Detection <span class='badge advisory'>REVIEW ALERTS</span></h2>",
        f"<p><em>{html.escape(an['disclaimer'])}</em> Total alerts: <strong>{an['summary']['total_alerts']}</strong></p>",
    ]
    if an["alerts"]:
        an_html.append("<table><tr><th>ID</th><th>Severity</th><th>Rule</th><th>Tx</th><th>Date</th><th>Amount</th><th>Explanation</th></tr>")
        for a in an["alerts"][:100]:
            an_html.append(
                f"<tr><td>{html.escape(a['alert_id'])}</td><td>{html.escape(a['severity'])}</td>"
                f"<td>{html.escape(a['rule'])}</td><td>{html.escape(a['transaction_id'])}</td>"
                f"<td>{html.escape(a['local_date'])}</td><td>{html.escape(a['amount'])} {html.escape(a['currency'])}</td>"
                f"<td>{html.escape(a['explanation'])}</td></tr>"
            )
        an_html.append("</table>")
    sections.append("\n".join(an_html))

    # 7. Travel Expenditure Analysis
    tr = feats["7_travel_expenditure_analysis"]
    tr_html = ["<h2>7. Travel Expenditure Analysis <span class='badge actual'>VERIFIED LOCATION</span></h2>"]
    for ccy, ch in sorted(((tr.get("charts") or {}).get("country_comparison_by_currency") or {}).items()):
        tr_html.append(render_svg_bar_chart(ch["title"], ch["countries"], ch["personal_net_values"], currency=ccy, bar_color="palette"))
    sections.append("\n".join(tr_html))

    # 8. Financial Forecasting & Runway
    ff = feats["8_financial_forecasting"]
    ff_html = ["<h2>8. Financial Forecasting &amp; Cash Runway <span class='badge forecast'>PROJECTION</span></h2>"]
    for ccy, cdata in sorted((ff.get("currencies") or {}).items()):
        exp = cdata["scenarios"]["expected"]
        ff_html.append(
            f"<h3>{html.escape(ccy)} — Starting Spendable: {cdata['starting_position']['starting_spendable_balance']} | "
            f"Runway (No New Income): {exp['runway_days_without_new_income']} days | "
            f"End Balance (Expected): {exp['final_projected_balance']}</h3>"
        )
        ch = ((ff.get("charts") or {}).get(ccy) or {}).get("balance_projection_runway") or {}
        if ch.get("dates"):
            ff_html.append(
                render_svg_line_chart(
                    ch["title"],
                    ch["dates"],
                    [
                        ("Expected", ch["expected_balances"], "#1D4ED8", False),
                        ("Lower Spending", ch["lower_spending_balances"], "#047857", True),
                        ("Higher Spending", ch["higher_spending_balances"], "#BE123C", True),
                    ],
                    currency=ccy,
                )
            )
    sections.append("\n".join(ff_html))

    # 9. Debt Intelligence
    db = feats["9_debt_intelligence"]
    db_html = ["<h2>9. Debt Intelligence <span class='badge actual'>OBLIGATIONS</span></h2>"]
    for ccy, cdata in sorted((db.get("currencies") or {}).items()):
        s = cdata["summary"]
        db_html.append(
            f"<h3>{html.escape(ccy)} — Owed to Owner: {s['owed_to_owner_open']} | Owner Owes: {s['owner_owes_open']} | "
            f"Held for Others: {s['held_funds_for_others_open']} | Overdue Count: {s['overdue_count']}</h3>"
        )
        ch = ((db.get("charts") or {}).get(ccy) or {}).get("debt_position_summary") or {}
        if ch.get("labels"):
            db_html.append(render_svg_bar_chart(ch["title"], ch["labels"], ch["values"], currency=ccy, bar_color="palette"))
    sections.append("\n".join(db_html))

    # 10. Savings Goals
    sg = feats["10_savings_goals"]
    sg_html = ["<h2>10. Savings Goals <span class='badge advisory'>OWNER TARGETS</span></h2>"]
    for ccy, cdata in sorted((sg.get("currencies") or {}).items()):
        if not cdata["goals"]:
            continue
        rows = [
            (g["name"], g["allocated_amount"], g["target_amount"], g["progress_pct"] or "0", "#1D4ED8")
            for g in cdata["goals"]
        ]
        sg_html.append(render_svg_progress_bars(f"Savings Goals Progress ({ccy})", rows, currency=ccy))
    sections.append("\n".join(sg_html))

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
  <strong>Historical Excluded (&lt;2026-12-21):</strong> {report['historical_transactions_excluded']} &nbsp;|&nbsp;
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

    # Sheet 5: Personal Inflation + BarChart
    ws_inf = wb.create_sheet("4 Personal Inflation")
    r = 1
    for mkt_lbl, mdata in sorted((feats["4_personal_inflation"].get("markets") or {}).items()):
        set_text_cell(ws_inf, r, 1, f"Personal Fixed-Basket Comparison — {mkt_lbl}").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_inf, r, ["Category", "Baseline Cost", "Current Cost", "Monetary Change", "Inflation %"])
        hdr_r = r
        r += 1
        start_r = r
        for c in mdata["by_category"]:
            set_text_cell(ws_inf, r, 1, c["category"])
            ws_inf.cell(r, 2, float(Decimal(c["baseline_cost"])))
            ws_inf.cell(r, 3, float(Decimal(c["current_cost"])))
            ws_inf.cell(r, 4, float(Decimal(c["monetary_change"])))
            ws_inf.cell(r, 5, float(Decimal(c["inflation_pct"])) if c["inflation_pct"] is not None else 0.0)
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Fixed-Basket Cost ({mkt_lbl})"
            bc.add_data(Reference(ws_inf, min_col=2, max_col=3, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_inf, min_col=1, min_row=start_r, max_row=end_r))
            ws_inf.add_chart(bc, f"G{hdr_r}")
        r += 2

    # Sheet 6: Budgets + BarChart
    ws_bud = wb.create_sheet("5 Budgets")
    r = 1
    for ccy, cdata in sorted((feats["5_budget_recommendations"].get("currencies") or {}).items()):
        if cdata.get("status") != "ok":
            continue
        set_text_cell(ws_bud, r, 1, f"Advisory Budgets vs Actual ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_bud, r, ["Category", "Recommended", "Actual", "Remaining", "Overspent", "Status"])
        hdr_r = r
        r += 1
        start_r = r
        for c in cdata["categories"]:
            set_text_cell(ws_bud, r, 1, c["category"])
            ws_bud.cell(r, 2, float(Decimal(c["effective_budget"])))
            ws_bud.cell(r, 3, float(Decimal(c["actual_spend"])))
            ws_bud.cell(r, 4, float(Decimal(c["remaining_budget"])))
            ws_bud.cell(r, 5, float(Decimal(c["overspent_amount"])))
            set_text_cell(ws_bud, r, 6, c["status"])
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Budget vs Actual ({ccy})"
            bc.add_data(Reference(ws_bud, min_col=2, max_col=3, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_bud, min_col=1, min_row=start_r, max_row=end_r))
            ws_bud.add_chart(bc, f"H{hdr_r}")
        r += 2

    # Sheet 7: Anomalies (bounded to keep derived Excel fast & safely under row limits at 800k scale)
    ws_an = wb.create_sheet("6 Anomalies")
    _write_table_header(ws_an, 1, ["Alert ID", "Severity", "Rule", "Tx ID", "Date", "Currency", "Amount", "Explanation", "Review Status"])
    all_alerts = feats["6_anomaly_detection"].get("alerts") or []
    max_excel_alerts = 5000
    for idx, a in enumerate(all_alerts[:max_excel_alerts], start=2):
        set_text_cell(ws_an, idx, 1, a["alert_id"])
        set_text_cell(ws_an, idx, 2, a["severity"])
        set_text_cell(ws_an, idx, 3, a["rule"])
        set_text_cell(ws_an, idx, 4, a["transaction_id"])
        set_text_cell(ws_an, idx, 5, a["local_date"])
        set_text_cell(ws_an, idx, 6, a["currency"])
        ws_an.cell(idx, 7, float(Decimal(a["amount"])))
        set_text_cell(ws_an, idx, 8, a["explanation"])
        set_text_cell(ws_an, idx, 9, a["review_status"])
    if len(all_alerts) > max_excel_alerts:
        set_text_cell(
            ws_an,
            max_excel_alerts + 2,
            1,
            f"Truncated: showing first {max_excel_alerts} of {len(all_alerts)} alerts (full list in JSON report).",
        )

    # Sheet 8: Travel + BarChart per currency
    ws_tr = wb.create_sheet("7 Travel")
    r = 1
    for ccy, ch in sorted(((feats["7_travel_expenditure_analysis"].get("charts") or {}).get("country_comparison_by_currency") or {}).items()):
        set_text_cell(ws_tr, r, 1, f"Spending by Physical Country ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_tr, r, ["Country", "Personal Net Spend", "Daily Average"])
        hdr_r = r
        r += 1
        start_r = r
        for ct, tot_v, day_v in zip(ch["countries"], ch["personal_net_values"], ch["daily_average_values"]):
            set_text_cell(ws_tr, r, 1, ct)
            ws_tr.cell(r, 2, float(Decimal(tot_v)))
            ws_tr.cell(r, 3, float(Decimal(day_v)))
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Country Spend ({ccy})"
            bc.add_data(Reference(ws_tr, min_col=2, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_tr, min_col=1, min_row=start_r, max_row=end_r))
            ws_tr.add_chart(bc, f"E{hdr_r}")
        r += 2

    # Sheet 9: Financial Forecast & Runway + LineChart
    ws_ff = wb.create_sheet("8 Financial Forecast")
    r = 1
    for ccy, cdata in sorted((feats["8_financial_forecasting"].get("currencies") or {}).items()):
        ch = ((feats["8_financial_forecasting"].get("charts") or {}).get(ccy) or {}).get("balance_projection_runway") or {}
        if not ch.get("dates"):
            continue
        set_text_cell(ws_ff, r, 1, f"Balance Projection & Runway ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_ff, r, ["Date", "Expected Balance", "Lower-Spend Balance", "Higher-Spend Balance"])
        hdr_r = r
        r += 1
        start_r = r
        for dt_s, eb, lb, hb in zip(ch["dates"], ch["expected_balances"], ch["lower_spending_balances"], ch["higher_spending_balances"]):
            set_text_cell(ws_ff, r, 1, dt_s)
            ws_ff.cell(r, 2, float(Decimal(eb)))
            ws_ff.cell(r, 3, float(Decimal(lb)))
            ws_ff.cell(r, 4, float(Decimal(hb)))
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            lc = LineChart()
            lc.title = f"Balance Projection ({ccy})"
            lc.add_data(Reference(ws_ff, min_col=2, max_col=4, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            lc.set_categories(Reference(ws_ff, min_col=1, min_row=start_r, max_row=end_r))
            ws_ff.add_chart(lc, f"F{hdr_r}")
        r += 2

    # Sheet 10: Debt Intelligence + BarChart
    ws_db = wb.create_sheet("9 Debt Intelligence")
    r = 1
    for ccy, cdata in sorted((feats["9_debt_intelligence"].get("currencies") or {}).items()):
        ch = ((feats["9_debt_intelligence"].get("charts") or {}).get(ccy) or {}).get("debt_position_summary") or {}
        set_text_cell(ws_db, r, 1, f"Debt & Obligation Position ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_db, r, ["Metric", "Amount"])
        hdr_r = r
        r += 1
        start_r = r
        for lbl, val in zip(ch.get("labels", []), ch.get("values", [])):
            set_text_cell(ws_db, r, 1, lbl)
            ws_db.cell(r, 2, float(Decimal(val)))
            r += 1
        end_r = r - 1
        if end_r >= start_r:
            bc = BarChart()
            bc.title = f"Debt Summary ({ccy})"
            bc.add_data(Reference(ws_db, min_col=2, min_row=hdr_r, max_row=end_r), titles_from_data=True)
            bc.set_categories(Reference(ws_db, min_col=1, min_row=start_r, max_row=end_r))
            ws_db.add_chart(bc, f"D{hdr_r}")
        r += 2

    # Sheet 11: Savings Goals + BarChart
    ws_sg = wb.create_sheet("10 Savings Goals")
    r = 1
    for ccy, cdata in sorted((feats["10_savings_goals"].get("currencies") or {}).items()):
        if not cdata["goals"]:
            continue
        set_text_cell(ws_sg, r, 1, f"Savings Goals ({ccy})").font = _BOLD_FONT
        r += 1
        _write_table_header(ws_sg, r, ["Goal", "Allocated", "Remaining", "Target", "Repriced Target", "Progress %", "Est. Completion"])
        hdr_r = r
        r += 1
        start_r = r
        for g in cdata["goals"]:
            set_text_cell(ws_sg, r, 1, g["name"])
            ws_sg.cell(r, 2, float(Decimal(g["allocated_amount"])))
            ws_sg.cell(r, 3, float(Decimal(g["remaining_amount"])))
            ws_sg.cell(r, 4, float(Decimal(g["target_amount"])))
            ws_sg.cell(r, 5, float(Decimal(g["repriced_target_amount"])))
            ws_sg.cell(r, 6, float(Decimal(g["progress_pct"] or "0")))
            set_text_cell(ws_sg, r, 7, g["estimated_completion_date"] or "N/A")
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
            ws_sg.add_chart(bc, f"I{hdr_r}")
        r += 2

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

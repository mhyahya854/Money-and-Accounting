"""Financial Intelligence package (Features 1–10) for Money and Accounting.

All analytics operate strictly read-only on canonical individual account Excel workbooks
using exact `Decimal` arithmetic, strict currency isolation, and zero AI or internet
dependency.
"""

from .anomalies import detect_anomalies
from .budgeting import forecast_financial_position, recommend_budgets
from .dataset import (
    IntelligenceDataset,
    TxEntry,
    build_dataset_from_records,
    default_intelligence_config,
    infer_income_cycles,
    intelligence_config_path,
    load_intelligence_config,
    load_intelligence_dataset,
    save_intelligence_config,
)
from .debt_goals import (
    analyze_debts,
    analyze_savings_goals,
    upsert_savings_goal,
    validate_goal_allocations,
)
from .fava_primitives import (
    DateAndBalance,
    DateAndIntervalTotals,
    DateRange,
    DatedSpendingEvent,
    Day,
    InvalidDateRangeError,
    Month,
    Quarter,
    SerialisedTreeNode,
    SimpleCounterInventory,
    Tree,
    TreeNode,
    Week,
    Year,
    compute_cumulative_linechart,
    compute_interval_totals,
    dateranges,
    get_interval,
    interval_ends,
    path_tester,
    slice_entry_dates,
)
from .inflation import (
    analyze_personal_inflation,
    normalize_measurement,
    parse_verified_size_text,
)
from .reporting import (
    export_full_report_bundle,
    export_intelligence_excel_report,
    export_intelligence_html_report,
    generate_full_intelligence_report,
)
from .spending import analyze_spending, forecast_spending
from .subscriptions import analyze_subscriptions
from .travel_analysis import analyze_travel_expenditure

__all__ = [
    "DateAndBalance",
    "DateAndIntervalTotals",
    "DateRange",
    "DatedSpendingEvent",
    "Day",
    "IntelligenceDataset",
    "InvalidDateRangeError",
    "Month",
    "Quarter",
    "SerialisedTreeNode",
    "SimpleCounterInventory",
    "Tree",
    "TreeNode",
    "TxEntry",
    "Week",
    "Year",
    "analyze_debts",
    "analyze_personal_inflation",
    "analyze_savings_goals",
    "analyze_spending",
    "analyze_subscriptions",
    "analyze_travel_expenditure",
    "build_dataset_from_records",
    "compute_cumulative_linechart",
    "compute_interval_totals",
    "dateranges",
    "default_intelligence_config",
    "detect_anomalies",
    "export_full_report_bundle",
    "export_intelligence_excel_report",
    "export_intelligence_html_report",
    "forecast_financial_position",
    "forecast_spending",
    "generate_full_intelligence_report",
    "get_interval",
    "infer_income_cycles",
    "intelligence_config_path",
    "interval_ends",
    "load_intelligence_config",
    "load_intelligence_dataset",
    "normalize_measurement",
    "parse_verified_size_text",
    "path_tester",
    "recommend_budgets",
    "save_intelligence_config",
    "slice_entry_dates",
    "upsert_savings_goal",
    "validate_goal_allocations",
]

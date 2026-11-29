"""DuckDB queries for weekly advertising comparisons and daily trends."""

from dataclasses import dataclass
from datetime import date, timedelta

import duckdb
import pandas as pd


METRICS = (
    "spend",
    "attributed_sales",
    "roas",
    "impressions",
    "clicks",
    "ctr",
    "attributed_orders",
    "cvr",
    "aov",
)
RATIO_COMPONENTS = {
    "roas": ("attributed_sales", "spend"),
    "ctr": ("clicks", "impressions"),
    "cvr": ("attributed_orders", "clicks"),
    "aov": ("attributed_sales", "attributed_orders"),
}
ADDITIVE_METRICS = tuple(metric for metric in METRICS if metric not in RATIO_COMPONENTS)
PERIODS = ("previous", "current")


@dataclass(frozen=True)
class Report:
    week_start: date
    previous_week_start: date
    market: str
    currency: str
    attribution_window: str
    summary: pd.DataFrame
    campaigns: pd.DataFrame
    daily: pd.DataFrame
    detail: pd.DataFrame


def _ratio_columns(prefix: str = "") -> list[str]:
    return [
        f"{prefix}{numerator} / NULLIF({prefix}{denominator}, 0) AS {prefix}{name}"
        for name, (numerator, denominator) in RATIO_COMPONENTS.items()
    ]


_PERIOD_ROWS = """
    SELECT CAST(date AS DATE) AS date,
           CASE WHEN date < ? THEN 'previous' ELSE 'current' END AS week,
           campaign_id,
           campaign_name,
           impressions,
           clicks,
           CAST(spend AS DECIMAL(18, 2)) AS spend,
           attributed_orders,
           CAST(attributed_sales AS DECIMAL(18, 2)) AS attributed_sales
    FROM report_rows
"""

_WEEKLY_SUMS = ",\n               ".join(
    f"COALESCE(SUM({metric}) FILTER (WHERE week = '{period}'), 0) AS {period}_{metric}"
    for period in PERIODS
    for metric in ADDITIVE_METRICS
)
_WEEKLY_RATIOS = ",\n               ".join(
    column for period in PERIODS for column in _ratio_columns(f"{period}_")
)
_WEEKLY_CHANGES = ",\n           ".join(
    f"current_{metric} - previous_{metric} AS change_{metric},\n"
    f"           (current_{metric} - previous_{metric}) / NULLIF(previous_{metric}, 0) AS wow_{metric}"
    for metric in METRICS
)

_WEEKLY_QUERY = f"""
    WITH period_rows AS ({_PERIOD_ROWS}),
    totals AS (
        SELECT campaign_id,
               MIN(campaign_name) AS campaign_name,
               {_WEEKLY_SUMS}
        FROM period_rows
        GROUP BY GROUPING SETS ((campaign_id), ())
    ), rates AS (
        SELECT *,
               {_WEEKLY_RATIOS}
        FROM totals
    )
    SELECT *,
           {_WEEKLY_CHANGES}
    FROM rates
    ORDER BY change_attributed_sales, campaign_id NULLS LAST
"""

_DAILY_SUMS = ", ".join(f"SUM({metric}) AS {metric}" for metric in ADDITIVE_METRICS)
_DAILY_RATIOS = ",\n           ".join(_ratio_columns())
_DAILY_QUERY = f"""
    WITH period_rows AS ({_PERIOD_ROWS}),
    totals AS (
        SELECT date, week, ISODOW(date) - 1 AS weekday,
               {_DAILY_SUMS}
        FROM period_rows
        GROUP BY date, week
    )
    SELECT *,
           {_DAILY_RATIOS}
    FROM totals
    ORDER BY date
"""


def build_report(data: pd.DataFrame, week_start: date) -> Report:
    """Aggregate from validated daily exports, using Monday-to-Sunday weeks."""
    if week_start.weekday() != 0:
        raise ValueError("本周起始日期必须是周一。")

    previous_week_start = week_start - timedelta(days=7)
    dates = pd.date_range(previous_week_start, periods=14)
    detail = data.loc[data["date"].between(dates[0], dates[-1])]
    if not dates.isin(detail["date"]).all():
        raise ValueError("所选时段缺少数据，请提供连续两个完整自然周。")
    detail = detail.sort_values(["date", "campaign_id"]).reset_index(drop=True)

    with duckdb.connect(":memory:") as connection:
        connection.register("report_rows", detail)
        weekly = connection.execute(_WEEKLY_QUERY, [week_start]).df()
        daily = connection.execute(_DAILY_QUERY, [week_start]).df()

    overall = weekly["campaign_id"].isna()
    portfolio = weekly.loc[overall].iloc[0]
    summary = pd.DataFrame(
        [
            {
                "metric": metric,
                "previous": portfolio[f"previous_{metric}"],
                "current": portfolio[f"current_{metric}"],
                "change": portfolio[f"change_{metric}"],
                "wow": portfolio[f"wow_{metric}"],
            }
            for metric in METRICS
        ]
    )
    metadata = detail.iloc[0]
    return Report(
        week_start=week_start,
        previous_week_start=previous_week_start,
        market=metadata["market"],
        currency=metadata["currency"],
        attribution_window=metadata["attribution_window"],
        summary=summary,
        campaigns=weekly.loc[~overall].reset_index(drop=True),
        daily=daily[["date", "week", "weekday", *METRICS]],
        detail=detail,
    )

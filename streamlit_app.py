from datetime import date, timedelta
from html import escape

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from reporting.excel import export_report
from reporting.input import (
    REQUIRED_COLUMNS,
    SAMPLE_PATH,
    ReportInputError,
    complete_comparison_weeks,
    load_report,
)
from reporting.metrics import Report, build_report


STYLE = """
<style>
    .stApp [data-testid="stMainBlockContainer"] {
        max-width: 1240px; padding-top: 4.5rem; padding-bottom: 3rem;
    }
    .report-hero {
        padding: 26px 29px 29px; border-radius: 18px;
        background: linear-gradient(112deg, #101934, #202f67 75%, #3e4083);
        color: #f7f8ff;
    }
    .report-context {
        color: #d8defe; font-size: .86rem; font-weight: 550; margin-bottom: 8px;
    }
    .report-hero h1 {
        color: #fff; font-size: clamp(1.75rem, 4vw, 2.6rem);
        letter-spacing: -.035em; padding: 0; margin: 0 0 9px;
    }
    .report-hero p { color: #e5e8ff; margin: 0; font-size: 1rem; }
    .stApp [data-testid="stMetric"] {
        background-color: #fff; border: 1px solid #dfe4f0;
        border-radius: 13px; padding: 15px 17px; min-height: 125px;
    }
    .stApp [data-testid="stMetricValue"] { font-variant-numeric: tabular-nums; }
    .stApp [data-testid="stMetricLabel"] { font-weight: 600; }
    .stApp [data-testid="stSubheader"] { letter-spacing: -.02em; }
    .report-diagnosis {
        color: #26344f; background: #eef1ff; border-left: 3px solid #4644c7;
        border-radius: 6px; padding: 11px 13px; overflow-wrap: anywhere;
    }
</style>
"""

METRIC_LABELS = {
    "roas": "ROAS",
    "spend": "广告花费",
    "attributed_sales": "归因成交额",
    "impressions": "曝光量",
    "clicks": "点击量",
    "ctr": "点击率",
    "attributed_orders": "归因订单",
    "cvr": "点击后归因下单率",
    "aov": "归因客单价",
}
RATE_METRICS = ("ctr", "cvr")
CURRENCY_METRICS = ("spend", "attributed_sales", "aov")
WEEKDAYS = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]


def week_label(start: date) -> str:
    end = start + timedelta(days=6)
    end_format = "%m-%d" if start.year == end.year else "%Y-%m-%d"
    return f"{start:%Y-%m-%d} 至 {end:{end_format}}"


def display_value(metric: str, value: float, currency: str) -> str:
    if pd.isna(value):
        return "—"
    if metric in RATE_METRICS:
        return f"{value:.2%}"
    if metric == "roas":
        return f"{value:.2f}×"
    if metric in CURRENCY_METRICS:
        shown = f"{value:,.2f}".removesuffix(".00")
        return f"{currency} {shown}"
    return f"{value:,.0f}"


def display_delta(metric: str, change: float, wow: float) -> str | None:
    if metric in RATE_METRICS:
        return None if pd.isna(change) else f"{100 * change:+.2f} 个百分点"
    if pd.isna(wow):
        return None
    return "持平" if abs(wow) < 0.0005 else f"{wow:+.1%}"


def headline(summary: pd.DataFrame) -> str:
    spend, roas = summary.loc["spend"], summary.loc["roas"]
    if pd.isna(roas["wow"]):
        return "查看本周投放表现与广告系列变化"
    spend_context = "花费持平，" if spend["change"] == 0 else ""
    if abs(roas["wow"]) < 0.0005:
        return f"{spend_context}ROAS 与上周基本持平"
    direction = "降至" if roas["wow"] < 0 else "升至"
    return (
        f"{spend_context}ROAS 从 {roas['previous']:.2f}× {direction} "
        f"{roas['current']:.2f}×（环比 {roas['wow']:+.1%}）"
    )


def sales_diagnosis(campaign: pd.Series, currency: str) -> str:
    decrease = campaign["change_attributed_sales"]
    if decrease >= 0:
        return "本次对比中，各广告系列的归因成交额均持平或增长。"
    prefix = (
        f"{campaign['campaign_name']}（{campaign['campaign_id']}）"
        f"归因成交额减少 {display_value('attributed_sales', -decrease, currency)}。"
    )
    prior = campaign["previous_cvr"]
    current = campaign["current_cvr"]
    if pd.notna(prior) and pd.notna(current) and current < prior:
        return (
            f"{prefix}点击后归因下单率从 {prior:.2%} 降至 {current:.2%}。"
            "建议先核对商品页、库存和流量构成。"
        )
    if campaign["current_impressions"] == 0:
        return f"{prefix}本周曝光量为零，建议先核查投放状态和数据覆盖。"
    return f"{prefix}建议查看曝光、点击、下单率和客单价的变化，确认优先排查的环节。"


def metric_card(column, metric: str, values: pd.Series, currency: str) -> None:
    delta = display_delta(metric, values["change"], values["wow"])
    baseline = f"上周 {display_value(metric, values['previous'], currency)}。"
    column.metric(
        METRIC_LABELS[metric],
        display_value(metric, values["current"], currency),
        delta=None if delta == "持平" else delta,
        delta_color="off" if metric == "spend" else "normal",
        help=baseline + ("与上周持平。" if delta == "持平" else "变化相对上周。"),
    )


def trend_chart(report: Report, metric: str) -> None:
    label = METRIC_LABELS[metric]
    week_styles = (
        ("previous", "上周", "#63739b", "dot"),
        ("current", "本周", "#4644c7", "solid"),
    )
    fig = go.Figure()
    for week, name, color, dash in week_styles:
        series = report.daily.loc[report.daily["week"].eq(week)].sort_values("weekday")
        fig.add_trace(
            go.Scatter(
                x=[WEEKDAYS[int(day)] for day in series["weekday"]],
                y=series[metric],
                customdata=[
                    (day.strftime("%m-%d"), display_value(metric, value, report.currency))
                    for day, value in zip(series["date"], series[metric])
                ],
                mode="lines+markers",
                name=name,
                line=dict(color=color, width=3, dash=dash),
                marker=dict(size=7),
                hovertemplate=f"%{{customdata[0]}} · {label} %{{customdata[1]}}<extra>{name}</extra>",
            )
        )
    axis_format = {
        "tickformat": ".1%" if metric in RATE_METRICS else ",.2~f",
        "ticksuffix": "×" if metric == "roas" else "",
    }
    fig.update_layout(
        height=270,
        margin=dict(l=47, r=12, t=34, b=32),
        font=dict(color="#32405d", size=12),
        legend=dict(orientation="h", x=0, y=1.14),
        paper_bgcolor="#ffffff",
        plot_bgcolor="#ffffff",
        xaxis=dict(type="category", categoryorder="array", categoryarray=WEEKDAYS, showgrid=False),
        yaxis=dict(gridcolor="#e9edf6", rangemode="tozero", **axis_format),
    )
    st.plotly_chart(fig, use_container_width=True, theme=None, config={"displayModeBar": False})


def compare_campaigns(report: Report) -> None:
    st.subheader("广告系列成交额变化")
    st.caption(f"归因成交额 · {report.currency} · 按变化额从低到高")
    columns = {
        "campaign_name": "广告系列",
        "previous_attributed_sales": "上周",
        "current_attributed_sales": "本周",
        "change_attributed_sales": "变化额",
    }
    st.dataframe(
        report.campaigns[list(columns)].rename(columns=columns),
        column_config={
            name: st.column_config.NumberColumn(format="localized")
            for name in ("上周", "本周", "变化额")
        },
        hide_index=True,
        use_container_width=True,
        height=min(280, 37 + 35 * len(report.campaigns)),
    )


def campaign_drilldown(report: Report) -> None:
    st.subheader("广告系列下钻")
    indexed = report.campaigns.set_index("campaign_id")
    picked = st.selectbox(
        "选择广告系列",
        options=list(indexed.index),
        format_func=lambda key: f"{indexed.at[key, 'campaign_name']} · {key}",
    )
    campaign = indexed.loc[picked]
    metrics = (
        "spend", "impressions", "clicks", "ctr", "attributed_orders", "cvr", "aov",
        "attributed_sales", "roas",
    )
    rows = []
    for metric in metrics:
        rows.append({
            "指标": METRIC_LABELS[metric],
            "上周": display_value(metric, campaign[f"previous_{metric}"], report.currency),
            "本周": display_value(metric, campaign[f"current_{metric}"], report.currency),
            "本周变化": display_delta(
                metric, campaign[f"change_{metric}"], campaign[f"wow_{metric}"]
            ) or "—",
        })
    st.dataframe(pd.DataFrame(rows), hide_index=True, use_container_width=True, height=352)

    with st.expander("查看该系列的每日明细"):
        detail = report.detail.loc[report.detail["campaign_id"].eq(picked)]
        daily_columns = {
            "date": "日期", "impressions": "曝光量", "clicks": "点击量", "spend": "广告花费",
            "attributed_orders": "归因订单", "attributed_sales": "归因成交额",
        }
        st.dataframe(
            detail[list(daily_columns)].rename(columns=daily_columns),
            column_config={"日期": st.column_config.DateColumn(format="YYYY-MM-DD")},
            hide_index=True,
            use_container_width=True,
        )


def main() -> None:
    st.set_page_config(page_title="广告投放周报", layout="wide", page_icon="📊")
    st.html(STYLE)
    demo_bytes = SAMPLE_PATH.read_bytes()
    with st.sidebar:
        st.header("周报数据")
        source_mode = st.radio("数据来源", ("内置案例", "上传文件"))
        is_demo = source_mode == "内置案例"
        upload = None if is_demo else st.file_uploader(
            "选择投放明细", type=["csv", "xlsx"], help="上传 CSV 或 XLSX。Excel 读取第一个工作表。",
        )
        with st.expander("上传格式"):
            st.write("每行对应一个日期和一个广告系列。同一文件使用同一市场、币种和点击归因窗口。")
            st.code(", ".join(REQUIRED_COLUMNS), language=None, wrap_lines=True)
            st.caption("请使用已结算归因数据，每个对比周期须覆盖连续两个周一至周日。")
            st.download_button(
                "下载示例 CSV", demo_bytes, file_name="roas_case.csv", mime="text/csv",
                on_click="ignore",
            )

    if not is_demo and upload is None:
        st.title("广告投放周报")
        st.info("在侧栏上传投放明细，或选择内置案例直接查看报告。")
        return

    filename = SAMPLE_PATH.name if is_demo else upload.name
    source = "内置模拟案例" if is_demo else filename
    try:
        data = load_report(demo_bytes if is_demo else upload.getvalue(), filename)
    except ReportInputError as error:
        st.title("广告投放周报")
        st.error("数据校验未通过。修正以下项目后重新上传即可生成周报。")
        for issue in error.issues:
            st.text(f"• {issue}")
        return

    valid_weeks = complete_comparison_weeks(data)
    if not valid_weeks:
        st.title("广告投放周报")
        st.warning("找不到连续两个日期齐全的周一至周日。补齐报告日期后重新上传。")
        st.caption(f"文件覆盖 {data['date'].min():%Y-%m-%d} 至 {data['date'].max():%Y-%m-%d}。")
        return
    with st.sidebar:
        current_week = st.selectbox("本周（周一至周日）", valid_weeks, format_func=week_label)
        st.caption(f"校验通过 · {len(data):,} 行 · {data['campaign_id'].nunique():,} 个广告系列")

    report = build_report(data, current_week)
    summary = report.summary.set_index("metric")
    source_context = "模拟数据" if is_demo else "已上传数据"
    context = " · ".join((source_context, report.market, report.currency, week_label(report.week_start)))
    st.html(
        f'<div class="report-hero"><div class="report-context">{escape(context)}</div>'
        f'<h1>广告投放周报</h1><p>{escape(headline(summary))}</p></div>'
    )
    cards = st.columns(4)
    for column, metric in zip(cards, ("roas", "spend", "attributed_sales", "attributed_orders")):
        metric_card(column, metric, summary.loc[metric], report.currency)
    st.caption(f"对比上周 {week_label(report.previous_week_start)} · 点击归因 {report.attribution_window}")

    trend, ranking = st.columns((1.2, 1), gap="medium")
    with trend:
        st.subheader("每日走势")
        metric = st.selectbox(
            "趋势指标",
            ("roas", "attributed_sales", "spend", "cvr", "clicks"),
            format_func=METRIC_LABELS.__getitem__,
            label_visibility="collapsed",
        )
        trend_chart(report, metric)
    with ranking:
        compare_campaigns(report)
        biggest_drop = report.campaigns.iloc[0]
        diagnosis = sales_diagnosis(biggest_drop, report.currency)
        st.markdown("**优先排查**" if biggest_drop["change_attributed_sales"] < 0 else "**成交额变化**")
        st.html(f'<div class="report-diagnosis">{escape(diagnosis)}</div>')

    st.divider()
    campaign_drilldown(report)
    st.divider()
    st.subheader("导出 Excel 周报")
    st.write("包含两周摘要、广告系列对比、每日明细和复算口径。")
    st.download_button(
        "下载 Excel 周报",
        data=export_report(report, source=source, diagnosis=diagnosis),
        file_name=f"ads-weekly-{report.week_start:%Y-%m-%d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        on_click="ignore",
    )

    with st.expander("指标口径"):
        st.markdown(
            "- ROAS = 归因成交额合计 ÷ 广告花费合计。\n"
            "- 点击率 = 点击量合计 ÷ 曝光量合计。\n"
            "- 点击后归因下单率 = 归因订单数合计 ÷ 点击量合计。\n"
            "- 归因客单价 = 归因成交额合计 ÷ 归因订单数合计。\n"
            "- 比率分母为零时显示「—」。上周基数为零时不计算相对环比。"
        )


if __name__ == "__main__":
    st.navigation([
        st.Page(main, title="投放周报", default=True),
        st.Page("pages/CSV_Explorer.py", title="CSV Explorer"),
    ]).run()

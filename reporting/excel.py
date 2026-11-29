"""Create a reviewable Excel snapshot of a validated advertising report."""

import re
from datetime import date, timedelta
from io import BytesIO
from numbers import Integral, Real
from typing import TYPE_CHECKING

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

if TYPE_CHECKING:
    from .metrics import Report


NAVY = "183153"
BLUE = "2C527C"
INK = "243B53"
MUTED = "536579"
PALE = "F0F5FA"
FONT = "Microsoft YaHei"
AMOUNT = '#,##0.00;-#,##0.00;0.00'
COUNT = '#,##0;-#,##0;0'
ROAS = '0.00"×"'
RATE = '0.00%'
CHANGE_RATE = '+0.0%;-0.0%;0.0%'
POINTS = '+0.00" pp";-0.00" pp";0.00" pp"'
DATE = 'yyyy-mm-dd'
XML_INVALID_CHARACTERS = re.compile(r"[\x00-\x08\x0B-\x0C\x0E-\x1F\uFFFE\uFFFF]")
BODY_FONT = Font(name=FONT, color=INK, size=10)
BANDING_FILL = PatternFill("solid", fgColor=PALE)
TEXT_ALIGNMENT = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
NUMBER_ALIGNMENT = Alignment(horizontal="right", vertical="center", indent=1)

METRIC_LAYOUT = {
    "spend": ("广告花费", AMOUNT),
    "attributed_sales": ("归因成交额", AMOUNT),
    "roas": ("ROAS", ROAS),
    "impressions": ("曝光量", COUNT),
    "clicks": ("点击量", COUNT),
    "ctr": ("点击率", RATE),
    "attributed_orders": ("归因订单量", COUNT),
    "cvr": ("点击后归因下单率", RATE),
    "aov": ("归因客单价", AMOUNT),
}

CAMPAIGN_LAYOUT = (
    ("campaign_id", "广告系列 ID", 19, None),
    ("campaign_name", "广告系列", 26, None),
    ("change_attributed_sales", "归因成交额变化", 19, AMOUNT),
    ("previous_attributed_sales", "上周归因成交额", 19, AMOUNT),
    ("current_attributed_sales", "本周归因成交额", 19, AMOUNT),
    ("previous_spend", "上周花费", 15, AMOUNT),
    ("current_spend", "本周花费", 15, AMOUNT),
    ("previous_roas", "上周 ROAS", 14, ROAS),
    ("current_roas", "本周 ROAS", 14, ROAS),
    ("previous_clicks", "上周点击量", 15, COUNT),
    ("current_clicks", "本周点击量", 15, COUNT),
    ("previous_cvr", "上周归因下单率", 19, RATE),
    ("current_cvr", "本周归因下单率", 19, RATE),
    ("previous_aov", "上周归因客单价", 19, AMOUNT),
    ("current_aov", "本周归因客单价", 19, AMOUNT),
)

DETAIL_LAYOUT = (
    ("date", "日期", 15, DATE),
    ("market", "市场", 12, None),
    ("currency", "币种", 12, None),
    ("attribution_window", "归因窗口", 18, None),
    ("campaign_id", "广告系列 ID", 19, None),
    ("campaign_name", "广告系列", 26, None),
    ("impressions", "曝光量", 15, COUNT),
    ("clicks", "点击量", 15, COUNT),
    ("spend", "广告花费", 17, AMOUNT),
    ("attributed_orders", "归因订单量", 16, COUNT),
    ("attributed_sales", "归因成交额", 17, AMOUNT),
)


def _put(sheet, row, column, value, number_format=None):
    cell = sheet.cell(row=row, column=column)
    if pd.isna(value):
        return cell
    if isinstance(value, str):
        cell.value = XML_INVALID_CHARACTERS.sub(lambda match: f"\\u{ord(match[0]):04x}", value)
        # The source filename, campaign fields and diagnosis can contain text from uploads.
        cell.data_type = "s"
    elif isinstance(value, Integral):
        cell.value = int(value)
    elif isinstance(value, Real):
        cell.value = float(value)
    else:
        cell.value = value
    if number_format:
        cell.number_format = number_format
    return cell


def _banner(sheet, row, last_column, value, *, primary=False, height=24):
    sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_column)
    cell = _put(sheet, row, 1, value)
    cell.font = Font(name=FONT, size=17 if primary else 11, color="FFFFFF" if primary else MUTED, bold=primary)
    cell.fill = PatternFill("solid", fgColor=NAVY if primary else PALE)
    cell.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
    sheet.row_dimensions[row].height = height


def _header(sheet, row, labels, widths):
    for column, (label, width) in enumerate(zip(labels, widths), start=1):
        cell = _put(sheet, row, column, label)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.font = Font(name=FONT, color="FFFFFF", size=11, bold=True)
        cell.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.row_dimensions[row].height = 28
    sheet.sheet_view.showGridLines = False


def _data_row(sheet, row, values, formats, *, height=21):
    for column, (value, number_format) in enumerate(zip(values, formats), start=1):
        cell = _put(sheet, row, column, value, number_format)
        cell.font = BODY_FONT
        if row % 2 == 0:
            cell.fill = BANDING_FILL
        cell.alignment = TEXT_ALIGNMENT if isinstance(value, str) else NUMBER_ALIGNMENT
    sheet.row_dimensions[row].height = height


def _direction_colors(sheet, target):
    for comparison, foreground, background in (
        ("lessThan", "8B2833", "FDECEF"),
        ("greaterThan", "0E655C", "DDF5EE"),
    ):
        sheet.conditional_formatting.add(
            target,
            CellIsRule(
                operator=comparison,
                formula=["0"],
                font=Font(color=foreground),
                fill=PatternFill("solid", fgColor=background),
            ),
        )


def _dates(first_day: date) -> str:
    return f"{first_day:%Y-%m-%d} 至 {first_day + timedelta(days=6):%Y-%m-%d}"


def _summary_sheet(sheet, report, source, diagnosis, context, periods):
    _banner(sheet, 1, 5, "投放周报 · 关键指标", primary=True, height=36)
    _banner(sheet, 2, 5, context)
    _banner(sheet, 3, 5, periods, height=34)
    _banner(sheet, 4, 5, f"数据来源  {source}", height=30)
    header_row = 6
    if diagnosis:
        wrapped_lines = sum(max(1, (len(line) + 42) // 43) for line in diagnosis.splitlines())
        _banner(sheet, 5, 5, f"排查摘要  {diagnosis}", height=min(405, max(38, 17 * (1 + wrapped_lines))))

    _header(sheet, header_row, ("指标", "上周", "本周", "变化量", "环比"), (25, 20, 20, 20, 20))
    for row, result in enumerate(report.summary.itertuples(index=False), start=header_row + 1):
        label, number_format = METRIC_LAYOUT[result.metric]
        change = result.change
        change_format = number_format
        if result.metric in {"ctr", "cvr"}:
            change = None if pd.isna(change) else change * 100
            change_format = POINTS
        _data_row(
            sheet,
            row,
            (label, result.previous, result.current, change, result.wow),
            (None, number_format, number_format, change_format, CHANGE_RATE),
        )
        if result.metric in {"attributed_sales", "roas"}:
            _direction_colors(sheet, f"D{row}:E{row}")
    sheet.freeze_panes = f"B{header_row + 1}"


def _detail_table(sheet, title, periods, rows, layout, *, freeze_column):
    columns, labels, widths, formats = zip(*layout)
    _banner(sheet, 1, len(columns), title, primary=True, height=34)
    _banner(sheet, 2, len(columns), periods)
    _header(sheet, 4, labels, widths)
    for row, values in enumerate(rows[list(columns)].itertuples(index=False, name=None), start=5):
        _data_row(sheet, row, values, formats)
    sheet.freeze_panes = f"{freeze_column}5"
    sheet.auto_filter.ref = f"A4:{get_column_letter(len(columns))}{sheet.max_row}"


def _methodology_sheet(sheet, report, context):
    _banner(sheet, 1, 2, "指标口径与 Excel 复算", primary=True, height=34)
    _banner(sheet, 2, 2, context)
    _header(sheet, 4, ("项目", "定义与复算方式"), (25, 92))
    check_start = report.week_start.strftime("%Y,%m,%d")
    check_end = (report.week_start + timedelta(days=7)).strftime("%Y,%m,%d")
    rows = (
        ("时间范围", "上周和本周均为周一至周日的自然周，每天至少有一条全局记录。日期沿用源报表定义。", 36),
        ("归因口径", "采用同一来源的点击归因报表和归因窗口。归因成交额是报表计入的成交金额。", 29),
        ("明细粒度", "每个日期与广告系列 ID 对应一行。用于汇总的明细覆盖两周。", 27),
        ("ROAS", "归因成交额合计 ÷ 广告花费合计。", 24),
        ("点击率", "点击量合计 ÷ 曝光量合计。", 24),
        ("点击后归因下单率", "归因订单量合计 ÷ 点击量合计。", 24),
        ("归因客单价", "归因成交额合计 ÷ 归因订单量合计。", 24),
        ("变化量 / 环比", "变化量 = 本周 − 上周。点击率与下单率的变化量用百分点（pp）呈现。环比 = 变化量 ÷ 上周值。", 36),
        ("留空规则", "分母为零时相关比率留空。任一对比值不可算时，变化量与环比留空。广告系列某周无记录时，其计数和金额按零显示。", 40),
        ("Excel 复算步骤", "按日期在「数据明细」筛出要复算的一周，用数据透视表分别对「归因成交额」和「广告花费」求和。两数相除后与「周报摘要」对照。", 40),
        ("SUMIFS 示例 · 成交额", f'=SUMIFS(\'数据明细\'!K:K,\'数据明细\'!A:A,">="&DATE({check_start}),\'数据明细\'!A:A,"<"&DATE({check_end}))', 40),
        ("SUMIFS 示例 · 花费", f'=SUMIFS(\'数据明细\'!I:I,\'数据明细\'!A:A,">="&DATE({check_start}),\'数据明细\'!A:A,"<"&DATE({check_end}))', 40),
    )
    for row, (label, value, height) in enumerate(rows, start=5):
        _data_row(sheet, row, (label, value), (None, None), height=height)
    sheet.freeze_panes = "B5"


def export_report(report: "Report", *, source: str, diagnosis: str = "") -> bytes:
    """Serialize the SQL snapshot and its inputs as a standalone workbook."""
    workbook = Workbook()
    summary = workbook.active
    summary.title = "周报摘要"
    campaigns = workbook.create_sheet("广告系列")
    detail = workbook.create_sheet("数据明细")
    methodology = workbook.create_sheet("指标口径")
    context = f"市场  {report.market}    币种  {report.currency}    归因窗口  {report.attribution_window}"
    periods = f"上周  {_dates(report.previous_week_start)}    本周  {_dates(report.week_start)}"

    _summary_sheet(summary, report, source, diagnosis, context, periods)
    _detail_table(campaigns, "广告系列 · 环比明细", periods, report.campaigns, CAMPAIGN_LAYOUT, freeze_column="C")
    if campaigns.max_row >= 5:
        _direction_colors(campaigns, f"C5:C{campaigns.max_row}")
    _detail_table(detail, "数据明细 · 日 × 广告系列", periods, report.detail, DETAIL_LAYOUT, freeze_column="B")
    _methodology_sheet(methodology, report, context)

    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()

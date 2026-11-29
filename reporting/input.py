"""Read and validate daily campaign exports for weekly comparisons."""

import csv
import re
from collections.abc import Iterable
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation
from io import BytesIO, StringIO
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook


SAMPLE_PATH = Path(__file__).resolve().parents[1] / "examples" / "roas_case.csv"
REQUIRED_COLUMNS = (
    "date",
    "market",
    "currency",
    "attribution_window",
    "campaign_id",
    "campaign_name",
    "impressions",
    "clicks",
    "spend",
    "attributed_orders",
    "attributed_sales",
)
COUNT_COLUMNS = {"impressions", "clicks", "attributed_orders"}
MONEY_COLUMNS = {"spend", "attributed_sales"}
SCOPE_COLUMNS = ("market", "currency", "attribution_window")
MAX_ISSUES = 20
MIN_DATE = pd.Timestamp.min.date() + timedelta(days=1)
MAX_DATE = pd.Timestamp.max.date()
CENT = Decimal("0.01")
EXCEL_FORMULA = object()


class ReportInputError(ValueError):
    def __init__(self, issues: list[str]):
        self.issues = issues
        super().__init__("\n".join(issues))


def load_report(file_bytes: bytes, filename: str) -> pd.DataFrame:
    """Return a normalized daily report or raise with actionable row errors."""
    suffix = Path(filename).suffix.lower()
    if suffix == ".csv":
        try:
            content = file_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            try:
                content = file_bytes.decode("gb18030")
            except UnicodeDecodeError as error:
                raise ReportInputError(["请将 CSV 保存为 UTF-8 或 GB18030 编码。"]) from error

        reader = csv.reader(StringIO(content, newline=""), strict=True)

        def numbered_rows():
            row_number = reader.line_num + 1
            for values in reader:
                yield row_number, values
                row_number = reader.line_num + 1

        try:
            return _validate_rows(numbered_rows())
        except csv.Error as error:
            raise ReportInputError([f"第 {reader.line_num} 行附近的 CSV 格式有误，请检查逗号和引号。"]) from error

    if suffix == ".xlsx":
        try:
            workbook = load_workbook(BytesIO(file_bytes), read_only=True, keep_links=False)
            try:
                sheet = workbook.worksheets[0]
                rows = enumerate(sheet.iter_rows(), start=1)
                return _validate_rows(
                    (row_number, [EXCEL_FORMULA if cell.data_type == "f" else cell.value for cell in cells])
                    for row_number, cells in rows
                )
            finally:
                workbook.close()
        except ReportInputError:
            raise
        except Exception as error:
            raise ReportInputError(["读取 Excel 失败，请确认文件为可打开的 .xlsx 工作簿。"]) from error

    raise ReportInputError(["请选择 .csv 或 .xlsx 文件。"])


def _validate_rows(rows: Iterable[tuple[int, list[object]]]) -> pd.DataFrame:
    rows = iter(rows)
    row_number, header = next(rows, (1, []))
    while header and header[-1] is None:
        header.pop()
    columns = [value.strip() if isinstance(value, str) else "" for value in header]
    if set(columns) != set(REQUIRED_COLUMNS) or len(columns) != len(REQUIRED_COLUMNS):
        missing = [field for field in REQUIRED_COLUMNS if field not in columns]
        extras = sorted(set(columns) - set(REQUIRED_COLUMNS))
        repeated = sorted({field for field in columns if columns.count(field) > 1})
        issues = []
        if missing:
            issues.append("缺少列 " + "、".join(missing))
        if extras:
            issues.append("多余列 " + "、".join(field or "（空列名）" for field in extras))
        if repeated:
            issues.append("重复列 " + "、".join(field or "（空列名）" for field in repeated))
        raise ReportInputError([f"第 {row_number} 行表头不符合模板。" + "。".join(issues) + "。"])

    records = []
    issues = []
    seen = {}
    campaign_names = {}
    scope = {}
    for row_number, values in rows:
        if all(value is None or (isinstance(value, str) and not value.strip()) for value in values):
            continue
        if len(values) > len(columns) and all(value is None for value in values[len(columns):]):
            values = values[:len(columns)]
        if len(values) != len(columns):
            issues.append(f"第 {row_number} 行有 {len(values)} 列，模板需要 {len(columns)} 列。")
        else:
            record = {}
            for field, value in zip(columns, values):
                try:
                    record[field] = _normalize(field, value)
                except ValueError as error:
                    issues.append(f"第 {row_number} 行 · {field}：{error}")
            if len(record) == len(columns):
                campaign_id = record["campaign_id"]
                if record["clicks"] > record["impressions"]:
                    issues.append(f"第 {row_number} 行 · clicks：点击量不能超过曝光量。")
                key = (record["date"], campaign_id)
                first_row = seen.setdefault(key, row_number)
                if first_row != row_number:
                    issues.append(f"第 {row_number} 行和第 {first_row} 行重复（{key[0]}，广告系列 {campaign_id}）。")
                name = record["campaign_name"]
                first_name, name_row = campaign_names.setdefault(campaign_id, (name, row_number))
                if first_name != name:
                    issues.append(f"第 {row_number} 行 · campaign_name：广告系列 {campaign_id} 的名称与第 {name_row} 行不同。")
                for field in SCOPE_COLUMNS:
                    first_value, scope_row = scope.setdefault(field, (record[field], row_number))
                    if record[field] != first_value:
                        issues.append(f"第 {row_number} 行 · {field}：与第 {scope_row} 行不同，请拆分为同一口径的文件。")
                records.append(record)
        if len(issues) >= MAX_ISSUES:
            raise ReportInputError(issues[:MAX_ISSUES] + ["仅显示前 20 个问题。修正后请重新上传检查。"])

    if issues:
        raise ReportInputError(issues)
    if not records:
        raise ReportInputError(["文件只有表头。请加入每日广告系列明细。"])

    data = pd.DataFrame.from_records(records, columns=REQUIRED_COLUMNS)
    data["date"] = pd.to_datetime(data["date"]).astype("datetime64[ns]")
    return data.sort_values(["date", "campaign_id"], ignore_index=True)


def _normalize(field: str, value: object):
    if value is EXCEL_FORMULA:
        raise ValueError("Excel 公式请先粘贴为值。")
    if value is None or (isinstance(value, str) and not value.strip()):
        raise ValueError("不能为空，请填写数据值。")
    if field == "date":
        if isinstance(value, datetime):
            if value.time() != time():
                raise ValueError("请去掉日期中的时间，按天汇总后上传。")
            value = value.date()
        if isinstance(value, date):
            day = value
        elif isinstance(value, str) and re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value.strip()):
            try:
                day = date.fromisoformat(value.strip())
            except ValueError as error:
                raise ValueError("请输入有效日期。") from error
        else:
            raise ValueError("请使用 YYYY-MM-DD 或 Excel 日期单元格。")
        if not MIN_DATE <= day <= MAX_DATE:
            raise ValueError(f"日期须在 {MIN_DATE} 至 {MAX_DATE} 之间。")
        return day

    if field in COUNT_COLUMNS or field in MONEY_COLUMNS:
        raw_number = str(value).strip()
        if "_" in raw_number:
            raise ValueError("请输入数值，去掉币种符号和千位分隔符。")
        try:
            number = Decimal(raw_number)
        except InvalidOperation as error:
            raise ValueError("请输入数值，去掉币种符号和千位分隔符。") from error
        if not number.is_finite() or number < 0:
            raise ValueError("请输入大于或等于 0 的有限数值。")
        if field in COUNT_COLUMNS:
            if number > 999_999_999_999_999 or number != number.to_integral_value():
                raise ValueError("请输入至多 15 位的非负整数。")
            return int(number)
        if number >= 1_000_000_000_000 or number != number.quantize(CENT):
            raise ValueError("金额须小于 1 万亿且最多保留两位小数。")
        return float(number)

    if field == "campaign_id" and type(value) is int and 0 <= value <= 999_999_999_999_999:
        return str(value)
    if not isinstance(value, str):
        raise ValueError("请输入文本。")
    value = value.strip()
    if field == "currency" and not re.fullmatch(r"[A-Za-z]{3}", value):
        raise ValueError("请输入三字母币种代码，例如 MYR。")
    if field == "attribution_window" and not re.fullmatch(r"[1-9][0-9]*d_click", value.lower()):
        raise ValueError("请填写点击归因窗口，例如 7d_click。")
    if field in {"market", "currency"}:
        return value.upper()
    if field == "attribution_window":
        return value.lower()
    return value


def complete_comparison_weeks(data: pd.DataFrame) -> list[date]:
    """Return Mondays where the current and previous calendar weeks have all 14 dates."""
    days = set(data["date"].dt.date)
    return sorted(
        (
            day
            for day in days
            if day.weekday() == 0
            and all(day + timedelta(days=offset) in days for offset in range(-7, 7))
        ),
        reverse=True,
    )

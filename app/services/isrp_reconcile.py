"""ISRP 非关联单收入核对。

流程：
1. 销售明细表筛选：IC=0000，单据类型属于 订单 / 销售单 / 退货单；
2. 中台上游收入表筛选：IC=0000，数据来源=ISRP，推送状态=推送成功，是否参与核对=是；
3. 两张表都按 单据编号 + 客户编码 + 项目 汇总收入金额，再逐个维度比较是否一致。

本模块只做计算，不涉及界面，由后台线程调用。
"""

from __future__ import annotations

import csv
import functools
import logging
import os
import zipfile
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Callable, Optional

from openpyxl.utils.exceptions import InvalidFileException

from app.services.errors import (
    LoadCancelled,
    ReconcileError,
    UserFacingError,
)
from app.services.excel_reader import detect_csv_format, format_value, open_xlsx_readonly

log = logging.getLogger(__name__)

# 核对规则中用到的固定取值
IC_VALUE = "0000"
DOC_TYPES = ("订单", "销售单", "退货单")
DATA_SOURCE = "ISRP"
PUSH_STATUS = "推送成功"
PARTICIPATE = "是"

# 核对结果分类
STATUS_MATCHED = "一致"
STATUS_AMOUNT_DIFF = "金额不一致"
STATUS_ONLY_SALES = "仅销售明细有"
STATUS_ONLY_MID = "仅中台有"

STATUS_ORDER = {
    STATUS_AMOUNT_DIFF: 0,
    STATUS_ONLY_SALES: 1,
    STATUS_ONLY_MID: 2,
    STATUS_MATCHED: 3,
}

RESULT_HEADERS = (
    "单据编号",
    "客户编码",
    "项目",
    "销售明细收入金额",
    "中台上游收入金额",
    "差额",
    "核对结果",
    "销售明细行数",
    "中台行数",
)

_ZERO = Decimal("0")
_CENT = Decimal("0.01")
_ZERO_MONEY = Decimal("0.00")

CancelCallback = Optional[Callable[[], bool]]


@dataclass(frozen=True)
class FieldSpec:
    """源表需要用到的一个字段：key 是程序内标识，label 是界面/报错用名称，aliases 用于自动识别表头。"""

    key: str
    label: str
    aliases: tuple[str, ...]


SALES_FIELDS: tuple[FieldSpec, ...] = (
    FieldSpec("ic", "IC", ("IC",)),
    FieldSpec("doc_type", "单据类型", ("单据类型", "单据类型名称")),
    FieldSpec("doc_no", "单据编号", ("单据编号", "单据号", "单号")),
    FieldSpec("customer_code", "客户编码", ("客户编码", "客户代码", "客户编号")),
    FieldSpec("project", "项目", ("项目", "项目名称")),
    FieldSpec("amount", "收入金额", ("收入金额", "收入金额(元)", "金额")),
)

MID_FIELDS: tuple[FieldSpec, ...] = (
    FieldSpec("ic", "IC", ("IC",)),
    FieldSpec("data_source", "数据来源", ("数据来源", "数据来源系统", "来源系统")),
    FieldSpec("push_status", "推送状态", ("推送状态", "推送状态名称")),
    FieldSpec("participate", "是否参与核对", ("是否参与核对", "参与核对")),
    FieldSpec("doc_no", "单据编号", ("单据编号", "单据号", "单号")),
    FieldSpec("customer_code", "客户编码", ("客户编码", "客户代码", "客户编号")),
    FieldSpec("project", "项目", ("项目", "项目名称")),
    FieldSpec("amount", "收入金额", ("收入金额", "收入金额(元)", "金额")),
)


def specs_for(side: str) -> tuple[FieldSpec, ...]:
    return SALES_FIELDS if side == "sales" else MID_FIELDS


@dataclass(frozen=True)
class SourceTable:
    label: str                          # 销售明细 / 中台上游收入
    path: str
    sheet_name: str
    sheet_index: int
    mappings: dict[str, int]            # 字段 key -> 列序号（从 1 开始）


@dataclass
class ReconcileRow:
    doc_no: str
    customer_code: str
    project: str
    sales_amount: Decimal
    mid_amount: Decimal
    difference: Decimal
    status: str
    sales_count: int
    mid_count: int


@dataclass
class ReconcileResult:
    rows: list[ReconcileRow]
    sales_rows: int                     # 销售明细筛选后参与核对的记录数
    mid_rows: int                       # 中台上游收入筛选后参与核对的记录数

    @property
    def total(self) -> int:
        return len(self.rows)

    def count(self, status: str) -> int:
        return sum(1 for row in self.rows if row.status == status)


@dataclass
class _Group:
    display: tuple[str, str, str]
    amount: Decimal = _ZERO
    count: int = 0


# ---------- 表头自动匹配 ----------

def _normalize_header(text) -> str:
    if not text:
        return ""
    text = str(text).replace("（", "(").replace("）", ")")
    return "".join(text.split()).casefold()


def auto_map_fields(
    specs: tuple[FieldSpec, ...],
    columns: list[tuple[int, Optional[str]]],
) -> dict[str, Optional[int]]:
    """根据表头名称自动匹配字段。

    columns 是 [(列序号, 表头名称), ...]。优先精确匹配标准字段名或别名，
    否则当且仅当只有一列包含标准字段名时选用该列；匹配不到返回 None，交给用户手动选择。
    """
    normalized = [(column, _normalize_header(name)) for column, name in columns]
    used: set[int] = set()
    mapping: dict[str, Optional[int]] = {}

    for spec in specs:
        primary = _normalize_header(spec.label)
        candidates = [primary] + [_normalize_header(alias) for alias in spec.aliases]
        chosen: Optional[int] = None

        for candidate in candidates:
            for column, header in normalized:
                if candidate and header == candidate and column not in used:
                    chosen = column
                    break
            if chosen is not None:
                break

        if chosen is None and primary:
            hits = [column for column, header in normalized if primary in header and column not in used]
            if len(hits) == 1:
                chosen = hits[0]

        mapping[spec.key] = chosen
        if chosen is not None:
            used.add(chosen)
    return mapping


# ---------- 文本、金额、维度的规范化 ----------

def _check_cancel(cancel: CancelCallback) -> None:
    if cancel is not None and cancel():
        raise LoadCancelled()


def _text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    return format_value(value).strip()


def _digits_equal(a: str, b: str) -> bool:
    """纯数字文本按数值比较，让 001、1、1.0 视为同一个值。"""
    if a.isdigit() and b.isdigit():
        return int(a) == int(b)
    return a == b


def _key_token(text: str) -> tuple:
    """维度值的匹配标识：纯数字忽略前导零，其余按原文本区分大小写。"""
    if text.isdigit():
        return ("num", int(text))
    return ("text", text)


def _round_money(value: Decimal) -> Decimal:
    rounded = value.quantize(_CENT, rounding=ROUND_HALF_UP)
    return _ZERO_MONEY if rounded == 0 else rounded


def parse_amount(value, where: str = "") -> Decimal:
    """把收入金额单元格解析为 Decimal，空值按 0 处理，无法识别时给出明确报错。"""
    if value is None:
        return _ZERO
    if isinstance(value, bool):
        raise ReconcileError(f"{where}的收入金额不是有效数字：“{value}”")
    if isinstance(value, Decimal):
        if not value.is_finite():
            raise ReconcileError(f"{where}的收入金额不是有效数字：“{value}”")
        return value
    if isinstance(value, (int, float)):
        try:
            number = Decimal(str(value))
        except InvalidOperation:
            raise ReconcileError(f"{where}的收入金额不是有效数字：“{value}”") from None
        if not number.is_finite():
            raise ReconcileError(f"{where}的收入金额不是有效数字：“{value}”")
        return number

    text = str(value).strip()
    if text == "":
        return _ZERO
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1].strip()
    for symbol in ("，", ",", " ", "\u3000", "¥", "￥", "元", "$"):
        text = text.replace(symbol, "")
    try:
        number = Decimal(text)
    except InvalidOperation:
        raise ReconcileError(f"{where}的收入金额不是有效数字：“{value}”") from None
    if not number.is_finite():
        raise ReconcileError(f"{where}的收入金额不是有效数字：“{value}”")
    return -number if negative else number


# ---------- 读取源表 ----------

def _iter_sheet_rows(path: str, sheet_index: int, cancel: CancelCallback):
    """逐行产出 (行号, 本行值列表)，行号从 1 开始，第 1 行是表头。"""
    extension = os.path.splitext(path)[1].lower()
    if extension == ".csv":
        encoding, delimiter = detect_csv_format(path)
        with open(path, "r", newline="", encoding=encoding) as handle:
            for number, row in enumerate(csv.reader(handle, delimiter=delimiter), start=1):
                _check_cancel(cancel)
                yield number, row
        return

    if extension not in (".xlsx", ".xlsm"):
        raise ReconcileError(f"不支持的源表格式：{os.path.basename(path)}")

    workbook = open_xlsx_readonly(path)
    try:
        if not 0 <= sheet_index < len(workbook.worksheets):
            raise ReconcileError("所选的页签不存在，请重新选择。")
        worksheet = workbook.worksheets[sheet_index]
        # 清除文件记录的范围，避免记录不准时漏掉数据行
        worksheet.reset_dimensions()
        for number, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
            _check_cancel(cancel)
            yield number, row
    finally:
        workbook.close()


def _cell(row, index: int):
    return row[index] if 0 <= index < len(row) else None


def _collect(table: SourceTable, side: str, cancel: CancelCallback) -> tuple[dict[tuple, _Group], int]:
    specs = specs_for(side)
    columns = table.mappings or {}
    missing = [spec.label for spec in specs if not columns.get(spec.key)]
    if missing:
        raise ReconcileError(f"{table.label}缺少字段对应：{'、'.join(missing)}")

    index = {spec.key: int(columns[spec.key]) - 1 for spec in specs}
    sheet_label = table.sheet_name or os.path.basename(table.path)
    groups: dict[tuple, _Group] = {}
    included = 0

    for row_number, row in _iter_sheet_rows(table.path, table.sheet_index, cancel):
        if row_number == 1:
            continue

        if side == "sales":
            if not _digits_equal(_text(_cell(row, index["ic"])), IC_VALUE):
                continue
            if _text(_cell(row, index["doc_type"])) not in DOC_TYPES:
                continue
        else:
            if not _digits_equal(_text(_cell(row, index["ic"])), IC_VALUE):
                continue
            if _text(_cell(row, index["data_source"])).upper() != DATA_SOURCE:
                continue
            if _text(_cell(row, index["push_status"])) != PUSH_STATUS:
                continue
            if _text(_cell(row, index["participate"])).casefold() != PARTICIPATE.casefold():
                continue

        included += 1
        display = (
            _text(_cell(row, index["doc_no"])),
            _text(_cell(row, index["customer_code"])),
            _text(_cell(row, index["project"])),
        )
        key = tuple(_key_token(value) for value in display)
        group = groups.get(key)
        if group is None:
            group = _Group(display=display)
            groups[key] = group
        amount = parse_amount(
            _cell(row, index["amount"]),
            f"“{sheet_label}”第 {row_number} 行",
        )
        group.amount += amount
        group.count += 1

    return groups, included


def _guard(func):
    @functools.wraps(func)
    def wrapper(*args, **kwargs):
        try:
            return func(*args, **kwargs)
        except (UserFacingError, LoadCancelled):
            raise
        except FileNotFoundError:
            raise ReconcileError("源表文件不存在，请重新选择。") from None
        except PermissionError:
            raise ReconcileError("无法读取源表：文件可能正被其他程序占用，或当前用户没有访问权限。") from None
        except zipfile.BadZipFile:
            raise ReconcileError("源表文件已损坏，或不是有效的 Excel 文件。") from None
        except InvalidFileException as exc:
            raise ReconcileError(f"无法打开源表文件：{exc}") from None
        except Exception as exc:
            log.exception("核对时出现未预期的错误")
            raise ReconcileError(f"核对失败：{exc}") from None

    return wrapper


@_guard
def reconcile_isrp(
    sales: SourceTable,
    mid: SourceTable,
    cancel: CancelCallback = None,
) -> ReconcileResult:
    """执行筛选、汇总与比较，返回全部核对维度。"""
    left, left_rows = _collect(sales, "sales", cancel)
    right, right_rows = _collect(mid, "mid", cancel)
    _check_cancel(cancel)

    rows: list[ReconcileRow] = []
    for key in left.keys() | right.keys():
        left_group = left.get(key)
        right_group = right.get(key)
        display = left_group.display if left_group is not None else right_group.display
        sales_amount = _round_money(left_group.amount) if left_group is not None else _ZERO_MONEY
        mid_amount = _round_money(right_group.amount) if right_group is not None else _ZERO_MONEY
        difference = sales_amount - mid_amount
        if difference == 0:
            difference = _ZERO_MONEY

        if left_group is not None and right_group is not None:
            status = STATUS_MATCHED if difference == 0 else STATUS_AMOUNT_DIFF
        elif left_group is not None:
            status = STATUS_ONLY_SALES
        else:
            status = STATUS_ONLY_MID

        rows.append(
            ReconcileRow(
                doc_no=display[0],
                customer_code=display[1],
                project=display[2],
                sales_amount=sales_amount,
                mid_amount=mid_amount,
                difference=difference,
                status=status,
                sales_count=left_group.count if left_group is not None else 0,
                mid_count=right_group.count if right_group is not None else 0,
            )
        )

    rows.sort(
        key=lambda row: (
            STATUS_ORDER[row.status],
            row.doc_no.casefold(),
            row.customer_code.casefold(),
            row.project.casefold(),
            row.doc_no,
            row.customer_code,
            row.project,
        )
    )
    return ReconcileResult(rows=rows, sales_rows=left_rows, mid_rows=right_rows)

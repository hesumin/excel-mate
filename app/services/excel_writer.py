"""把核对结果写入目标工作簿的新页签。"""

from __future__ import annotations

import logging
import os
import shutil
from dataclasses import dataclass
from datetime import datetime
from typing import Callable, Optional

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from app.services.errors import ExcelWriteError, LoadCancelled
from app.services.isrp_reconcile import (
    RESULT_HEADERS,
    STATUS_AMOUNT_DIFF,
    STATUS_MATCHED,
    STATUS_ONLY_MID,
    STATUS_ONLY_SALES,
    ReconcileResult,
)

log = logging.getLogger(__name__)

_MAX_SHEET_NAME = 31
_INVALID_SHEET_CHARS = set('[]:*?/\\')

_HEADER_FILL = PatternFill("solid", fgColor="2F6FED")
_HEADER_FONT = Font(bold=True, color="FFFFFF")
_DIFF_FILL = PatternFill("solid", fgColor="FDECEC")
_ONLY_ONE_FILL = PatternFill("solid", fgColor="FFF6E0")
_DIFF_FONT = Font(color="B91C1C", bold=True)
_MATCHED_FONT = Font(color="15803D", bold=True)
_ONE_SIDE_FONT = Font(color="B45309", bold=True)

_CENTER = Alignment(horizontal="center", vertical="center")
_LEFT = Alignment(horizontal="left", vertical="center")
_RIGHT = Alignment(horizontal="right", vertical="center")

_COLUMN_WIDTHS = (22, 18, 26, 20, 20, 16, 16, 14, 14)
_AMOUNT_COLUMNS = (4, 5, 6)
_COUNT_COLUMNS = (8, 9)

CancelCallback = Optional[Callable[[], bool]]


@dataclass
class SaveOutcome:
    path: str
    sheet_name: str
    backup_path: str


def validate_sheet_name(name: str) -> str:
    """检查页签名称是否合法，返回去掉首尾空格后的名称。"""
    cleaned = name.strip()
    if not cleaned:
        raise ExcelWriteError("页签名称不能为空。")
    if len(cleaned) > _MAX_SHEET_NAME:
        raise ExcelWriteError(f"页签名称不能超过 {_MAX_SHEET_NAME} 个字符。")
    if any(char in _INVALID_SHEET_CHARS for char in cleaned):
        raise ExcelWriteError("页签名称不能包含 [ ] : * ? / \\ 这些字符。")
    if cleaned.startswith("'") or cleaned.endswith("'"):
        raise ExcelWriteError("页签名称不能以单引号开头或结尾。")
    return cleaned


def unique_sheet_name(existing_names: list[str], desired: str) -> str:
    """重名时自动在末尾加 _2、_3……，并保证不超过 31 个字符。"""
    desired = desired[:_MAX_SHEET_NAME].rstrip()
    existing = {name.casefold() for name in existing_names}
    if desired.casefold() not in existing:
        return desired
    suffix_number = 2
    while True:
        suffix = f"_{suffix_number}"
        base = desired[: _MAX_SHEET_NAME - len(suffix)].rstrip()
        candidate = f"{base}{suffix}"
        if candidate.casefold() not in existing:
            return candidate
        suffix_number += 1


def _make_backup(target_path: str, now: datetime) -> str:
    directory, filename = os.path.split(target_path)
    stem, extension = os.path.splitext(filename)
    base = f"{stem}_备份_{now:%Y%m%d_%H%M%S}"
    candidate = os.path.join(directory, base + extension)
    number = 2
    while os.path.exists(candidate):
        candidate = os.path.join(directory, f"{base}_{number}{extension}")
        number += 1
    shutil.copy2(target_path, candidate)
    return os.path.abspath(candidate)


def _set_text(cell, value: str) -> None:
    cell.value = value
    # 以等号开头的文本按普通文本写入，避免被 Excel 当成公式
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"


def _write_sheet(worksheet, result: ReconcileResult, cancel: CancelCallback) -> None:
    for column, header in enumerate(RESULT_HEADERS, start=1):
        cell = worksheet.cell(row=1, column=column, value=header)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = _CENTER
    worksheet.row_dimensions[1].height = 26

    for row_number, row in enumerate(result.rows, start=2):
        if cancel is not None and row_number % 500 == 0 and cancel():
            raise LoadCancelled()

        values = (
            row.doc_no,
            row.customer_code,
            row.project,
            float(row.sales_amount),
            float(row.mid_amount),
            float(row.difference),
            row.status,
            row.sales_count,
            row.mid_count,
        )
        if row.status == STATUS_AMOUNT_DIFF:
            row_fill = _DIFF_FILL
        elif row.status in (STATUS_ONLY_SALES, STATUS_ONLY_MID):
            row_fill = _ONLY_ONE_FILL
        else:
            row_fill = None

        for column, value in enumerate(values, start=1):
            cell = worksheet.cell(row=row_number, column=column)
            if isinstance(value, str):
                _set_text(cell, value)
            else:
                cell.value = value

            if row_fill is not None:
                cell.fill = row_fill

            if column in (1, 2, 3):
                cell.alignment = _LEFT
            elif column in _AMOUNT_COLUMNS:
                cell.number_format = "#,##0.00"
                cell.alignment = _RIGHT
            elif column in _COUNT_COLUMNS:
                cell.number_format = "#,##0"
                cell.alignment = _RIGHT
            else:
                cell.alignment = _CENTER

            if column == 6 and row.difference != 0:
                cell.font = _DIFF_FONT
            elif column == 7:
                if row.status == STATUS_AMOUNT_DIFF:
                    cell.font = _DIFF_FONT
                elif row.status == STATUS_MATCHED:
                    cell.font = _MATCHED_FONT
                else:
                    cell.font = _ONE_SIDE_FONT

    last_column = get_column_letter(len(RESULT_HEADERS))
    last_row = max(1, len(result.rows) + 1)
    worksheet.auto_filter.ref = f"A1:{last_column}{last_row}"
    worksheet.freeze_panes = "A2"
    for column, width in enumerate(_COLUMN_WIDTHS, start=1):
        worksheet.column_dimensions[get_column_letter(column)].width = width


def save_reconcile_result(
    target_path: str,
    sheet_name: str,
    result: ReconcileResult,
    cancel: CancelCallback = None,
) -> SaveOutcome:
    """在目标工作簿末尾新增一个页签写入核对结果；写入前自动备份原文件。"""
    extension = os.path.splitext(target_path)[1].lower()
    if extension not in (".xlsx", ".xlsm"):
        raise ExcelWriteError("核对结果只能保存到 .xlsx 或 .xlsm 文件。")
    if not os.path.isfile(target_path):
        raise ExcelWriteError(f"找不到结果存放的表格：\n{target_path}")
    sheet_name = validate_sheet_name(sheet_name)
    if cancel is not None and cancel():
        raise LoadCancelled()

    workbook = None
    try:
        # 只追加页签，不读取也不改动原有页签；xlsm 保留宏
        workbook = load_workbook(target_path, keep_vba=(extension == ".xlsm"))
        final_name = unique_sheet_name(workbook.sheetnames, sheet_name)
        worksheet = workbook.create_sheet(title=final_name)
        _write_sheet(worksheet, result, cancel)
        if cancel is not None and cancel():
            raise LoadCancelled()

        backup_path = _make_backup(target_path, datetime.now())
        workbook.save(target_path)
    except (ExcelWriteError, LoadCancelled):
        raise
    except PermissionError:
        raise ExcelWriteError(
            "无法保存到目标文件：它可能正被 Excel 打开，或当前用户没有写入权限。\n请关闭该文件后重试。"
        ) from None
    except Exception as exc:
        log.exception("保存核对结果失败: %s", target_path)
        raise ExcelWriteError(
            f"保存失败，目标文件可能已损坏或格式不受支持。\n\n详细信息：{exc}"
        ) from None
    finally:
        if workbook is not None:
            workbook.close()

    return SaveOutcome(
        path=os.path.abspath(target_path),
        sheet_name=final_name,
        backup_path=backup_path,
    )

"""Excel / CSV 读取层。

只负责从文件中取出页签信息和分页数据，不依赖任何界面代码，
由后台线程直接调用。cancel 是一个返回布尔值的回调，
读取过程中会反复检查它，返回 True 时抛出 LoadCancelled。
"""

from __future__ import annotations

import csv
import functools
import logging
import os
import zipfile
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from typing import Callable, Optional

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

log = logging.getLogger(__name__)

SUPPORTED_EXTENSIONS = (".xlsx", ".xlsm", ".csv")
PREVIEW_ROWS = 200

# 旧版 .xls 和带密码的 xlsx 都是 OLE 容器，文件头相同
_OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

CancelCallback = Callable[[], bool]


class ExcelReadError(Exception):
    """可以直接展示给用户的读取错误。"""


class LoadCancelled(Exception):
    """读取过程中被取消，例如用户打开了另一个文件。"""


@dataclass(frozen=True)
class SheetInfo:
    index: int
    name: str
    row_count: int
    column_count: int
    hidden: bool = False


@dataclass
class WorkbookMeta:
    path: str
    file_name: str
    size: int
    modified: datetime
    sheets: list[SheetInfo]


@dataclass
class SheetPage:
    rows: list[list]
    offset: int
    exhausted: bool
    # 读完这一页后确认的整表行数、列数，可能比页签最初记录的更大
    total_rows: int
    total_columns: int


def is_supported(path: str) -> bool:
    return os.path.splitext(path)[1].lower() in SUPPORTED_EXTENSIONS


def format_value(value) -> str:
    """把单元格的值转成适合显示的文本。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        if value.time() == time(0, 0) and not value.microsecond:
            return value.strftime("%Y-%m-%d")
        if value.microsecond:
            return value.strftime("%Y-%m-%d %H:%M:%S.%f").rstrip("0")
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, timedelta):
        total = int(value.total_seconds())
        return f"[{total // 3600}:{total % 3600 // 60:02d}:{total % 60:02d}"
    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return str(value)
        if value.is_integer() and abs(value) < 1e16:
            return str(int(value))
        # 和 Excel 一样最多显示 15 位有效数字
        return f"{value:.15g}"
    return str(value)


def sort_key(value):
    """排序用的键：空值排最前，同类值才互相比较。"""
    if value is None or value == "":
        return (0, 0)
    if isinstance(value, bool):
        return (1, int(value))
    if isinstance(value, (int, float)):
        return (2, value)
    if isinstance(value, datetime):
        return (3, value.timestamp())
    if isinstance(value, date):
        return (3, datetime(value.year, value.month, value.day).timestamp())
    if isinstance(value, time):
        return (4, value.hour * 3600 + value.minute * 60 + value.second)
    if isinstance(value, timedelta):
        return (5, value.total_seconds())
    return (6, str(value).casefold(), str(value))


def _user_facing(func):
    """把各种底层异常转换成带中文说明的 ExcelReadError。"""

    @functools.wraps(func)
    def wrapper(path, *args, **kwargs):
        try:
            return func(path, *args, **kwargs)
        except (ExcelReadError, LoadCancelled):
            raise
        except FileNotFoundError:
            raise ExcelReadError(f"文件不存在：\n{path}") from None
        except PermissionError:
            raise ExcelReadError("无法读取文件：它可能正被其他程序占用，或当前用户没有访问权限。") from None
        except zipfile.BadZipFile:
            raise ExcelReadError("文件已损坏，或不是有效的 Excel 文件。") from None
        except InvalidFileException as exc:
            raise ExcelReadError(f"无法打开该文件：{exc}") from None
        except Exception as exc:
            log.exception("读取文件失败: %s", path)
            raise ExcelReadError(
                f"读取文件失败，文件可能已损坏或格式不受支持。\n\n详细信息：{exc}"
            ) from None

    return wrapper


def _check_cancel(cancel: Optional[CancelCallback]) -> None:
    if cancel is not None and cancel():
        raise LoadCancelled()


def _open_xlsx(path: str):
    try:
        with open(path, "rb") as handle:
            head = handle.read(8)
    except OSError as exc:
        raise ExcelReadError(f"无法打开文件：\n{path}\n\n{exc}") from None
    if head == _OLE_SIGNATURE:
        raise ExcelReadError(
            "不支持该文件：它是旧版 .xls 格式，或设置了打开密码。\n请在 Excel 中另存为 .xlsx 后重试。"
        )
    return load_workbook(path, read_only=True, data_only=True)


def _count_rows(worksheet, cancel: Optional[CancelCallback]) -> tuple[int, int]:
    """逐行遍历，得到真实的行数和列数。"""
    rows = 0
    width = 0
    for row in worksheet.iter_rows(values_only=True):
        _check_cancel(cancel)
        rows += 1
        width = max(width, len(row))
    return rows, width


@_user_facing
def read_workbook_meta(path: str, cancel: Optional[CancelCallback] = None) -> WorkbookMeta:
    """读取文件基本信息和全部页签的行数、列数。"""
    extension = os.path.splitext(path)[1].lower()
    if extension not in SUPPORTED_EXTENSIONS:
        raise ExcelReadError("不支持的文件格式，仅支持 .xlsx、.xlsm 和 .csv 文件。")

    stat = os.stat(path)
    if extension == ".csv":
        sheets = [_read_csv_meta(path, cancel)]
    else:
        sheets = _read_xlsx_meta(path, cancel)
    return WorkbookMeta(
        path=os.path.abspath(path),
        file_name=os.path.basename(path),
        size=stat.st_size,
        modified=datetime.fromtimestamp(stat.st_mtime),
        sheets=sheets,
    )


def _read_xlsx_meta(path: str, cancel: Optional[CancelCallback]) -> list[SheetInfo]:
    workbook = _open_xlsx(path)
    sheets = []
    try:
        for index, worksheet in enumerate(workbook.worksheets):
            _check_cancel(cancel)
            rows, columns = worksheet.max_row, worksheet.max_column
            # 文件没有记录范围，或只记录成 A1 时，记录不可信，需要实际数一遍
            if not rows or not columns or (rows == 1 and columns == 1):
                worksheet.reset_dimensions()
                rows, columns = _count_rows(worksheet, cancel)
            sheets.append(
                SheetInfo(
                    index=index,
                    name=worksheet.title,
                    row_count=rows,
                    column_count=columns,
                    hidden=worksheet.sheet_state != "visible",
                )
            )
    finally:
        workbook.close()
    return sheets


def _read_csv_meta(path: str, cancel: Optional[CancelCallback]) -> SheetInfo:
    encoding, delimiter = _detect_csv_format(path)
    rows = 0
    width = 0
    with open(path, "r", newline="", encoding=encoding) as handle:
        for row in csv.reader(handle, delimiter=delimiter):
            _check_cancel(cancel)
            rows += 1
            width = max(width, len(row))
    return SheetInfo(
        index=0,
        name=os.path.splitext(os.path.basename(path))[0],
        row_count=rows,
        column_count=width,
    )


@_user_facing
def read_sheet_page(
    path: str,
    sheet: SheetInfo,
    offset: int,
    limit: int,
    cancel: Optional[CancelCallback] = None,
) -> SheetPage:
    """读取某个页签中从 offset 开始的最多 limit 行（offset 从 0 开始）。"""
    if os.path.splitext(path)[1].lower() == ".csv":
        return _read_csv_page(path, sheet, offset, limit, cancel)
    return _read_xlsx_page(path, sheet, offset, limit, cancel)


def _read_xlsx_page(
    path: str, sheet: SheetInfo, offset: int, limit: int, cancel: Optional[CancelCallback]
) -> SheetPage:
    workbook = _open_xlsx(path)
    rows = []
    width = sheet.column_count
    try:
        worksheet = workbook.worksheets[sheet.index]
        # 清除文件记录的范围，否则 openpyxl 会在记录的行数处停止，后面的数据读不到
        worksheet.reset_dimensions()
        for row in worksheet.iter_rows(min_row=offset + 1, max_row=offset + limit, values_only=True):
            _check_cancel(cancel)
            width = max(width, len(row))
            rows.append(list(row))
    finally:
        workbook.close()
    return _build_page(rows, sheet, offset, limit, width)


def _read_csv_page(
    path: str, sheet: SheetInfo, offset: int, limit: int, cancel: Optional[CancelCallback]
) -> SheetPage:
    encoding, delimiter = _detect_csv_format(path)
    rows = []
    width = sheet.column_count
    with open(path, "r", newline="", encoding=encoding) as handle:
        for line_number, row in enumerate(csv.reader(handle, delimiter=delimiter)):
            if line_number < offset:
                continue
            if len(rows) >= limit:
                break
            _check_cancel(cancel)
            row = [cell if cell != "" else None for cell in row]
            width = max(width, len(row))
            rows.append(row)
    return _build_page(rows, sheet, offset, limit, width)


def _build_page(rows, sheet: SheetInfo, offset: int, limit: int, width: int) -> SheetPage:
    exhausted = len(rows) < limit
    for row in rows:
        row.extend([None] * (width - len(row)))
    if exhausted:
        total_rows = offset + len(rows)
    else:
        total_rows = max(sheet.row_count, offset + len(rows))
    return SheetPage(
        rows=rows,
        offset=offset,
        exhausted=exhausted,
        total_rows=total_rows,
        total_columns=max(sheet.column_count, width),
    )


def _detect_csv_format(path: str) -> tuple[str, str]:
    """判断 CSV 的编码和分隔符。"""
    with open(path, "rb") as handle:
        head = handle.read(65536)
    if head.startswith((b"\xff\xfe", b"\xfe\xff")):
        encodings = ("utf-16",)
    else:
        encodings = ("utf-8-sig", "gb18030")
    for encoding in encodings:
        try:
            text = head.decode(encoding)
        except UnicodeDecodeError:
            continue
        try:
            delimiter = csv.Sniffer().sniff(text, delimiters=",\t;|").delimiter
        except csv.Error:
            delimiter = ","
        return encoding, delimiter
    raise ExcelReadError("无法识别该 CSV 文件的编码。")

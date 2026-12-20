"""Excel / CSV 读取层。

只负责从文件中取出表格结构：页签列表和每个页签的字段，
不依赖任何界面代码，由后台线程直接调用。cancel 是一个返回布尔值的回调，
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

from app.services.errors import ExcelReadError, LoadCancelled, UserFacingError

log = logging.getLogger(__name__)

SUPPORTED_EXTENSIONS = (".xlsx", ".xlsm", ".csv")

# 旧版 .xls 和带密码的 xlsx 都是 OLE 容器，文件头相同
_OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

CancelCallback = Callable[[], bool]


@dataclass(frozen=True)
class Field:
    column: int             # 列序号，从 1 开始
    letter: str             # Excel 列标，如 A、B、AA
    name: Optional[str]     # 字段名（表头内容），None 表示表头为空


@dataclass(frozen=True)
class SheetStructure:
    index: int
    name: str
    hidden: bool
    fields: tuple[Field, ...]

    @property
    def field_count(self) -> int:
        return len(self.fields)


@dataclass
class WorkbookStructure:
    path: str
    file_name: str
    size: int
    modified: datetime
    sheets: list[SheetStructure]

    @property
    def table_name(self) -> str:
        """表格名：文件名去掉扩展名。"""
        return os.path.splitext(self.file_name)[0]


def is_supported(path: str) -> bool:
    return os.path.splitext(path)[1].lower() in SUPPORTED_EXTENSIONS


def column_letter(number: int) -> str:
    """1 -> A, 27 -> AA"""
    letters = ""
    while number > 0:
        number, remainder = divmod(number - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def format_value(value) -> str:
    """把单元格的值转成显示文本。"""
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


def _user_facing(func):
    """把各种底层异常转换成带中文说明的 ExcelReadError。"""

    @functools.wraps(func)
    def wrapper(path, *args, **kwargs):
        try:
            return func(path, *args, **kwargs)
        except (UserFacingError, LoadCancelled):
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


def open_xlsx_readonly(path: str):
    """以只读模式打开 xlsx/xlsm，并给出清晰的格式/密码提示。"""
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


def _extract_fields(row) -> tuple[Field, ...]:
    """把第一行表头转成字段列表，去掉末尾的空列。"""
    values = list(row)
    while values and _is_blank(values[-1]):
        values.pop()

    fields = []
    for position, value in enumerate(values, start=1):
        # 换行和多余空白折叠成一个空格，便于界面显示
        name = " ".join(format_value(value).split())
        fields.append(Field(column=position, letter=column_letter(position), name=name or None))
    return tuple(fields)


def _is_blank(value) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


@_user_facing
def read_workbook_structure(path: str, cancel: Optional[CancelCallback] = None) -> WorkbookStructure:
    """读取表格名、页签列表，以及每个页签第 1 行表头对应的字段。"""
    extension = os.path.splitext(path)[1].lower()
    if extension not in SUPPORTED_EXTENSIONS:
        raise ExcelReadError("不支持的文件格式，仅支持 .xlsx、.xlsm 和 .csv 文件。")

    stat = os.stat(path)
    if extension == ".csv":
        sheets = [_read_csv_structure(path, cancel)]
    else:
        sheets = _read_xlsx_structure(path, cancel)
    return WorkbookStructure(
        path=os.path.abspath(path),
        file_name=os.path.basename(path),
        size=stat.st_size,
        modified=datetime.fromtimestamp(stat.st_mtime),
        sheets=sheets,
    )


def _read_xlsx_structure(path: str, cancel: Optional[CancelCallback]) -> list[SheetStructure]:
    workbook = open_xlsx_readonly(path)
    sheets = []
    try:
        for index, worksheet in enumerate(workbook.worksheets):
            _check_cancel(cancel)
            # 清除文件中记录的范围，避免记录不准时漏掉表头右侧的列
            worksheet.reset_dimensions()
            first_row = next(worksheet.iter_rows(min_row=1, max_row=1, values_only=True), ())
            sheets.append(
                SheetStructure(
                    index=index,
                    name=worksheet.title,
                    hidden=worksheet.sheet_state != "visible",
                    fields=_extract_fields(first_row),
                )
            )
    finally:
        workbook.close()
    return sheets


def _read_csv_structure(path: str, cancel: Optional[CancelCallback]) -> SheetStructure:
    _check_cancel(cancel)
    encoding, delimiter = detect_csv_format(path)
    with open(path, "r", newline="", encoding=encoding) as handle:
        first_row = next(csv.reader(handle, delimiter=delimiter), [])
    return SheetStructure(
        index=0,
        name=os.path.splitext(os.path.basename(path))[0],
        hidden=False,
        fields=_extract_fields(first_row),
    )


def detect_csv_format(path: str) -> tuple[str, str]:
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

"""业务层通用异常：可以直接把消息展示给用户的错误。"""

from __future__ import annotations


class UserFacingError(Exception):
    """消息面向用户，可以直接弹窗提示。"""


class ExcelReadError(UserFacingError):
    """读取文件失败。"""


class ReconcileError(UserFacingError):
    """核对计算过程中的错误（字段缺失、金额格式不对等）。"""


class ExcelWriteError(UserFacingError):
    """保存结果文件失败。"""


class LoadCancelled(Exception):
    """后台任务被取消（例如用户关闭了窗口或切换了文件）。"""

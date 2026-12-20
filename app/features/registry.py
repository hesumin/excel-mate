"""功能注册表：新增功能时在这里登记，侧边栏会自动出现对应入口。"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Callable

from app.features.base import FeaturePage


@dataclass(frozen=True)
class Feature:
    key: str
    title: str
    description: str
    factory: Callable[[], FeaturePage]


def get_features() -> list[Feature]:
    from app.features.isrp_reconcile.page import IsrpReconcilePage
    from app.features.structure.page import StructurePage

    return [
        Feature(
            key="structure",
            title="表格结构",
            description="查看表格名称、包含的页签，以及每个页签的字段",
            factory=StructurePage,
        ),
        Feature(
            key="isrp_reconcile",
            title="ISRP 收入核对",
            description="核对销售明细与中台上游收入的收入金额，结果写入新页签",
            factory=IsrpReconcilePage,
        ),
    ]

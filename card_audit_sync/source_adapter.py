"""数据来源适配：本地 fixture 与共享异常类型。

真实网站只读采集已实现于 site_adapter.py（2026-09-09 已打通，仅登录+GET，
不写网站）；采集不可用时抛 SourceUnavailable，禁止用假数据代替。
"""
from __future__ import annotations

import json
import os
from typing import List, Optional

from .models import SourceRecord


class SourceUnavailable(RuntimeError):
    """网站采集不可用时抛出（凭据缺失/登录失败/页面结构变更等），禁止用假数据代替。"""


def _to_record(d: dict) -> SourceRecord:
    return SourceRecord(
        account=d.get("xbox_account") or d.get("account"),
        date=d.get("date"),
        country=d.get("country"),
        total_face=d.get("total_face") if "total_face" in d else d.get("总面额"),
        avg_rate=d.get("avg_rate") if "avg_rate" in d else d.get("平均汇率"),
        total_value=d.get("total_value") if "total_value" in d else d.get("总价值"),
        txn_count=d.get("txn_count") if "txn_count" in d else d.get("笔数"),
        raw=dict(d),
    )


def load_fixture(path: str) -> List[SourceRecord]:
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    records = data.get("records", data) if isinstance(data, dict) else data
    return [_to_record(r) for r in records]


# 真实网站只读采集已实现于 site_adapter.py；SourceUnavailable 由两个适配器共用。

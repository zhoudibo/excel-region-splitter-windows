"""Compatibility exports for V1 callers; V2 logic lives in engine/models."""

from __future__ import annotations

import re
from typing import Iterable, Sequence

from .engine import Mapping, header_alias_rank, match_row, normalize, tokenize
from .models import (
    DEFAULT_PRIMARY_HEADERS as REGION_HEADERS,
    DEFAULT_SECONDARY_HEADERS as MANAGER_HEADERS,
    MatchState,
    SheetRule,
    TableSpec,
)


def cell_matches_target(
    region_value: object,
    manager_value: object,
    target_region: str,
    mapping: Mapping,
) -> bool | None:
    state = match_row(region_value, manager_value, target_region, mapping)
    if state == MatchState.MATCH:
        return True
    if state == MatchState.NOT_MATCH:
        return False
    return None


def safe_filename(text: str, max_length: int = 100) -> str:
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", text).strip(" .")
    return (text or "未命名")[:max_length]


def unique_output_label(target: str, sources: Iterable[str]) -> str:
    source_text = "、".join(sorted({normalize(item) for item in sources if normalize(item)}))
    return safe_filename(f"{target}_{source_text}" if source_text else target)


def output_label(template: str, target: str, sources: Iterable[str]) -> str:
    source_text = "、".join(sorted({normalize(item) for item in sources if normalize(item)}))
    try:
        rendered = (template or "{target}_{sources}").format(target=target, sources=source_text)
    except (KeyError, ValueError) as exc:
        raise ValueError("输出文件名模板仅支持 {target} 和 {sources}") from exc
    return safe_filename(rendered.rstrip("_ -") or target)


def default_rule_for_sheet(name: str) -> SheetRule:
    if name == "对应关系":
        return SheetRule(name=name, mode="keep")
    detection = {
        "只有经理 且有重叠": "secondary",
        "只有地区": "primary",
        "地区+经理": "auto",
        "有地区": "both",
        "0进量代表": "both",
    }.get(name, "auto")
    empty_policy = "delete" if name == "0进量代表" else "keep_empty"
    return SheetRule(name=name, mode="split", empty_policy=empty_policy, detection=detection)

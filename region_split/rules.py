from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Iterable, Sequence


REGION_HEADERS = ("地区", "区域", "大区", "所属地区", "负责地区")
MANAGER_HEADERS = (
    "地区经理", "区域经理", "大区经理", "经理", "负责人", "责任人", "地区负责人"
)
TOKEN_SPLIT_RE = re.compile(r"[\s/\\、,，;；|｜&＋+]+")


def normalize(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return re.sub(r"\s+", "", text)


def tokenize(value: object) -> set[str]:
    text = normalize(value)
    if not text:
        return set()
    return {normalize(x) for x in TOKEN_SPLIT_RE.split(text) if normalize(x)}


@dataclass(frozen=True)
class Mapping:
    region_to_managers: dict[str, set[str]]
    manager_to_regions: dict[str, set[str]]

    @classmethod
    def from_rows(cls, rows: Iterable[Sequence[object]]) -> "Mapping":
        r2m: dict[str, set[str]] = {}
        m2r: dict[str, set[str]] = {}
        for row in rows:
            if len(row) < 2:
                continue
            region = normalize(row[0])
            managers = tokenize(row[1])
            if not region or region in REGION_HEADERS:
                continue
            r2m.setdefault(region, set()).update(managers)
            for manager in managers:
                m2r.setdefault(manager, set()).add(region)
        return cls(r2m, m2r)

    @property
    def regions(self) -> list[str]:
        return list(self.region_to_managers)


@dataclass(frozen=True)
class TableSpec:
    header_row: int
    first_data_row: int
    last_data_row: int
    first_col: int
    last_col: int
    region_col: int | None = None
    manager_col: int | None = None


@dataclass
class SheetRule:
    name: str
    mode: str = "split"  # split | keep | drop
    empty_policy: str = "keep_empty"  # keep_empty | delete
    detection: str = "auto"  # auto | region | manager | both
    remove_filtered_rows: bool = True
    region_headers: tuple[str, ...] = field(default_factory=lambda: REGION_HEADERS)
    manager_headers: tuple[str, ...] = field(default_factory=lambda: MANAGER_HEADERS)


def cell_matches_target(
    region_value: object,
    manager_value: object,
    target_region: str,
    mapping: Mapping,
) -> bool | None:
    """Return True/False for classified rows, None for structural/unclassified rows."""
    target = normalize(target_region)
    regions = tokenize(region_value)
    managers = tokenize(manager_value)
    known_regions = set(mapping.region_to_managers)
    known_managers = set(mapping.manager_to_regions)

    mentioned_regions = {r for r in regions if r in known_regions}
    mentioned_managers = {m for m in managers if m in known_managers}

    # Also accept a cell containing a known label plus harmless suffix/prefix.
    raw_region = normalize(region_value)
    raw_manager = normalize(manager_value)
    mentioned_regions.update(r for r in known_regions if r and r in raw_region)
    mentioned_managers.update(m for m in known_managers if m and m in raw_manager)

    if not mentioned_regions and not mentioned_managers:
        return None
    if target in mentioned_regions:
        return True
    return any(target in mapping.manager_to_regions.get(m, set()) for m in mentioned_managers)


def safe_filename(text: str, max_length: int = 100) -> str:
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", text).strip(" .")
    return (text or "未命名")[:max_length]


def header_alias_rank(value: object, aliases: Sequence[str]) -> int | None:
    """Return alias priority for an exact header label; lower is better."""
    actual = normalize(value)
    for index, alias in enumerate(aliases):
        if actual == normalize(alias):
            return index
    return None


def unique_output_label(region: str, managers: Iterable[str]) -> str:
    manager_text = "、".join(sorted({normalize(x) for x in managers if normalize(x)}))
    return safe_filename(f"{region}_{manager_text}" if manager_text else region)


def default_rule_for_sheet(name: str) -> SheetRule:
    if name == "对应关系":
        return SheetRule(name=name, mode="keep")
    detection = {
        "只有经理 且有重叠": "manager",
        "只有地区": "region",
        "地区+经理": "auto",
        "有地区": "both",
        "0进量代表": "both",
    }.get(name, "auto")
    empty_policy = "delete" if name == "0进量代表" else "keep_empty"
    return SheetRule(name=name, mode="split", empty_policy=empty_policy, detection=detection)

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Iterable, Sequence

from .models import MatchState, RowRange, SheetPlan, SheetRule, TableSpec


TOKEN_SPLIT_RE = re.compile(r"[\s/\\、,，;；|｜&＋+]+")
STRUCTURAL_LABELS = {"总计", "合计", "小计", "说明", "备注", "汇总", "标题"}


def normalize(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return re.sub(r"\s+", "", text)


def tokenize(value: object, separators: re.Pattern[str] = TOKEN_SPLIT_RE) -> set[str]:
    text = normalize(value)
    if not text:
        return set()
    return {normalize(item) for item in separators.split(text) if normalize(item)}


@dataclass(frozen=True)
class Mapping:
    target_to_sources: dict[str, set[str]]
    source_to_targets: dict[str, set[str]]

    @classmethod
    def empty(cls) -> "Mapping":
        return cls({}, {})

    @classmethod
    def from_rows(cls, rows: Iterable[Sequence[object]]) -> "Mapping":
        forward: dict[str, set[str]] = {}
        reverse: dict[str, set[str]] = {}
        header_targets = {
            "地区", "区域", "目标", "输出", "部门", "分类", "目标地区", "目标区域",
            "输出目标", "拆分目标", "目标部门", "目标分类",
        }
        header_sources = {
            "经理", "地区经理", "区域经理", "大区经理", "负责人", "责任人",
            "映射来源", "来源", "对应值", "拆分依据",
        }
        for row in rows:
            if len(row) < 2:
                continue
            target = normalize(row[0])
            sources = tokenize(row[1])
            if not target or target in header_targets or bool(sources & header_sources):
                continue
            forward.setdefault(target, set()).update(sources)
            for source in sources:
                reverse.setdefault(source, set()).add(target)
        return cls(forward, reverse)

    @property
    def targets(self) -> list[str]:
        return list(self.target_to_sources)

    @property
    def region_to_managers(self) -> dict[str, set[str]]:
        return self.target_to_sources

    @property
    def manager_to_regions(self) -> dict[str, set[str]]:
        return self.source_to_targets

    @property
    def regions(self) -> list[str]:
        return self.targets


def header_alias_rank(value: object, aliases: Sequence[str]) -> int | None:
    actual = normalize(value)
    for index, alias in enumerate(aliases):
        if actual == normalize(alias):
            return index
    return None


def _value(matrix: Sequence[Sequence[object]], row: int, col: int, first_row: int, first_col: int):
    rr, cc = row - first_row, col - first_col
    if rr < 0 or cc < 0 or rr >= len(matrix) or cc >= len(matrix[rr]):
        return None
    return matrix[rr][cc]


def detect_tables(
    matrix: Sequence[Sequence[object]],
    rule: SheetRule,
    *,
    first_row: int = 1,
    first_col: int = 1,
) -> list[TableSpec]:
    if not matrix:
        return []
    last_row = first_row + len(matrix) - 1
    last_col = first_col + max((len(row) for row in matrix), default=0) - 1
    if rule.manual_tables:
        result = []
        for item in rule.manual_tables:
            result.append(TableSpec(
                header_start_row=item.header_start_row,
                header_end_row=item.header_end_row,
                first_data_row=item.data_start_row,
                last_data_row=item.data_end_row or last_row,
                first_col=item.first_col,
                last_col=item.last_col or last_col,
                primary_col=item.primary_col,
                secondary_col=item.secondary_col,
                source="manual",
            ))
        return result

    header_hits: dict[int, dict[str, list[tuple[int, int]]]] = {}
    for rr, row in enumerate(matrix, start=first_row):
        for cc, value in enumerate(row, start=first_col):
            primary_rank = header_alias_rank(value, rule.primary_headers)
            secondary_rank = header_alias_rank(value, rule.secondary_headers)
            if primary_rank is not None:
                header_hits.setdefault(rr, {"primary": [], "secondary": []})["primary"].append((primary_rank, cc))
            if secondary_rank is not None:
                header_hits.setdefault(rr, {"primary": [], "secondary": []})["secondary"].append((secondary_rank, cc))

    tables: list[TableSpec] = []
    hit_rows = sorted(header_hits)
    bands: list[list[int]] = []
    for row_num in hit_rows:
        if bands and row_num == bands[-1][-1] + 1:
            bands[-1].append(row_num)
        else:
            bands.append([row_num])
    for index, band in enumerate(bands):
        header_start, header_row = band[0], band[-1]
        hits = {"primary": [], "secondary": []}
        for row_num in band:
            hits["primary"].extend(header_hits[row_num]["primary"])
            hits["secondary"].extend(header_hits[row_num]["secondary"])
        primary_col = min(hits["primary"])[1] if hits["primary"] else None
        secondary_col = min(hits["secondary"])[1] if hits["secondary"] else None
        if rule.detection in {"primary", "region"} and primary_col is None:
            continue
        if rule.detection in {"secondary", "manager"} and secondary_col is None:
            continue
        if rule.detection == "both" and (primary_col is None or secondary_col is None):
            continue
        if primary_col is None and secondary_col is None:
            continue
        next_header = bands[index + 1][0] if index + 1 < len(bands) else last_row + 1
        end = min(last_row, next_header - 1)
        key_cols = [col for col in (primary_col, secondary_col) if col is not None]
        blank_run = 0
        last_classified = header_row
        for row_num in range(header_row + 1, end + 1):
            has_key = any(normalize(_value(matrix, row_num, col, first_row, first_col)) for col in key_cols)
            if has_key:
                blank_run = 0
                last_classified = row_num
            else:
                blank_run += 1
                if rule.blank_run_limit > 0 and blank_run >= rule.blank_run_limit:
                    end = max(last_classified, row_num - blank_run)
                    break
        if end >= header_row + 1:
            tables.append(TableSpec(
                header_start_row=header_start,
                header_end_row=header_row,
                first_data_row=header_row + 1,
                last_data_row=end,
                first_col=first_col,
                last_col=last_col,
                primary_col=primary_col,
                secondary_col=secondary_col,
            ))
    return tables


def detect_split_tables(
    matrix: Sequence[Sequence[object]],
    rule: SheetRule,
    *,
    first_row: int = 1,
    first_col: int = 1,
) -> list[TableSpec]:
    """Detect vertical tables for the V3 single-column workflow.

    A completely blank row separates table blocks.  Inside each block the
    first row containing both a value in the chosen split column and at least
    two populated cells is treated as the final header row.  Title rows above
    it remain untouched.  Users can provide header rows manually when a sheet
    has an unusual multi-line header.
    """
    split_col = rule.split_column
    if not matrix or split_col is None:
        return []
    last_row = first_row + len(matrix) - 1
    workbook_last_col = first_col + max((len(row) for row in matrix), default=0) - 1

    if rule.manual_tables:
        return [
            TableSpec(
                header_start_row=item.header_start_row,
                header_end_row=item.header_end_row,
                first_data_row=item.data_start_row,
                last_data_row=item.data_end_row or last_row,
                first_col=item.first_col,
                last_col=item.last_col or workbook_last_col,
                primary_col=split_col,
                secondary_col=None,
                source="manual-single-column",
            )
            for item in rule.manual_tables
        ]

    def row_values(row_num: int) -> list[object]:
        return list(matrix[row_num - first_row])

    def populated_columns(row_num: int) -> list[int]:
        return [
            first_col + offset
            for offset, value in enumerate(row_values(row_num))
            if normalize(value)
        ]

    bands: list[tuple[int, int]] = []
    start: int | None = None
    for row_num in range(first_row, last_row + 1):
        has_content = bool(populated_columns(row_num))
        if has_content and start is None:
            start = row_num
        elif not has_content and start is not None:
            bands.append((start, row_num - 1))
            start = None
    if start is not None:
        bands.append((start, last_row))

    tables: list[TableSpec] = []
    for band_start, band_end in bands:
        header_row: int | None = None
        for row_num in range(band_start, band_end):
            selected = normalize(_value(matrix, row_num, split_col, first_row, first_col))
            later_has_value = any(
                normalize(_value(matrix, later, split_col, first_row, first_col))
                for later in range(row_num + 1, band_end + 1)
            )
            if selected and len(populated_columns(row_num)) >= 2 and later_has_value:
                header_row = row_num
                break
        if header_row is None:
            continue
        used_cols = sorted({
            col
            for row_num in range(band_start, band_end + 1)
            for col in populated_columns(row_num)
        })
        if not used_cols:
            continue
        tables.append(TableSpec(
            header_start_row=band_start,
            header_end_row=header_row,
            first_data_row=header_row + 1,
            last_data_row=band_end,
            first_col=used_cols[0],
            last_col=used_cols[-1],
            primary_col=split_col,
            secondary_col=None,
            source="auto-single-column",
        ))
    return tables


def match_row(
    primary_value: object,
    secondary_value: object,
    target: str,
    mapping: Mapping,
    *,
    unknown_policy: str = "keep",
) -> MatchState:
    target = normalize(target)
    direct_tokens = tokenize(primary_value)
    source_tokens = tokenize(secondary_value)
    if (direct_tokens or source_tokens) and (direct_tokens | source_tokens) <= STRUCTURAL_LABELS:
        return MatchState.STRUCTURAL
    known_targets = set(mapping.targets)
    known_sources = set(mapping.source_to_targets)

    # When there is no mapping table, discovered primary values are the targets.
    # Other non-empty primary tokens therefore represent explicit non-matches.
    direct_mentions = set(direct_tokens) if not known_targets else {
        item for item in direct_tokens if item in known_targets or item == target
    }
    source_mentions = set(source_tokens) if not known_targets and not known_sources else {
        item for item in source_tokens if item in known_sources
    }
    raw_primary = normalize(primary_value)
    raw_secondary = normalize(secondary_value)
    direct_mentions.update(item for item in known_targets if item and item in raw_primary)
    source_mentions.update(item for item in known_sources if item and item in raw_secondary)

    direct_match = target in direct_mentions or target in direct_tokens or (
        not known_targets and not known_sources and target in source_mentions
    )
    mapped_match = any(target in mapping.source_to_targets.get(item, set()) for item in source_mentions)
    if direct_match or mapped_match:
        return MatchState.MATCH
    if direct_mentions or source_mentions:
        return MatchState.NOT_MATCH
    if raw_primary or raw_secondary:
        return MatchState.NOT_MATCH if unknown_policy == "remove" else MatchState.STRUCTURAL
    return MatchState.STRUCTURAL


def plan_sheet(
    sheet_name: str,
    matrix: Sequence[Sequence[object]],
    tables: Sequence[TableSpec],
    target: str,
    mapping: Mapping,
    rule: SheetRule,
    *,
    first_row: int = 1,
    first_col: int = 1,
) -> SheetPlan:
    plan = SheetPlan(sheet_name=sheet_name, target=target, table_count=len(tables))
    outcomes: dict[int, set[MatchState]] = {}
    row_parts: dict[int, list[tuple[MatchState, int, int]]] = {}
    for table in tables:
        for row_num in range(table.first_data_row, table.last_data_row + 1):
            primary = _value(matrix, row_num, table.primary_col, first_row, first_col) if table.primary_col else None
            secondary = _value(matrix, row_num, table.secondary_col, first_row, first_col) if table.secondary_col else None
            state = match_row(primary, secondary, target, mapping, unknown_policy=rule.unknown_policy)
            outcomes.setdefault(row_num, set()).add(state)
            row_parts.setdefault(row_num, []).append((state, table.first_col, table.last_col))

    for row_num, states in outcomes.items():
        if MatchState.MATCH in states:
            plan.kept_rows.add(row_num)
            if MatchState.NOT_MATCH in states:
                matched_ranges = [
                    (first, last) for state, first, last in row_parts[row_num] if state == MatchState.MATCH
                ]
                for state, first, last in row_parts[row_num]:
                    if state != MatchState.NOT_MATCH:
                        continue
                    overlaps_match = any(not (last < m_first or first > m_last) for m_first, m_last in matched_ranges)
                    if overlaps_match:
                        plan.warnings.append(
                            f"第{row_num}行存在重叠的横向表格，未清空可能影响命中表格的范围 {first}:{last}"
                        )
                    else:
                        plan.clear_ranges.append(RowRange(row_num, first, last))
                plan.warnings.append(f"第{row_num}行为横向多表共享行，已保留命中表并清空未命中表数据")
        elif MatchState.NOT_MATCH in states:
            if rule.remove_filtered_rows:
                plan.removed_rows.add(row_num)
            else:
                for _, first, last in row_parts[row_num]:
                    plan.clear_ranges.append(RowRange(row_num, first, last))
        else:
            plan.structural_rows.add(row_num)
    return plan


def discover_targets(
    matrix: Sequence[Sequence[object]],
    tables: Sequence[TableSpec],
    *,
    first_row: int = 1,
    first_col: int = 1,
) -> list[str]:
    targets: list[str] = []
    seen: set[str] = set()
    for table in tables:
        discovery_col = table.primary_col or table.secondary_col
        if discovery_col is None:
            continue
        for row_num in range(table.first_data_row, table.last_data_row + 1):
            for token in tokenize(_value(matrix, row_num, discovery_col, first_row, first_col)):
                if token and token not in STRUCTURAL_LABELS and token not in seen:
                    seen.add(token)
                    targets.append(token)
    return targets

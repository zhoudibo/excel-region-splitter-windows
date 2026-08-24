from __future__ import annotations

from dataclasses import asdict, dataclass, field
from enum import Enum
from typing import Any


DEFAULT_PRIMARY_HEADERS = ("地区", "区域", "所属地区", "负责地区", "大区")
DEFAULT_SECONDARY_HEADERS = (
    "地区经理", "区域经理", "大区经理", "经理", "负责人", "责任人", "地区负责人"
)


class MatchState(str, Enum):
    MATCH = "match"
    NOT_MATCH = "not_match"
    STRUCTURAL = "structural"
    CONFLICT = "conflict"


@dataclass(frozen=True)
class TableSpec:
    header_start_row: int
    header_end_row: int
    first_data_row: int
    last_data_row: int
    first_col: int
    last_col: int
    primary_col: int | None = None
    secondary_col: int | None = None
    source: str = "auto"

    @property
    def header_row(self) -> int:
        """V1 compatibility alias."""
        return self.header_end_row

    @property
    def region_col(self) -> int | None:
        return self.primary_col

    @property
    def manager_col(self) -> int | None:
        return self.secondary_col


@dataclass
class ManualTableRule:
    header_start_row: int
    header_end_row: int
    data_start_row: int
    data_end_row: int | None = None
    first_col: int = 1
    last_col: int | None = None
    primary_col: int | None = None
    secondary_col: int | None = None


@dataclass
class SheetRule:
    name: str
    mode: str = "split"  # split | keep | drop
    empty_policy: str = "keep_empty"  # keep_empty | delete
    # V3: every split sheet has exactly one split column.  Values in this
    # column are output categories directly; no mapping/auxiliary field is
    # required.
    split_column: int | None = None
    detection: str = "auto"  # auto | primary | secondary | both
    remove_filtered_rows: bool = True
    primary_headers: tuple[str, ...] = field(default_factory=lambda: DEFAULT_PRIMARY_HEADERS)
    secondary_headers: tuple[str, ...] = field(default_factory=lambda: DEFAULT_SECONDARY_HEADERS)
    manual_tables: list[ManualTableRule] = field(default_factory=list)
    unknown_policy: str = "keep"  # keep | remove
    # 0 avoids truncating sparse tables. A following recognized header still
    # closes the current table, while blank/title/total rows remain structural.
    blank_run_limit: int = 0

    @property
    def region_headers(self) -> tuple[str, ...]:
        return self.primary_headers

    @property
    def manager_headers(self) -> tuple[str, ...]:
        return self.secondary_headers


@dataclass
class SplitConfig:
    schema_version: int = 3
    mapping_sheet: str = "对应关系"
    mapping_target_col: int = 1
    mapping_source_col: int = 2
    output_name_template: str = "{value}"
    sheets: list[SheetRule] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class RowRange:
    row: int
    first_col: int
    last_col: int


@dataclass
class SheetPlan:
    sheet_name: str
    target: str
    table_count: int
    kept_rows: set[int] = field(default_factory=set)
    removed_rows: set[int] = field(default_factory=set)
    clear_ranges: list[RowRange] = field(default_factory=list)
    structural_rows: set[int] = field(default_factory=set)
    conflicts: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def kept_count(self) -> int:
        return len(self.kept_rows)

    @property
    def removed_count(self) -> int:
        return len(self.removed_rows)

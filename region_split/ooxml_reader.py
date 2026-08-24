"""Small, dependency-free OOXML reader used for preflight tests and diagnostics.

It intentionally reads values only.  Production output is still created by
Excel/WPS automation so styles and embedded objects are preserved by Office.
"""

from __future__ import annotations

import posixpath
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile


MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CELL_REF_RE = re.compile(r"([A-Z]+)(\d+)")


def _column_number(letters: str) -> int:
    result = 0
    for char in letters:
        result = result * 26 + ord(char) - 64
    return result


def _cell_position(reference: str) -> tuple[int, int]:
    match = CELL_REF_RE.fullmatch(reference)
    if not match:
        raise ValueError(f"Invalid OOXML cell reference: {reference}")
    return int(match.group(2)), _column_number(match.group(1))


def _shared_strings(archive: ZipFile) -> list[str]:
    try:
        root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    return ["".join(item.itertext()) for item in root.findall(f"{{{MAIN_NS}}}si")]


def _cell_value(cell: ET.Element, shared: list[str]):
    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        node = cell.find(f"{{{MAIN_NS}}}is")
        return "".join(node.itertext()) if node is not None else ""
    node = cell.find(f"{{{MAIN_NS}}}v")
    if node is None or node.text is None:
        formula = cell.find(f"{{{MAIN_NS}}}f")
        return f"={formula.text}" if formula is not None and formula.text else None
    text = node.text
    if cell_type == "s":
        return shared[int(text)]
    if cell_type in {"str", "e"}:
        return text
    if cell_type == "b":
        return text == "1"
    try:
        number = float(text)
        return int(number) if number.is_integer() else number
    except ValueError:
        return text


def read_workbook_values(path: str | Path) -> dict[str, list[list[object]]]:
    """Return sheet-name -> rectangular value matrix for an xlsx/xlsm file."""
    with ZipFile(path) as archive:
        shared = _shared_strings(archive)
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        rels_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        rels = {
            item.get("Id"): item.get("Target")
            for item in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")
        }
        result: dict[str, list[list[object]]] = {}
        sheets = workbook.find(f"{{{MAIN_NS}}}sheets")
        if sheets is None:
            return result
        for sheet in sheets:
            name = sheet.get("name") or "Sheet"
            rel_id = sheet.get(f"{{{REL_NS}}}id")
            target = rels.get(rel_id, "")
            if target.startswith("/"):
                member = target.lstrip("/")
            else:
                member = posixpath.normpath(posixpath.join("xl", target))
            root = ET.fromstring(archive.read(member))
            cells: dict[tuple[int, int], object] = {}
            max_row = max_col = 0
            for cell in root.findall(f".//{{{MAIN_NS}}}c"):
                reference = cell.get("r")
                if not reference:
                    continue
                row, col = _cell_position(reference)
                cells[(row, col)] = _cell_value(cell, shared)
                max_row, max_col = max(max_row, row), max(max_col, col)
            matrix = [[None for _ in range(max_col)] for _ in range(max_row)]
            for (row, col), value in cells.items():
                matrix[row - 1][col - 1] = value
            result[name] = matrix
        return result

from __future__ import annotations

import re


def split_headers(text: str) -> tuple[str, ...]:
    return tuple(item.strip() for item in re.split(r"[、,，;；|]+", text) if item.strip())


def column_number(value: str) -> int | None:
    text = value.strip().upper()
    if not text or text == "-":
        return None
    if text.isdigit():
        return int(text)
    if not text.isalpha():
        raise ValueError(f"无效列标识：{value}")
    result = 0
    for char in text:
        result = result * 26 + ord(char) - ord("A") + 1
    return result


def header_rows(value: str) -> tuple[int, int] | None:
    text = value.strip().replace("～", "-").replace("~", "-")
    if not text:
        return None
    parts = text.split("-", 1)
    start = int(parts[0])
    end = int(parts[1]) if len(parts) == 2 else start
    if start < 1 or end < start:
        raise ValueError(f"无效表头范围：{value}")
    return start, end


def manual_parts(value: str) -> list[str]:
    return [item.strip() for item in re.split(r"[;；\n]+", value) if item.strip()]

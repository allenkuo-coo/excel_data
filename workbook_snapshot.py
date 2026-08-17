"""Read the cached values and formatting from the two local XLSM templates.

The dashboard uses these files only as an immutable historical/template
baseline.  Live market data is supplied by the Astron HTTP API.  Keeping this
reader dependency-free also lets the Windows scheduled task run without Excel
COM or openpyxl.
"""

from __future__ import annotations

from collections import Counter
from datetime import datetime, timezone
from pathlib import Path, PurePosixPath
import re
import threading
from xml.etree import ElementTree as ET
from zipfile import ZipFile


MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"m": MAIN_NS, "r": REL_NS, "p": PKG_REL_NS}
CELL_REF_RE = re.compile(r"^([A-Z]+)([0-9]+)$")


def column_number(column: str) -> int:
    value = 0
    for char in column:
        value = value * 26 + ord(char) - 64
    return value


def column_letter(index: int) -> str:
    value = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        value = chr(65 + remainder) + value
    return value


def _argb_to_css(value: str | None) -> str | None:
    if not value:
        return None
    value = value.strip().lstrip("#")
    if len(value) == 8:
        value = value[2:]
    if len(value) == 6 and value.upper() not in {"000000", "FFFFFF"}:
        return f"#{value.upper()}"
    return None


class WorkbookSnapshotStore:
    """Lazy, mtime-aware XLSM cache with a DB-import-compatible interface."""

    def __init__(self, base_dir: Path, workbook_files: dict[str, str]):
        self.base_dir = Path(base_dir)
        self.workbook_files = dict(workbook_files)
        self._book_cache: dict[str, dict] = {}
        self._sheet_cache: dict[tuple[str, str, int], dict] = {}
        self._lock = threading.RLock()

    def _path(self, workbook_name: str) -> Path:
        filename = self.workbook_files.get(workbook_name, workbook_name)
        path = self.base_dir / filename
        if not path.is_file():
            raise FileNotFoundError(f"Excel baseline not found: {path}")
        return path

    @staticmethod
    def _shared_strings(archive: ZipFile) -> list[str]:
        name = "xl/sharedStrings.xml"
        if name not in archive.namelist():
            return []
        root = ET.fromstring(archive.read(name))
        values = []
        for item in root.findall("m:si", NS):
            values.append("".join(node.text or "" for node in item.findall(".//m:t", NS)))
        return values

    @staticmethod
    def _styles(archive: ZipFile) -> list[dict]:
        name = "xl/styles.xml"
        if name not in archive.namelist():
            return []
        root = ET.fromstring(archive.read(name))
        fonts = []
        for font in root.findall("m:fonts/m:font", NS):
            color = font.find("m:color", NS)
            fonts.append(
                {
                    "bold": font.find("m:b", NS) is not None,
                    "color": _argb_to_css(color.get("rgb") if color is not None else None),
                }
            )
        fills = []
        for fill in root.findall("m:fills/m:fill", NS):
            foreground = fill.find("m:patternFill/m:fgColor", NS)
            fills.append(_argb_to_css(foreground.get("rgb") if foreground is not None else None))
        result = []
        for xf in root.findall("m:cellXfs/m:xf", NS):
            font_id = int(xf.get("fontId", "0"))
            fill_id = int(xf.get("fillId", "0"))
            font = fonts[font_id] if font_id < len(fonts) else {}
            result.append(
                {
                    "fill_color": fills[fill_id] if fill_id < len(fills) else None,
                    "font_color": font.get("color"),
                    "font_bold": bool(font.get("bold")),
                }
            )
        return result

    def _book(self, workbook_name: str) -> dict:
        path = self._path(workbook_name)
        mtime_ns = path.stat().st_mtime_ns
        with self._lock:
            cached = self._book_cache.get(workbook_name)
            if cached and cached["mtime_ns"] == mtime_ns:
                return cached
        with ZipFile(path) as archive:
            workbook = ET.fromstring(archive.read("xl/workbook.xml"))
            relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
            targets = {
                node.get("Id"): node.get("Target")
                for node in relationships.findall("p:Relationship", NS)
            }
            sheets = []
            for index, node in enumerate(workbook.findall("m:sheets/m:sheet", NS), start=1):
                rel_id = node.get(f"{{{REL_NS}}}id")
                target = targets.get(rel_id, "")
                target_path = str(PurePosixPath("xl") / target).replace("xl/../", "")
                sheets.append(
                    {
                        "sheet_name": node.get("name"),
                        "sheet_index": index,
                        "state": node.get("state", "visible"),
                        "target": target_path,
                    }
                )
            result = {
                "mtime_ns": mtime_ns,
                "source_mtime": datetime.fromtimestamp(path.stat().st_mtime, timezone.utc).isoformat(),
                "path": path,
                "sheets": sheets,
                "shared_strings": self._shared_strings(archive),
                "styles": self._styles(archive),
            }
        with self._lock:
            self._book_cache[workbook_name] = result
            stale = [key for key in self._sheet_cache if key[0] == workbook_name and key[2] != mtime_ns]
            for key in stale:
                self._sheet_cache.pop(key, None)
        return result

    def _sheet(self, workbook_name: str, sheet_name: str) -> dict:
        book = self._book(workbook_name)
        cache_key = (workbook_name, sheet_name, book["mtime_ns"])
        with self._lock:
            cached = self._sheet_cache.get(cache_key)
            if cached is not None:
                return cached
        meta = next((row for row in book["sheets"] if row["sheet_name"] == sheet_name), None)
        if meta is None:
            raise KeyError(f"Unknown sheet {workbook_name}/{sheet_name}")
        with ZipFile(book["path"]) as archive:
            root = ET.fromstring(archive.read(meta["target"]))
        cells = []
        counts = Counter()
        min_row = min_col = None
        max_row = max_col = 0
        for node in root.findall(".//m:sheetData/m:row/m:c", NS):
            reference = node.get("r", "")
            match = CELL_REF_RE.match(reference)
            if not match:
                continue
            col_index = column_number(match.group(1))
            row_index = int(match.group(2))
            value_node = node.find("m:v", NS)
            formula_node = node.find("m:f", NS)
            cell_type = node.get("t")
            raw = value_node.text if value_node is not None else None
            if cell_type == "s" and raw not in (None, ""):
                position = int(raw)
                value = book["shared_strings"][position] if position < len(book["shared_strings"]) else raw
            elif cell_type == "inlineStr":
                value = "".join(item.text or "" for item in node.findall(".//m:is/m:t", NS))
            elif cell_type == "b":
                value = "TRUE" if raw == "1" else "FALSE"
            else:
                value = raw
            formula = formula_node.text if formula_node is not None else None
            if value in (None, "") and not formula:
                continue
            style_id = int(node.get("s", "0"))
            style = book["styles"][style_id] if style_id < len(book["styles"]) else {}
            cells.append(
                {
                    "row_index": row_index,
                    "col_index": col_index,
                    "value_text": value,
                    "formula_text": formula,
                    "style_id": style_id,
                    "fill_color": style.get("fill_color"),
                    "font_color": style.get("font_color"),
                    "font_bold": style.get("font_bold", False),
                }
            )
            counts[col_index] += 1
            min_row = row_index if min_row is None else min(min_row, row_index)
            min_col = col_index if min_col is None else min(min_col, col_index)
            max_row = max(max_row, row_index)
            max_col = max(max_col, col_index)
        cells.sort(key=lambda item: (item["row_index"], item["col_index"]))
        result = {
            **meta,
            "min_row": min_row,
            "min_col": min_col,
            "max_row": max_row or None,
            "max_col": max_col or None,
            "populated_col_count": len(counts),
            "non_empty_count": len(cells),
            "source_mtime": book["source_mtime"],
            "columns": [
                {"col_index": index, "col_letter": column_letter(index), "non_empty_count": counts[index]}
                for index in sorted(counts)
            ],
            "cells": cells,
        }
        with self._lock:
            self._sheet_cache[cache_key] = result
        return result

    def sheet_names(self, workbook_name: str) -> list[dict]:
        book = self._book(workbook_name)
        return [
            {
                **{key: value for key, value in meta.items() if key != "target"},
                "min_row": None, "min_col": None, "max_row": None, "max_col": None,
                "populated_col_count": None, "non_empty_count": None,
                "source_mtime": book["source_mtime"],
            }
            for meta in book["sheets"]
        ]

    def sheet_metadata(self, workbook_name: str, sheet_name: str) -> dict:
        return {
            key: value
            for key, value in self._sheet(workbook_name, sheet_name).items()
            if key not in {"cells", "columns", "target"}
        }

    def columns(self, workbook_name: str, sheet_name: str) -> list[dict]:
        return [dict(row) for row in self._sheet(workbook_name, sheet_name)["columns"]]

    def cells(self, workbook_name: str, sheet_name: str) -> list[dict]:
        return [dict(row) for row in self._sheet(workbook_name, sheet_name)["cells"]]

    def baseline_rows(self, workbook_name: str, sheet_name: str, columns, start_row: int) -> list[dict]:
        allowed = set(columns)
        maximum = max(column_number(column) for column in allowed)
        grouped: dict[int, dict] = {}
        for cell in self._sheet(workbook_name, sheet_name)["cells"]:
            if cell["row_index"] < start_row or cell["col_index"] > maximum:
                continue
            column = column_letter(cell["col_index"])
            if column in allowed:
                grouped.setdefault(cell["row_index"], {})[column] = cell.get("value_text")
        return [dict(values, row_index=row_index) for row_index, values in sorted(grouped.items())]

    def headers(self, workbook_name: str, sheet_name: str, columns, header_rows=(1, 2)) -> list[tuple[str, str]]:
        allowed_rows = set(header_rows)
        allowed_columns = set(columns)
        values: dict[str, list[str]] = {}
        for cell in self._sheet(workbook_name, sheet_name)["cells"]:
            if cell["row_index"] not in allowed_rows:
                continue
            column = column_letter(cell["col_index"])
            if column not in allowed_columns:
                continue
            text = str(cell.get("value_text") or "").strip()
            if text and text not in values.setdefault(column, []):
                values[column].append(text)
        return [(column, f"{column} {' / '.join(values.get(column, []))}".strip()) for column in columns]

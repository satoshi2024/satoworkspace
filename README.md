"""Excel specification diff auto-marker with Tkinter GUI.

Processes a workbook containing:
1. A diff summary sheet (e.g. ``Sheet2``) listing changes by ``機能ID``.
2. A target version sheet (e.g. ``機能要件_個人住民税_V6.0``) to mark up.
3. A reference ``6.0`` sheet to copy newly added rows from.
"""

from __future__ import annotations

import difflib
import math
import os
import re
import threading
import tkinter as tk
import unicodedata
from copy import copy
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Callable

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.merge import MergedCellRange


YELLOW_FILL = PatternFill(fill_type="solid", fgColor="FFFF00")
GREY_FILL = PatternFill(fill_type="solid", fgColor="808080")
RED_RGB = "FFFF0000"
BLACK_RGB = "FF000000"
GREY_RGB = "FF808080"
EXCEL_MAX_ROW = 1048576

# Mapping from Sheet2 Col C letter -> (target_col_index, label)
COLUMN_MAPPING_OPTIONS: list[tuple[str, int, str]] = [
    ("H", 7, "H → G (機能要件)"),
    ("K", 10, "K → J (要件の考え方・理由)"),
    ("E", 5, "E → E (機能名称)"),
    ("D", 4, "D → D (枝番)"),
    ("I", 8, "I → H (実装区分)"),
    ("J", 9, "J → I (備考)"),
]

DEFAULT_COL_MAPPING: dict[str, int] = {
    code: target_col for code, target_col, _ in COLUMN_MAPPING_OPTIONS
}


def normalize_id(val: object) -> str:
    """Normalize a 機能ID by stripping whitespace and leading zeros."""
    if val is None or isinstance(val, bool):
        return ""
    if isinstance(val, int):
        s = str(val)
    elif isinstance(val, float):
        s = str(int(val)) if val.is_integer() else str(val).strip()
    else:
        s = str(val).strip()
    if not s:
        return ""
    if s.isascii() and s.isdigit():
        return s.lstrip("0") or "0"
    return s


def normalize_text(val: object) -> str:
    """Convert cell value (including CellRichText) to normalized LF text."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return str(val)
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        return str(int(val)) if val.is_integer() else str(val)
    text = str(val)
    text = text.replace("_x000D_\n", "\n")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return text


def normalize_func_name(val: object, nfkc: bool = False) -> str:
    """Normalize 機能名称 by removing whitespace (and optionally NFKC)."""
    text = normalize_text(val)
    if nfkc:
        text = unicodedata.normalize("NFKC", text)
    return re.sub(r"\s+", "", text)


def classify_action(b_val: object, c_val: object) -> str:
    """Classify a summary row into 'add', 'delete', 'modify', or 'skip'."""
    b_str = normalize_text(b_val).strip()
    _ = normalize_text(c_val).strip().upper()
    if "新增" in b_str or "追加" in b_str:
        return "add"
    if "除" in b_str:
        return "delete"
    if any(k in b_str for k in ("修改", "改修", "変更", "变更")):
        return "modify"
    return "skip"


def build_diff_runs(old_text: str, new_text: str) -> list[tuple[str, bool]]:
    """Return merged (segment, is_red) runs representing new_text vs old_text."""
    if not new_text:
        return []
    matcher = difflib.SequenceMatcher(None, old_text, new_text, autojunk=False)
    raw_runs: list[tuple[str, bool]] = []
    for tag, _i1, _i2, j1, j2 in matcher.get_opcodes():
        if j1 == j2:
            continue
        seg = new_text[j1:j2]
        if tag == "equal":
            raw_runs.append((seg, False))
        elif tag in ("replace", "insert"):
            raw_runs.append((seg, True))
        # 'delete' has j1 == j2 and deleted text is omitted per requirement

    merged: list[tuple[str, bool]] = []
    for seg, is_red in raw_runs:
        if not seg:
            continue
        if merged and merged[-1][1] == is_red:
            merged[-1] = (merged[-1][0] + seg, is_red)
        else:
            merged.append((seg, is_red))
    return merged


def _is_white_font(font: Font | InlineFont | None) -> bool:
    """Return True if font color is white (used to hide repeated sub-row text)."""
    if font is None or font.color is None:
        return False
    color = font.color
    if color.type == "rgb":
        hex_rgb = str(color.rgb or "").strip()
        if len(hex_rgb) >= 6:
            try:
                r = int(hex_rgb[-6:-4], 16)
                g = int(hex_rgb[-4:-2], 16)
                b = int(hex_rgb[-2:], 16)
                return r >= 245 and g >= 245 and b >= 245
            except ValueError:
                return False
        return False
    if color.type == "theme":
        tint = float(color.tint) if isinstance(color.tint, (int, float)) else 0.0
        return color.theme == 0 and tint >= -0.05
    if color.type == "indexed":
        return color.indexed in (1, 9)
    return False


def _mask_white_font_for_grey_bg(cell: openpyxl.cell.cell.Cell) -> None:
    """Change hidden white fonts to matching grey so they stay invisible on grey rows."""
    if isinstance(cell, MergedCell):
        return
    if _is_white_font(cell.font):
        new_font = copy(cell.font)
        new_font.color = GREY_RGB
        cell.font = new_font
    if isinstance(cell.value, CellRichText):
        changed = False
        new_blocks: list[TextBlock | str] = []
        for item in cell.value:
            if isinstance(item, TextBlock) and _is_white_font(item.font):
                new_ifont = copy(item.font)
                new_ifont.color = GREY_RGB
                new_blocks.append(TextBlock(new_ifont, item.text))
                changed = True
            else:
                new_blocks.append(item)
        if changed:
            cell.value = CellRichText(new_blocks)


def get_merge_map(
    ws: openpyxl.worksheet.worksheet.Worksheet,
) -> dict[tuple[int, int], tuple[int, int, int, int]]:
    """Map every (row, col) inside a merged range to (min_col, min_row, max_col, max_row)."""
    merge_map: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    for rng in ws.merged_cells.ranges:
        bounds = (rng.min_col, rng.min_row, rng.max_col, rng.max_row)
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                merge_map[(r, c)] = bounds
    return merge_map


def get_cell_value_through_merge(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    col: int,
    merge_map: dict[tuple[int, int], tuple[int, int, int, int]],
) -> object:
    """Read a cell's value, resolving merged cells to their top-left anchor."""
    bounds = merge_map.get((row, col))
    if bounds is not None:
        return ws.cell(bounds[1], bounds[0]).value
    return ws.cell(row, col).value


def apply_diff_to_cell(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    col: int,
    old_text: str,
    new_text: str,
    merge_map: dict[tuple[int, int], tuple[int, int, int, int]],
) -> None:
    """Update a cell with diff-highlighted rich text and yellow background."""
    bounds = merge_map.get((row, col))
    if bounds is not None:
        min_col, min_row, max_col, max_row = bounds
        anchor_row, anchor_col = min_row, min_col
    else:
        min_col, min_row, max_col, max_row = col, row, col, row
        anchor_row, anchor_col = row, col

    anchor_cell = ws.cell(anchor_row, anchor_col)
    base_font = anchor_cell.font
    font_name = (base_font.name if base_font and base_font.name else None) or "Meiryo UI"
    font_size = (base_font.size if base_font and base_font.size else None) or 10
    bold = bool(base_font.bold) if base_font else False
    italic = bool(base_font.italic) if base_font else False

    runs = build_diff_runs(old_text, new_text)

    if new_text == "":
        anchor_cell.value = ""
    elif all(not is_red for _, is_red in runs):
        anchor_cell.value = new_text
        anchor_cell.font = Font(
            name=font_name,
            size=font_size,
            bold=bold,
            italic=italic,
            color=BLACK_RGB,
        )
    elif all(is_red for _, is_red in runs):
        anchor_cell.value = new_text
        anchor_cell.font = Font(
            name=font_name,
            size=font_size,
            bold=bold,
            italic=italic,
            color=RED_RGB,
        )
    else:
        normal_ifont = InlineFont(
            rFont=font_name,
            sz=font_size,
            b=bold,
            i=italic,
            color=BLACK_RGB,
        )
        red_ifont = InlineFont(
            rFont=font_name,
            sz=font_size,
            b=bold,
            i=italic,
            color=RED_RGB,
        )
        blocks = [
            TextBlock(red_ifont if is_red else normal_ifont, seg)
            for seg, is_red in runs
            if seg
        ]
        anchor_cell.value = CellRichText(blocks)

    if "\n" in new_text:
        align = copy(anchor_cell.alignment) if anchor_cell.alignment else Alignment()
        align.wrap_text = True
        anchor_cell.alignment = align

    for r_idx in range(min_row, max_row + 1):
        for c_idx in range(min_col, max_col + 1):
            ws.cell(r_idx, c_idx).fill = copy(YELLOW_FILL)


def detect_target_header_row(ws: openpyxl.worksheet.worksheet.Worksheet) -> int:
    """Detect header row in the target sheet (default 4)."""
    max_scan = min(15, ws.max_row)
    for r in range(1, max_scan + 1):
        g_val = normalize_text(ws.cell(r, 7).value)
        e_val = normalize_text(ws.cell(r, 5).value)
        if "機能要件" in g_val or "機能名称" in e_val:
            return r
    return 4


def detect_target_id_width(
    ws: openpyxl.worksheet.worksheet.Worksheet, start_row: int
) -> int:
    """Detect zero-padded width of 機能ID in Col F of the target sheet."""
    counts: dict[int, int] = {}
    for r in range(start_row, ws.max_row + 1):
        val = ws.cell(r, 6).value
        if isinstance(val, str):
            s = val.strip()
            if s.isascii() and s.isdigit():
                counts[len(s)] = counts.get(len(s), 0) + 1
    if counts:
        return max(counts.items(), key=lambda item: item[1])[0]
    return 7


def _is_section_banner(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    merge_map: dict[tuple[int, int], tuple[int, int, int, int]],
) -> bool:
    """Return True when row is a section header (empty Col F, text in Col A/B)."""
    f_val = normalize_text(get_cell_value_through_merge(ws, row, 6, merge_map)).strip()
    if f_val:
        return False
    a_val = normalize_text(get_cell_value_through_merge(ws, row, 1, merge_map)).strip()
    b_val = normalize_text(get_cell_value_through_merge(ws, row, 2, merge_map)).strip()
    return bool(a_val or b_val)


def scan_target_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet, start_row: int
) -> tuple[
    dict[str, list[int]],
    list[dict[str, object]],
    dict[tuple[int, int], tuple[int, int, int, int]],
]:
    """Scan target sheet for ID->rows mapping and contiguous 機能名称 blocks."""
    merge_map = get_merge_map(ws)
    id_rows: dict[str, list[int]] = {}
    func_blocks: list[dict[str, object]] = []
    current_block: dict[str, object] | None = None

    for r in range(start_row, ws.max_row + 1):
        if _is_section_banner(ws, r, merge_map):
            current_block = None
            continue

        raw_id = get_cell_value_through_merge(ws, r, 6, merge_map)
        nid = normalize_id(raw_id)
        if nid:
            id_rows.setdefault(nid, []).append(r)

        e_bounds = merge_map.get((r, 5))
        if e_bounds is not None:
            is_e_anchor = r == e_bounds[1]
            e_cell = ws.cell(e_bounds[1], e_bounds[0])
        else:
            is_e_anchor = True
            e_cell = ws.cell(r, 5)
        e_raw = normalize_text(e_cell.value).strip()
        e_is_white = _is_white_font(e_cell.font)

        if is_e_anchor and e_raw and not (e_is_white and current_block is not None):
            e_norm = normalize_func_name(e_raw, nfkc=False)
            e_nfkc = normalize_func_name(e_raw, nfkc=True)
            if current_block is not None and current_block["norm"] == e_norm:
                current_block["end_row"] = r
            else:
                current_block = {
                    "raw": e_raw,
                    "norm": e_norm,
                    "nfkc": e_nfkc,
                    "start_row": r,
                    "end_row": r,
                    "ids": set(),
                }
                func_blocks.append(current_block)
        elif current_block is not None:
            if nid or (e_bounds is not None and e_raw) or e_is_white:
                current_block["end_row"] = r

        if current_block is not None and nid:
            current_block["ids"].add(nid)  # type: ignore[union-attr]

    return id_rows, func_blocks, merge_map


def detect_source60_header_row(ws: openpyxl.worksheet.worksheet.Worksheet) -> int:
    """Detect header row in the 6.0 reference sheet (default 3)."""
    max_scan = min(15, ws.max_row)
    for r in range(1, max_scan + 1):
        g_val = normalize_text(ws.cell(r, 7).value)
        h_val = normalize_text(ws.cell(r, 8).value)
        if "機能ID" in g_val or "機能要件" in h_val:
            return r
    return 3


def _format_id_for_target(raw_val: object, id_width: int) -> str:
    """Format an ID value from 6.0 preserving or restoring leading zeros."""
    if raw_val is None or isinstance(raw_val, bool):
        return ""
    if isinstance(raw_val, int):
        return str(raw_val).zfill(id_width)
    if isinstance(raw_val, float):
        if raw_val.is_integer():
            return str(int(raw_val)).zfill(id_width)
        return str(raw_val).strip()
    s = str(raw_val).strip()
    if s.isascii() and s.isdigit() and len(s) < id_width:
        return s.zfill(id_width)
    return s


def parse_source60_rows(
    ws: openpyxl.worksheet.worksheet.Worksheet, id_width: int
) -> list[dict[str, object]]:
    """Parse data rows from the 6.0 reference sheet with column mapping."""
    header_row = detect_source60_header_row(ws)
    merge_map = get_merge_map(ws)
    records: list[dict[str, object]] = []
    current_func_name = ""

    for r in range(header_row + 1, ws.max_row + 1):
        eff_e = normalize_text(get_cell_value_through_merge(ws, r, 5, merge_map)).strip()
        own_e_cell = ws.cell(r, 5)
        own_e = "" if isinstance(own_e_cell, MergedCell) else normalize_text(own_e_cell.value).strip()
        if eff_e:
            current_func_name = eff_e

        raw_id_val = get_cell_value_through_merge(ws, r, 7, merge_map)
        nid = normalize_id(raw_id_val)
        if not nid:
            a_val = normalize_text(get_cell_value_through_merge(ws, r, 1, merge_map)).strip()
            b_val = normalize_text(get_cell_value_through_merge(ws, r, 2, merge_map)).strip()
            if a_val or b_val:
                current_func_name = ""
            continue

        raw_id_str = _format_id_for_target(raw_id_val, id_width)

        def direct_val(col_idx: int) -> object:
            c_obj = ws.cell(r, col_idx)
            return None if isinstance(c_obj, MergedCell) else c_obj.value

        values: dict[int, object] = {
            3: direct_val(3),  # C -> C (項番)
            4: direct_val(4),  # D -> D (枝番)
            5: direct_val(5),  # E -> E (機能名称)
            6: raw_id_str,     # G -> F (機能ID)
            7: get_cell_value_through_merge(ws, r, 8, merge_map),   # H -> G (機能要件)
            8: get_cell_value_through_merge(ws, r, 9, merge_map),   # I -> H (実装区分)
            9: get_cell_value_through_merge(ws, r, 10, merge_map),  # J -> I (備考)
            10: get_cell_value_through_merge(ws, r, 11, merge_map), # K -> J (要件の考え方・理由)
        }

        records.append(
            {
                "row": r,
                "raw_id": raw_id_str,
                "norm_id": nid,
                "own_func_name": own_e,
                "func_name": current_func_name,
                "func_norm": normalize_func_name(current_func_name, nfkc=False),
                "func_nfkc": normalize_func_name(current_func_name, nfkc=True),
                "row_height": ws.row_dimensions[r].height,
                "values": values,
            }
        )
    return records


def insert_row_safely(
    ws: openpyxl.worksheet.worksheet.Worksheet, insert_idx: int
) -> set[int]:
    """Insert 1 row at insert_idx while shifting/expanding merges, heights, and autofilter."""
    old_ranges = [
        (rng.min_col, rng.min_row, rng.max_col, rng.max_row)
        for rng in list(ws.merged_cells.ranges)
    ]
    old_row_dims = [
        (r_idx, ws.row_dimensions[r_idx])
        for r_idx in list(ws.row_dimensions.keys())
        if r_idx >= insert_idx
    ]

    ws.insert_rows(insert_idx, amount=1)

    ws.merged_cells.ranges.clear()
    straddled_ranges: list[tuple[int, int, int, int]] = []
    straddled_cols: set[int] = set()

    for min_col, min_row, max_col, max_row in old_ranges:
        if min_row >= insert_idx:
            new_min_row, new_max_row = min_row + 1, max_row + 1
        elif min_row < insert_idx <= max_row:
            new_min_row, new_max_row = min_row, max_row + 1
            straddled_ranges.append((min_col, new_min_row, max_col, new_max_row))
            for c_idx in range(min_col, max_col + 1):
                straddled_cols.add(c_idx)
        else:
            new_min_row, new_max_row = min_row, max_row

        coord = (
            f"{get_column_letter(min_col)}{new_min_row}:"
            f"{get_column_letter(max_col)}{new_max_row}"
        )
        ws.merged_cells.ranges.add(MergedCellRange(ws, coord))

    for min_col, min_row, max_col, _max_row in straddled_ranges:
        for c_idx in range(min_col, max_col + 1):
            mc = MergedCell(ws, row=insert_idx, column=c_idx)
            anchor_border = ws.cell(min_row, c_idx).border
            if anchor_border is not None:
                mc.border = Border(
                    left=copy(anchor_border.left),
                    right=copy(anchor_border.right),
                )
            ws._cells[(insert_idx, c_idx)] = mc

    for r_idx, _ in old_row_dims:
        if r_idx in ws.row_dimensions:
            del ws.row_dimensions[r_idx]
    for r_idx, dim in sorted(old_row_dims, key=lambda item: item[0], reverse=True):
        new_r = r_idx + 1
        dim.index = new_r
        ws.row_dimensions[new_r] = dim

    if ws.auto_filter and ws.auto_filter.ref:
        min_col, min_row, max_col, max_row = range_boundaries(ws.auto_filter.ref)
        if max_row >= insert_idx:
            new_max_row = min(EXCEL_MAX_ROW, max_row + 1)
            ws.auto_filter.ref = (
                f"{get_column_letter(min_col)}{min_row}:"
                f"{get_column_letter(max_col)}{new_max_row}"
            )

    if ws.data_validations and ws.data_validations.dataValidation:
        for dv in ws.data_validations.dataValidation:
            if not dv.sqref or not dv.sqref.ranges:
                continue
            new_sqref = MultiCellRange()
            for rng in list(dv.sqref.ranges):
                if rng.min_row is None or rng.max_row is None:
                    new_sqref.add(rng)
                elif rng.min_row >= insert_idx:
                    new_min_row = min(EXCEL_MAX_ROW, rng.min_row + 1)
                    new_max_row = min(EXCEL_MAX_ROW, rng.max_row + 1)
                    new_sqref.add(
                        CellRange(
                            min_col=rng.min_col,
                            min_row=new_min_row,
                            max_col=rng.max_col,
                            max_row=new_max_row,
                        )
                    )
                elif rng.min_row < insert_idx <= rng.max_row + 1:
                    new_max_row = min(EXCEL_MAX_ROW, rng.max_row + 1)
                    new_sqref.add(
                        CellRange(
                            min_col=rng.min_col,
                            min_row=rng.min_row,
                            max_col=rng.max_col,
                            max_row=new_max_row,
                        )
                    )
                else:
                    new_sqref.add(rng)
            dv.sqref = new_sqref

    return straddled_cols


def _match_func_block(
    rec_index: int,
    src_rows: list[dict[str, object]],
    func_blocks: list[dict[str, object]],
    use_nfkc: bool = False,
) -> dict[str, object] | None:
    """Find the best matching target func_block for src_rows[rec_index]."""
    rec = src_rows[rec_index]
    key_name = "func_nfkc" if use_nfkc else "func_norm"
    block_key = "nfkc" if use_nfkc else "norm"
    target_key = rec[key_name]
    if not target_key:
        return None
    candidates = [b for b in func_blocks if b[block_key] == target_key]
    if not candidates:
        return None
    if len(candidates) == 1:
        return candidates[0]

    neighbor_ids = {
        src_rows[j]["norm_id"]
        for j in range(max(0, rec_index - 10), min(len(src_rows), rec_index + 11))
    }
    return max(
        candidates,
        key=lambda b: len(neighbor_ids.intersection(b["ids"])),  # type: ignore[arg-type]
    )


def _locate_insertion_row(
    rec_index: int,
    src_rows: list[dict[str, object]],
    target_ws: openpyxl.worksheet.worksheet.Worksheet,
    id_rows: dict[str, list[int]],
    func_blocks: list[dict[str, object]],
    merge_map: dict[tuple[int, int], tuple[int, int, int, int]],
) -> tuple[int, bool]:
    """Locate insertion row index by 機能名称 and neighboring 6.0 IDs."""
    rec = src_rows[rec_index]
    func_norm = rec["func_norm"]
    insert_idx: int | None = None
    fallback_used = False

    matched_block = _match_func_block(rec_index, src_rows, func_blocks, use_nfkc=False)
    if matched_block is None:
        matched_block = _match_func_block(rec_index, src_rows, func_blocks, use_nfkc=True)

    if matched_block is not None:
        block_ids: set[str] = matched_block["ids"]  # type: ignore[assignment]
        # 1. Nearest preceding ID in 6.0 under the same 機能名称
        for j in range(rec_index - 1, -1, -1):
            if src_rows[j]["func_norm"] != func_norm and src_rows[j]["func_nfkc"] != rec["func_nfkc"]:
                break
            pid = str(src_rows[j]["norm_id"])
            if pid in block_ids and pid in id_rows:
                insert_idx = max(id_rows[pid]) + 1
                break
        # 2. Nearest following ID in 6.0 under the same 機能名称
        if insert_idx is None:
            for j in range(rec_index + 1, len(src_rows)):
                if src_rows[j]["func_norm"] != func_norm and src_rows[j]["func_nfkc"] != rec["func_nfkc"]:
                    break
                nid = str(src_rows[j]["norm_id"])
                if nid in block_ids and nid in id_rows:
                    insert_idx = min(id_rows[nid])
                    break
        # 3. End of that 機能名称 block
        if insert_idx is None:
            insert_idx = int(matched_block["end_row"]) + 1  # type: ignore[arg-type]
    else:
        # Brand-new 機能名称: locate via preceding or following 6.0 rows
        for j in range(rec_index - 1, -1, -1):
            b = _match_func_block(j, src_rows, func_blocks, use_nfkc=False) or _match_func_block(
                j, src_rows, func_blocks, use_nfkc=True
            )
            if b is not None:
                insert_idx = int(b["end_row"]) + 1  # type: ignore[arg-type]
                break
            pid = str(src_rows[j]["norm_id"])
            if pid in id_rows:
                insert_idx = max(id_rows[pid]) + 1
                break

        if insert_idx is None:
            for j in range(rec_index + 1, len(src_rows)):
                b = _match_func_block(j, src_rows, func_blocks, use_nfkc=False) or _match_func_block(
                    j, src_rows, func_blocks, use_nfkc=True
                )
                if b is not None:
                    insert_idx = int(b["start_row"])  # type: ignore[arg-type]
                    break
                nid = str(src_rows[j]["norm_id"])
                if nid in id_rows:
                    insert_idx = min(id_rows[nid])
                    break

    if insert_idx is None:
        insert_idx = target_ws.max_row + 1
        fallback_used = True

    # Guard against splitting an existing merged 機能名称 when inserting a new 機能名称
    if rec["own_func_name"]:
        e_bounds = merge_map.get((insert_idx, 5))
        if e_bounds is not None and e_bounds[1] < insert_idx <= e_bounds[3]:
            insert_idx = e_bounds[3] + 1

    return insert_idx, fallback_used


def _pick_style_template_row(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    insert_idx: int,
    data_start_row: int,
    merge_map: dict[tuple[int, int], tuple[int, int, int, int]],
) -> int | None:
    """Pick an existing data row to copy base fonts/borders/alignments from."""
    for candidate in (insert_idx - 1, insert_idx + 1):
        if data_start_row <= candidate <= ws.max_row:
            if not _is_section_banner(ws, candidate, merge_map):
                return candidate
    for r in range(insert_idx - 1, data_start_row - 1, -1):
        if not _is_section_banner(ws, r, merge_map):
            return r
    for r in range(insert_idx + 1, ws.max_row + 1):
        if not _is_section_banner(ws, r, merge_map):
            return r
    return None


def _copy_base_row_style(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    template_row: int | None,
    target_row: int,
    straddled_cols: set[int],
    max_col: int,
) -> None:
    """Copy base styles (black font, borders, alignments; fills for A/B) to target_row."""
    for c_idx in range(1, max_col + 1):
        if c_idx in straddled_cols:
            continue
        dst = ws.cell(target_row, c_idx)
        font_name = "Meiryo UI"
        font_size: float | int = 10
        if template_row is not None:
            src = ws.cell(template_row, c_idx)
            if src.has_style:
                if src.font:
                    font_name = src.font.name or "Meiryo UI"
                    font_size = src.font.size or 10
                dst.border = copy(src.border)
                dst.alignment = copy(src.alignment)
                if c_idx in (1, 2):
                    dst.fill = copy(src.fill)
        dst.font = Font(
            name=font_name,
            size=font_size,
            bold=False,
            italic=False,
            color=BLACK_RGB,
        )
        if c_idx in (4, 5, 7, 8, 9, 10):
            align = copy(dst.alignment) if dst.alignment else Alignment()
            align.wrap_text = True
            if not align.vertical:
                align.vertical = "top"
            dst.alignment = align


def _display_width(text: str) -> float:
    """Compute East-Asian-aware display width of a single line."""
    width = 0.0
    for ch in text:
        width += 2.0 if unicodedata.east_asian_width(ch) in ("W", "F") else 1.0
    return width


def _estimate_row_height(
    ws: openpyxl.worksheet.worksheet.Worksheet, values: dict[int, object]
) -> float:
    """Estimate readable row height from wrapped text and target column widths."""
    fallback_widths = {5: 18.0, 7: 44.0, 9: 26.0, 10: 34.0}
    max_lines = 1
    for col_idx, default_w in fallback_widths.items():
        text = normalize_text(values.get(col_idx))
        if not text:
            continue
        col_dim = ws.column_dimensions.get(get_column_letter(col_idx))
        col_width = (
            float(col_dim.width)
            if col_dim is not None and isinstance(col_dim.width, (int, float)) and col_dim.width > 0
            else default_w
        )
        chars_per_line = max(10.0, col_width - 2.0)
        lines = 0
        for paragraph in text.split("\n"):
            w = _display_width(paragraph)
            lines += max(1, math.ceil(w / chars_per_line))
        max_lines = max(max_lines, lines)
    return float(max(24.0, max_lines * 16.5 + 10.0))


def _set_change_status_col_k(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    status_text: str,
    merge_map: dict[tuple[int, int], tuple[int, int, int, int]],
    fill: PatternFill | None = None,
) -> None:
    """Set Col K (11) status ('変更'/'追加'/'削除'), font color, alignment, and fill."""
    col = 11
    bounds = merge_map.get((row, col))
    if bounds is not None:
        min_col, min_row, max_col, max_row = bounds
        anchor_row, anchor_col = min_row, min_col
    else:
        min_col, min_row, max_col, max_row = col, row, col, row
        anchor_row, anchor_col = row, col

    anchor_cell = ws.cell(anchor_row, anchor_col)
    font_name = (anchor_cell.font.name if anchor_cell.font and anchor_cell.font.name else None) or "Meiryo UI"
    font_size = (anchor_cell.font.size if anchor_cell.font and anchor_cell.font.size else None) or 10

    anchor_cell.value = status_text
    anchor_cell.font = Font(
        name=font_name,
        size=font_size,
        bold=False,
        italic=False,
        color=BLACK_RGB,
    )
    align = copy(anchor_cell.alignment) if anchor_cell.alignment else Alignment()
    if not align.horizontal:
        align.horizontal = "center"
    if not align.vertical:
        align.vertical = "top"
    anchor_cell.alignment = align

    if fill is not None:
        for r_idx in range(min_row, max_row + 1):
            for c_idx in range(min_col, max_col + 1):
                ws.cell(r_idx, c_idx).fill = copy(fill)


def _pick_primary_row_for_modify(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    rows: list[int],
    target_col: int,
    merge_map: dict[tuple[int, int], tuple[int, int, int, int]],
) -> int:
    """Pick the primary visible row among repeated-ID rows for modification."""
    for r in rows:
        bounds = merge_map.get((r, target_col))
        anchor_row, anchor_col = (
            (bounds[1], bounds[0]) if bounds is not None else (r, target_col)
        )
        cell = ws.cell(anchor_row, anchor_col)
        if normalize_text(cell.value).strip() != "" and not _is_white_font(cell.font):
            return r
    return rows[0]


def _resolve_output_path(input_path: Path) -> Path:
    """Build a non-colliding output path in the same directory as input_path."""
    candidate = input_path.with_name(f"{input_path.stem}_marked{input_path.suffix}")
    if not candidate.exists():
        return candidate
    idx = 2
    while True:
        candidate = input_path.with_name(
            f"{input_path.stem}_marked_{idx}{input_path.suffix}"
        )
        if not candidate.exists():
            return candidate
        idx += 1


def _parse_summary_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
) -> tuple[
    list[tuple[int, str, str, str, str]],
    list[tuple[int, str]],
    list[tuple[int, str]],
    int,
]:
    """Parse Sheet2 into modify, delete, and add task lists."""
    modify_tasks: list[tuple[int, str, str, str, str]] = []
    delete_tasks: list[tuple[int, str]] = []
    add_tasks: list[tuple[int, str]] = []
    skipped_rows = 0

    for r in range(1, ws.max_row + 1):
        a_val = ws.cell(r, 1).value
        b_val = ws.cell(r, 2).value
        c_val = ws.cell(r, 3).value
        d_val = ws.cell(r, 4).value
        e_val = ws.cell(r, 5).value

        a_text = normalize_text(a_val).strip()
        b_text = normalize_text(b_val).strip()
        if r == 1 and (
            "KEY" in a_text.upper()
            or "ID" in a_text.upper()
            or "差分" in b_text
            or "型" in b_text
        ):
            continue

        nid = normalize_id(a_val)
        if not nid:
            continue

        action = classify_action(b_val, c_val)
        if action == "modify":
            col_c = normalize_text(c_val).strip().upper()
            old_text = normalize_text(d_val)
            new_text = normalize_text(e_val)
            modify_tasks.append((r, nid, col_c, old_text, new_text))
        elif action == "delete":
            delete_tasks.append((r, nid))
        elif action == "add":
            add_tasks.append((r, nid))
        else:
            skipped_rows += 1

    return modify_tasks, delete_tasks, add_tasks, skipped_rows


def process_workbook(
    file_path: str | Path,
    summary_sheet_name: str,
    target_sheet_name: str,
    source60_sheet_name: str,
    enabled_col_map: dict[str, int] | None = None,
    log_callback: Callable[[str], None] | None = None,
) -> dict[str, object]:
    """Process the Excel workbook and save the marked copy in the same folder."""

    def log(msg: str) -> None:
        if log_callback is not None:
            log_callback(msg)

    in_path = Path(file_path)
    if not in_path.exists():
        raise FileNotFoundError(f"找不到文件: {in_path}")

    col_map = dict(DEFAULT_COL_MAPPING if enabled_col_map is None else enabled_col_map)
    keep_vba = in_path.suffix.lower() == ".xlsm"

    log(f"正在加载工作簿: {in_path.name} ...")
    wb = openpyxl.load_workbook(in_path, rich_text=True, keep_vba=keep_vba)

    for name in (summary_sheet_name, target_sheet_name, source60_sheet_name):
        if name not in wb.sheetnames:
            raise ValueError(f"工作簿中找不到 Sheet: {name}")

    summary_ws = wb[summary_sheet_name]
    target_ws = wb[target_sheet_name]
    source60_ws = wb[source60_sheet_name]

    header_row = detect_target_header_row(target_ws)
    data_start_row = header_row + 1
    id_width = detect_target_id_width(target_ws, data_start_row)

    modify_tasks, delete_tasks, add_tasks, skipped_count = _parse_summary_sheet(summary_ws)
    log(
        f"解析 [{summary_sheet_name}] 完成: "
        f"修改 {len(modify_tasks)} 条, 删除 {len(delete_tasks)} 条, "
        f"新增 {len(add_tasks)} 条, 跳过未知类型 {skipped_count} 条"
    )

    id_rows, _func_blocks, merge_map = scan_target_sheet(target_ws, data_start_row)
    warnings: list[str] = []

    # Step A: Modifications
    modified_cells = 0
    modified_ids_done: set[str] = set()
    for sum_row, nid, col_c, old_text, new_text in modify_tasks:
        target_col = col_map.get(col_c)
        if target_col is None:
            skipped_count += 1
            continue
        rows = id_rows.get(nid)
        if not rows:
            msg = f"[警告] 修改未找到機能ID {nid} (汇总第 {sum_row} 行, 列 {col_c})"
            warnings.append(msg)
            log(msg)
            continue

        primary_row = _pick_primary_row_for_modify(target_ws, rows, target_col, merge_map)
        apply_diff_to_cell(target_ws, primary_row, target_col, old_text, new_text, merge_map)
        modified_cells += 1

        if nid not in modified_ids_done:
            modified_ids_done.add(nid)
            k_row = _pick_primary_row_for_modify(target_ws, rows, 11, merge_map)
            _set_change_status_col_k(target_ws, k_row, "変更", merge_map, fill=YELLOW_FILL)

    log(f"Step A 完成: 已更新并标记 {modified_cells} 个单元格 (跳过未勾选/无关列后累计跳过 {skipped_count} 条)")

    # Step B: Deletions (Columns F..M shaded grey)
    deleted_ids_done: set[str] = set()
    deleted_rows_count = 0
    for sum_row, nid in delete_tasks:
        if nid in deleted_ids_done:
            continue
        deleted_ids_done.add(nid)
        rows = id_rows.get(nid)
        if not rows:
            msg = f"[警告] 删除未找到機能ID {nid} (汇总第 {sum_row} 行)"
            warnings.append(msg)
            log(msg)
            continue

        k_row = _pick_primary_row_for_modify(target_ws, rows, 11, merge_map)
        filled_cells: set[tuple[int, int]] = set()
        for r in rows:
            deleted_rows_count += 1
            for col_idx in range(6, 14):  # F (6) through M (13)
                bounds = merge_map.get((r, col_idx))
                if bounds is not None:
                    min_c = max(6, bounds[0])
                    max_c = min(13, bounds[2])
                    for mr in range(bounds[1], bounds[3] + 1):
                        for mc in range(min_c, max_c + 1):
                            filled_cells.add((mr, mc))
                else:
                    filled_cells.add((r, col_idx))
        for mr, mc in filled_cells:
            cell = target_ws.cell(mr, mc)
            cell.fill = copy(GREY_FILL)
            _mask_white_font_for_grey_bg(cell)
        _set_change_status_col_k(target_ws, k_row, "削除", merge_map, fill=GREY_FILL)

    log(f"Step B 完成: 已对 {len(deleted_ids_done)} 个删除 ID (共 {deleted_rows_count} 行) 的 F～M 列涂灰")

    # Step C: Additions (positioned by 機能名称, copied from 6.0 sheet)
    added_count = 0
    if add_tasks:
        src_rows = parse_source60_rows(source60_ws, id_width)
        src_index_by_id: dict[str, list[int]] = {}
        for idx, rec in enumerate(src_rows):
            src_index_by_id.setdefault(str(rec["norm_id"]), []).append(idx)

        seen_add_ids: set[str] = set()
        ordered_src_indices: list[int] = []
        for sum_row, nid in add_tasks:
            if nid in seen_add_ids:
                continue
            seen_add_ids.add(nid)
            matches = src_index_by_id.get(nid)
            if not matches:
                msg = f"[警告] 新增 ID {nid} 在 [{source60_sheet_name}] 中未找到 (汇总第 {sum_row} 行)"
                warnings.append(msg)
                log(msg)
                continue
            ordered_src_indices.append(matches[0])

        ordered_src_indices.sort()

        for src_idx in ordered_src_indices:
            rec = src_rows[src_idx]
            nid = str(rec["norm_id"])
            id_rows, func_blocks, merge_map = scan_target_sheet(target_ws, data_start_row)

            if nid in id_rows:
                log(f"[提示] 跳过新增 ID {rec['raw_id']} (目标表中已存在)")
                continue

            insert_idx, fallback_used = _locate_insertion_row(
                src_idx, src_rows, target_ws, id_rows, func_blocks, merge_map
            )
            if fallback_used:
                msg = f"[警告] 新增 ID {rec['raw_id']} ({rec['func_name']}) 未匹配到邻近機能名称，追加至表尾第 {insert_idx} 行"
                warnings.append(msg)
                log(msg)

            template_row = _pick_style_template_row(
                target_ws, insert_idx, data_start_row, merge_map
            )
            straddled_cols = insert_row_safely(target_ws, insert_idx)

            max_style_col = max(13, target_ws.max_column)
            shifted_template = (
                template_row + 1
                if template_row is not None and template_row >= insert_idx
                else template_row
            )
            _copy_base_row_style(
                target_ws, shifted_template, insert_idx, straddled_cols, max_style_col
            )

            values: dict[int, object] = rec["values"]  # type: ignore[assignment]
            for col_idx in range(3, 11):  # C (3) through J (10)
                val = values.get(col_idx)
                if col_idx in straddled_cols and (val is None or normalize_text(val).strip() == ""):
                    continue
                cell = target_ws.cell(insert_idx, col_idx)
                if col_idx == 6:
                    cell.value = str(val)
                    cell.number_format = "@"
                else:
                    cell.value = val
                cell.fill = copy(YELLOW_FILL)

            if 11 not in straddled_cols:
                _set_change_status_col_k(target_ws, insert_idx, "追加", {}, fill=YELLOW_FILL)

            src_height = rec["row_height"]
            estimated_height = _estimate_row_height(target_ws, values)
            if isinstance(src_height, (int, float)) and src_height > 0:
                target_ws.row_dimensions[insert_idx].height = max(
                    float(src_height), estimated_height
                )
            else:
                target_ws.row_dimensions[insert_idx].height = estimated_height

            added_count += 1
            log(
                f"  + 新增 ID {rec['raw_id']} (機能名称: {rec['func_name'] or '无'}) -> 插入第 {insert_idx} 行"
            )

    log(f"Step C 完成: 共新增并标黄 {added_count} 行")

    output_path = _resolve_output_path(in_path)
    log(f"正在保存结果文件: {output_path} ...")
    wb.save(output_path)
    log("保存完成！")

    return {
        "output_path": str(output_path),
        "modified_cells": modified_cells,
        "deleted_ids": len(deleted_ids_done),
        "deleted_rows": deleted_rows_count,
        "added_rows": added_count,
        "skipped": skipped_count,
        "warnings": warnings,
    }


def _choose_default_sheets(sheet_names: list[str]) -> tuple[str, str, str]:
    """Pick sensible default sheet names for summary, target, and 6.0 source."""
    if not sheet_names:
        return "", "", ""

    summary = next((s for s in sheet_names if s.lower() == "sheet2"), "")
    if not summary:
        summary = next(
            (s for s in sheet_names if "sheet2" in s.lower() or "差分" in s),
            sheet_names[0],
        )

    target = next(
        (s for s in sheet_names if "機能要件" in s and "V6.0" in s.upper()), ""
    )
    if not target:
        target = next((s for s in sheet_names if "機能要件" in s), sheet_names[0])

    source60 = next((s for s in sheet_names if s.strip() == "6.0"), "")
    if not source60:
        source60 = next(
            (s for s in sheet_names if "6.0" in s and s != target),
            sheet_names[-1],
        )

    return summary, target, source60


class ExcelDiffApp:
    """Tkinter desktop interface for the Excel diff auto-marker."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Excel 差分自动标记工具")
        self.root.geometry("780x650")
        self.root.minsize(700, 560)

        self.file_path_var = tk.StringVar()
        self.summary_sheet_var = tk.StringVar()
        self.target_sheet_var = tk.StringVar()
        self.source60_sheet_var = tk.StringVar()
        self.col_vars: dict[str, tk.BooleanVar] = {
            code: tk.BooleanVar(value=True) for code, _, _ in COLUMN_MAPPING_OPTIONS
        }
        self.last_output_path: Path | None = None
        self._is_running = False

        self._build_ui()

    def _build_ui(self) -> None:
        main_frame = ttk.Frame(self.root, padding=12)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 1. File selection
        file_frame = ttk.LabelFrame(main_frame, text="1. 选择 Excel 文件", padding=10)
        file_frame.pack(fill=tk.X, pady=(0, 8))

        ttk.Entry(file_frame, textvariable=self.file_path_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8)
        )
        ttk.Button(file_frame, text="浏览...", command=self._browse_file, width=12).pack(
            side=tk.RIGHT
        )

        # 2. Sheet selectors
        sheet_frame = ttk.LabelFrame(main_frame, text="2. 选择工作表 (Sheet)", padding=10)
        sheet_frame.pack(fill=tk.X, pady=(0, 8))
        sheet_frame.columnconfigure(1, weight=1)

        ttk.Label(sheet_frame, text="原始文件 Sheet（差分汇总）:").grid(
            row=0, column=0, sticky=tk.W, pady=4, padx=(0, 8)
        )
        self.summary_combo = ttk.Combobox(
            sheet_frame, textvariable=self.summary_sheet_var, state="readonly"
        )
        self.summary_combo.grid(row=0, column=1, sticky=tk.EW, pady=4)

        ttk.Label(sheet_frame, text="变动文件 Sheet（目标标记表）:").grid(
            row=1, column=0, sticky=tk.W, pady=4, padx=(0, 8)
        )
        self.target_combo = ttk.Combobox(
            sheet_frame, textvariable=self.target_sheet_var, state="readonly"
        )
        self.target_combo.grid(row=1, column=1, sticky=tk.EW, pady=4)

        ttk.Label(sheet_frame, text="新增参考 Sheet（6.0来源表）:").grid(
            row=2, column=0, sticky=tk.W, pady=4, padx=(0, 8)
        )
        self.source60_combo = ttk.Combobox(
            sheet_frame, textvariable=self.source60_sheet_var, state="readonly"
        )
        self.source60_combo.grid(row=2, column=1, sticky=tk.EW, pady=4)

        # 3. Column mapping options
        map_frame = ttk.LabelFrame(
            main_frame, text="3. 修改列映射设置（汇总 C 列 → 目标表列）", padding=10
        )
        map_frame.pack(fill=tk.X, pady=(0, 8))

        cb_grid = ttk.Frame(map_frame)
        cb_grid.pack(fill=tk.X)
        for idx, (code, _target_col, label) in enumerate(COLUMN_MAPPING_OPTIONS):
            ttk.Checkbutton(
                cb_grid, text=label, variable=self.col_vars[code]
            ).grid(row=idx // 3, column=idx % 3, sticky=tk.W, padx=(0, 18), pady=2)

        ttk.Label(
            map_frame,
            text="提示：C、F 等未勾选列自动跳过；B 列为 新增 / 删除(?除) 时按整行处理。",
            foreground="#555555",
        ).pack(anchor=tk.W, pady=(6, 0))

        # 4. Action bar
        action_frame = ttk.Frame(main_frame)
        action_frame.pack(fill=tk.X, pady=(0, 8))

        self.start_btn = ttk.Button(
            action_frame, text="开始处理", command=self._start_processing, width=16
        )
        self.start_btn.pack(side=tk.LEFT)

        self.open_dir_btn = ttk.Button(
            action_frame,
            text="打开输出目录",
            command=self._open_output_dir,
            state=tk.DISABLED,
            width=16,
        )
        self.open_dir_btn.pack(side=tk.LEFT, padx=(8, 12))

        self.progress = ttk.Progressbar(action_frame, mode="indeterminate")
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 5. Log output
        log_frame = ttk.LabelFrame(main_frame, text="4. 执行日志", padding=8)
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log_text = scrolledtext.ScrolledText(
            log_frame, wrap=tk.WORD, state=tk.DISABLED, font=("Consolas", 9)
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

    def _append_log(self, message: str) -> None:
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _log_threadsafe(self, message: str) -> None:
        self.root.after(0, self._append_log, message)

    def _browse_file(self) -> None:
        path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")],
        )
        if not path:
            return
        self.file_path_var.set(path)
        self._load_sheet_names(path)

    def _load_sheet_names(self, path: str) -> None:
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            names = list(wb.sheetnames)
            wb.close()
        except Exception as exc:
            messagebox.showerror("读取失败", f"无法读取 Excel 工作表列表：\n{exc}")
            return

        for combo in (self.summary_combo, self.target_combo, self.source60_combo):
            combo["values"] = names

        summary_def, target_def, source60_def = _choose_default_sheets(names)
        self.summary_sheet_var.set(summary_def)
        self.target_sheet_var.set(target_def)
        self.source60_sheet_var.set(source60_def)
        self._append_log(f"已加载文件: {path} (共 {len(names)} 个 Sheet)")

    def _start_processing(self) -> None:
        if self._is_running:
            return

        file_path = self.file_path_var.get().strip()
        summary_name = self.summary_sheet_var.get().strip()
        target_name = self.target_sheet_var.get().strip()
        source60_name = self.source60_sheet_var.get().strip()

        if not file_path or not os.path.isfile(file_path):
            messagebox.showwarning("提示", "请先选择一个有效的 Excel 文件。")
            return
        if not summary_name or not target_name or not source60_name:
            messagebox.showwarning("提示", "请完整选择 3 个工作表 (Sheet)。")
            return
        if summary_name == target_name:
            messagebox.showwarning("提示", "原始文件 Sheet 与变动文件 Sheet 不能相同。")
            return

        enabled_map = {
            code: target_col
            for code, target_col, _ in COLUMN_MAPPING_OPTIONS
            if self.col_vars[code].get()
        }

        self._is_running = True
        self.start_btn.configure(state=tk.DISABLED)
        self.open_dir_btn.configure(state=tk.DISABLED)
        self.progress.start(12)
        self._append_log("-" * 60)

        worker = threading.Thread(
            target=self._run_worker,
            args=(file_path, summary_name, target_name, source60_name, enabled_map),
            daemon=True,
        )
        worker.start()

    def _run_worker(
        self,
        file_path: str,
        summary_name: str,
        target_name: str,
        source60_name: str,
        enabled_map: dict[str, int],
    ) -> None:
        try:
            result = process_workbook(
                file_path=file_path,
                summary_sheet_name=summary_name,
                target_sheet_name=target_name,
                source60_sheet_name=source60_name,
                enabled_col_map=enabled_map,
                log_callback=self._log_threadsafe,
            )
            self.root.after(0, self._on_success, result)
        except PermissionError:
            self.root.after(
                0,
                self._on_error,
                "文件读写被拒绝，请确认该 Excel 文件未在其他程序中独占打开。",
            )
        except Exception as exc:
            self.root.after(0, self._on_error, str(exc))

    def _on_success(self, result: dict[str, object]) -> None:
        self._is_running = False
        self.progress.stop()
        self.start_btn.configure(state=tk.NORMAL)
        self.last_output_path = Path(str(result["output_path"]))
        self.open_dir_btn.configure(state=tk.NORMAL)

        summary_msg = (
            f"处理完成！\n\n"
            f"输出文件：{self.last_output_path}\n"
            f"修改单元格：{result['modified_cells']} 个\n"
            f"删除涂灰 ID：{result['deleted_ids']} 个（{result['deleted_rows']} 行）\n"
            f"新增插入行：{result['added_rows']} 行\n"
            f"跳过条数：{result['skipped']} 条\n"
            f"警告数量：{len(result['warnings'])} 条"
        )
        self._append_log("全部处理完成。")
        messagebox.showinfo("完成", summary_msg)

    def _on_error(self, error_msg: str) -> None:
        self._is_running = False
        self.progress.stop()
        self.start_btn.configure(state=tk.NORMAL)
        self._append_log(f"[错误] {error_msg}")
        messagebox.showerror("处理失败", error_msg)

    def _open_output_dir(self) -> None:
        if self.last_output_path and self.last_output_path.parent.exists():
            os.startfile(str(self.last_output_path.parent))


def main() -> None:
    """Launch the Excel diff auto-marker GUI."""
    root = tk.Tk()
    ExcelDiffApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

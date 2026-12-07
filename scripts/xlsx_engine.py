"""Deterministic Excel (.xlsx/.xlsm) locator, style, formula, and dynamic-table engine."""

from __future__ import annotations

import copy
from typing import Any

import openpyxl
from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment, Font
from openpyxl.utils import column_index_from_string, coordinate_to_tuple, get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from form_common import expand_aggregate_ranges, shift_formula_references


def resolve_writable_coord(ws: Worksheet, coord: str) -> tuple[str, str | None]:
    """Return (top_left_coord, merged_range_str_or_None) for any cell coordinate."""
    row_i, col_i = coordinate_to_tuple(coord.upper())
    for mrange in ws.merged_cells.ranges:
        if mrange.min_row <= row_i <= mrange.max_row and mrange.min_col <= col_i <= mrange.max_col:
            tl = f"{get_column_letter(mrange.min_col)}{mrange.min_row}"
            return tl, str(mrange)
    return coord.upper(), None


def is_formula_cell(ws: Worksheet, coord: str) -> bool:
    """Return True if the resolved cell contains an Excel formula."""
    tl, _ = resolve_writable_coord(ws, coord)
    val = ws[tl].value
    return isinstance(val, str) and val.startswith("=")


def read_xlsx_cell_formatting(cell: Cell) -> dict[str, Any]:
    """Extract font, alignment, wrap, and number_format from an openpyxl cell."""
    font = cell.font
    align = cell.alignment
    color_hex = None
    if font and font.color and font.color.type == "rgb" and font.color.rgb:
        rgb = str(font.color.rgb)
        color_hex = f"#{rgb[-6:].upper()}" if len(rgb) >= 6 else None
    return {
        "font_name": font.name if font else None,
        "font_size_pt": float(font.size) if font and font.size else None,
        "bold": bool(font.bold) if font else False,
        "italic": bool(font.italic) if font else False,
        "underline": bool(font.underline and font.underline != "none") if font else False,
        "color_hex": color_hex,
        "alignment_horizontal": align.horizontal if align else None,
        "alignment_vertical": align.vertical if align else None,
        "wrap_text": bool(align.wrap_text) if align else False,
        "number_format": cell.number_format,
    }


def _apply_xlsx_formatting(cell: Cell, fmt: dict[str, Any] | None) -> None:
    if not fmt:
        return
    preserve = fmt.get("preserve_template_cell_style", True)
    if preserve and not any(
        fmt.get(k) is not None
        for k in ("font_name", "font_size_pt", "bold", "italic", "underline", "color_hex", "alignment_horizontal", "wrap_text", "number_format")
    ):
        return

    cur_font = cell.font or Font()
    font_kwargs = {
        "name": fmt.get("font_name") or cur_font.name,
        "size": fmt.get("font_size_pt") or cur_font.size,
        "bold": fmt["bold"] if fmt.get("bold") is not None else cur_font.bold,
        "italic": fmt["italic"] if fmt.get("italic") is not None else cur_font.italic,
        "underline": ("single" if fmt["underline"] else None) if fmt.get("underline") is not None else cur_font.underline,
        "strike": cur_font.strike,
        "color": fmt["color_hex"].lstrip("#") if fmt.get("color_hex") else cur_font.color,
    }
    cell.font = Font(**font_kwargs)

    cur_align = cell.alignment or Alignment()
    cell.alignment = Alignment(
        horizontal=fmt.get("alignment_horizontal") or fmt.get("alignment") or cur_align.horizontal,
        vertical=fmt.get("alignment_vertical") or cur_align.vertical,
        wrap_text=fmt["wrap_text"] if fmt.get("wrap_text") is not None else cur_align.wrap_text,
    )

    if fmt.get("number_format"):
        cell.number_format = fmt["number_format"]


def write_xlsx_cell(
    ws: Worksheet,
    coord: str,
    value: Any,
    formatting: dict[str, Any] | None = None,
    allow_formula_overwrite: bool = False,
) -> str:
    """Write a value into a worksheet cell preserving styles/merges and guarding formulas."""
    tl, _ = resolve_writable_coord(ws, coord)
    cell = ws[tl]
    if isinstance(cell.value, str) and cell.value.startswith("=") and not allow_formula_overwrite:
        raise ValueError(f"Refusing to overwrite protected formula cell {ws.title}!{tl} ({cell.value})")
    cell.value = value
    if formatting and not formatting.get("preserve_template_cell_style", True):
        _apply_xlsx_formatting(cell, formatting)
    return tl


def _copy_cell_style(src: Cell, dst: Cell) -> None:
    if src.has_style:
        dst.font = copy.copy(src.font)
        dst.border = copy.copy(src.border)
        dst.fill = copy.copy(src.fill)
        dst.number_format = src.number_format
        dst.protection = copy.copy(src.protection)
        dst.alignment = copy.copy(src.alignment)


def _shift_rows_down(ws: Worksheet, start_row: int, delta: int) -> None:
    """Safely shift rows >= start_row down by delta, preserving styles, merged cells, and formulas."""
    if delta <= 0:
        return
    max_r = ws.max_row
    max_c = ws.max_column

    # Capture & unmerge affected merged ranges first so openpyxl doesn't corrupt them
    affected_merges: list[tuple[int, int, int, int]] = []
    for mr in list(ws.merged_cells.ranges):
        if mr.max_row >= start_row:
            affected_merges.append((mr.min_row, mr.min_col, mr.max_row, mr.max_col))
            ws.unmerge_cells(str(mr))

    for r in range(max_r, start_row - 1, -1):
        dst_r = r + delta
        if r in ws.row_dimensions and ws.row_dimensions[r].height is not None:
            ws.row_dimensions[dst_r].height = ws.row_dimensions[r].height
        for c in range(1, max_c + 1):
            src_cell = ws.cell(row=r, column=c)
            dst_cell = ws.cell(row=dst_r, column=c)
            val = src_cell.value
            if isinstance(val, str) and val.startswith("="):
                val = shift_formula_references(val, row_delta=delta, min_row=start_row)
            dst_cell.value = val
            _copy_cell_style(src_cell, dst_cell)
            src_cell.value = None

    for min_r, min_c, max_r_m, max_c_m in affected_merges:
        new_min_r = min_r + delta if min_r >= start_row else min_r
        new_max_r = max_r_m + delta
        ws.merge_cells(start_row=new_min_r, start_column=min_c, end_row=new_max_r, end_column=max_c_m)


def fill_xlsx_table(
    ws: Worksheet,
    table_spec: dict[str, Any],
    rows_data: list[dict[str, Any]],
) -> list[str]:
    """Fill an Excel table with overflow handling and formula range expansion."""
    warnings: list[str] = []
    loc = table_spec["locator"]
    start_row = int(loc["data_start_row"])
    tpl_count = int(loc.get("template_row_count", 1))
    policy = table_spec.get("overflow_policy", "clone_rows")
    columns = table_spec.get("columns", [])
    formula_cols = {
        int(fc["col_index"]): fc for fc in table_spec.get("formula_columns", [])
    }

    if len(rows_data) > tpl_count:
        if policy == "truncate_warn":
            warnings.append(
                f"Table '{table_spec['key']}' truncated from {len(rows_data)} to {tpl_count} rows (overflow_policy=truncate_warn)."
            )
            rows_data = rows_data[:tpl_count]
        elif policy == "clone_rows":
            extra = len(rows_data) - tpl_count
            insert_at = start_row + tpl_count
            _shift_rows_down(ws, insert_at, extra)
            tpl_row = start_row + tpl_count - 1
            for offset in range(extra):
                new_r = insert_at + offset
                if tpl_row in ws.row_dimensions and ws.row_dimensions[tpl_row].height is not None:
                    ws.row_dimensions[new_r].height = ws.row_dimensions[tpl_row].height
                for col_spec in columns:
                    c_idx = int(col_spec["col_index"]) + 1 if col_spec.get("zero_based", True) else int(col_spec["col_index"])
                    src_c = ws.cell(row=tpl_row, column=c_idx)
                    dst_c = ws.cell(row=new_r, column=c_idx)
                    _copy_cell_style(src_c, dst_c)
                    if c_idx in formula_cols:
                        tpl_formula = formula_cols[c_idx]["template_formula"]
                        dst_c.value = shift_formula_references(tpl_formula, row_delta=(new_r - start_row))
                # Also copy any formula columns not listed in input columns
                for fc_idx, fc_spec in formula_cols.items():
                    src_c = ws.cell(row=tpl_row, column=fc_idx)
                    dst_c = ws.cell(row=new_r, column=fc_idx)
                    _copy_cell_style(src_c, dst_c)
                    dst_c.value = shift_formula_references(fc_spec["template_formula"], row_delta=(new_r - start_row))

            # Expand summary formulas (e.g., =SUM(G10:G14) -> =SUM(G10:G18))
            old_end = start_row + tpl_count - 1
            new_end = start_row + len(rows_data) - 1
            for sf in table_spec.get("summary_formulas", []):
                r_i, c_i = coordinate_to_tuple(sf["cell"].upper())
                if r_i >= insert_at:
                    r_i += extra
                shifted_cell = ws.cell(row=r_i, column=c_i)
                if isinstance(shifted_cell.value, str) and shifted_cell.value.startswith("="):
                    shifted_cell.value = expand_aggregate_ranges(
                        shifted_cell.value, start_row, old_end, new_end
                    )

    # Populate data rows
    for idx, row_obj in enumerate(rows_data):
        r_num = start_row + idx
        for col_spec in columns:
            c_idx = int(col_spec["col_index"]) + 1 if col_spec.get("zero_based", True) else int(col_spec["col_index"])
            if c_idx in formula_cols:
                continue  # Never overwrite formula column with static text
            key = col_spec["key"]
            if col_spec.get("auto_sequence") and key not in row_obj:
                val = idx + 1
            else:
                val = row_obj.get(key)
            if val is None:
                continue
            coord = f"{get_column_letter(c_idx)}{r_num}"
            write_xlsx_cell(ws, coord, val, col_spec.get("formatting"))

    return warnings

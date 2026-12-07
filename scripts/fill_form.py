"""Deterministic Enterprise Form Injector (Word .docx & Excel .xlsx/.xlsm, Single & Batch)."""

from __future__ import annotations

import argparse
import csv
import json
import re
import shutil
import sys
from pathlib import Path
from typing import Any

import docx
import openpyxl
from lxml import etree

from docx_engine import (
    clone_docx_table_row,
    find_docx_span,
    get_table_physical_cell,
    resolve_docx_paragraph,
    set_cell_paragraph_text,
    set_docx_textbox_value,
    splice_paragraph_span,
)
from form_common import load_json, resolve_registry_path, slugify_vi, w_tag
from xlsx_engine import fill_xlsx_table, write_xlsx_cell


def resolve_form_dir(form_code: str | None, form_dir: str | None, registry: str | None) -> Path:
    """Resolve a form bundle directory from --form-dir or --form <form_code>."""
    if form_dir:
        return Path(form_dir).resolve()
    if not form_code:
        raise ValueError("Provide either --form <form_code> or --form-dir <path>")
    reg_root = resolve_registry_path(registry)
    catalog_path = reg_root / "catalog.json"
    if not catalog_path.exists():
        raise FileNotFoundError(f"catalog.json not found at {catalog_path}")
    catalog = load_json(catalog_path)
    code_norm = form_code.strip().lower()
    for entry in catalog.get("forms", []):
        if (entry.get("form_code") or "").strip().lower() == code_norm:
            return (reg_root / entry["path"]).resolve()
    raise FileNotFoundError(f"Form code {form_code!r} not found in {catalog_path}")


def _coerce_value(val: Any, val_type: str) -> Any:
    if val is None:
        return None
    if val_type == "integer":
        if isinstance(val, int) and not isinstance(val, bool):
            return val
        return int(float(str(val).strip().replace(",", "")))
    if val_type in ("number", "float"):
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            return val
        return float(str(val).strip().replace(",", ""))
    if val_type == "boolean":
        if isinstance(val, bool):
            return val
        return str(val).strip().lower() in ("true", "1", "yes", "co", "có", "x", "✓")
    return str(val)


def _check_constraints(key: str, val: Any, ph: dict[str, Any]) -> list[str]:
    errs: list[str] = []
    c = ph.get("constraints", {})
    if val is None or (isinstance(val, str) and not val.strip()):
        return errs
    s_val = str(val)
    max_len = c.get("max_length")
    if max_len and len(s_val) > int(max_len):
        errs.append(f"Field '{key}' length {len(s_val)} exceeds max_length={max_len}")
    min_len = c.get("min_length")
    if min_len and len(s_val) < int(min_len):
        errs.append(f"Field '{key}' length {len(s_val)} is under min_length={min_len}")
    pattern = c.get("pattern")
    if pattern and not re.match(pattern, s_val):
        errs.append(f"Field '{key}' value {s_val!r} does not match pattern {pattern!r}")
    enum_vals = c.get("enum")
    if enum_vals and val not in enum_vals and s_val not in [str(e) for e in enum_vals]:
        errs.append(f"Field '{key}' value {val!r} not in allowed enum {enum_vals}")
    return errs


def _parse_composite_value(raw_val: Any, slots: list[dict[str, Any]]) -> dict[str, str]:
    """Map either a dict or freeform date/time string into composite slot values."""
    if isinstance(raw_val, dict):
        return {str(k): str(v) for k, v in raw_val.items() if v is not None}
    text = str(raw_val).strip()
    slot_names = [s.get("slot_key", f"s{i}") for i, s in enumerate(slots)]
    # Common Vietnamese datetime pattern: 08h30 ngày 07/12/2026 or 08:30 07/12/2026
    m = re.search(r"(\d{1,2})\s*[h:]\s*(\d{1,2}).*?(\d{1,2})\s*[/\-]\s*(\d{1,2})\s*[/\-]\s*(\d{2,4})", text)
    if m and set(slot_names) >= {"gio", "phut", "ngay", "thang", "nam"}:
        return {
            "gio": m.group(1).zfill(2),
            "phut": m.group(2).zfill(2),
            "ngay": m.group(3).zfill(2),
            "thang": m.group(4).zfill(2),
            "nam": m.group(5),
        }
    parts = re.findall(r"[^\s/,:;\-]+", text)
    return {name: parts[i] for i, name in enumerate(slot_names) if i < len(parts)}


def _fill_docx(
    tpl_path: Path,
    rules: dict[str, Any],
    payload: dict[str, Any],
    out_path: Path,
    allow_draft_markers: bool = False,
) -> list[str]:
    warnings: list[str] = []
    out_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(tpl_path, out_path)
    doc = docx.Document(str(out_path))

    # 1. Fill placeholders
    for ph in rules.get("placeholders", []):
        key = ph["key"]
        kind = ph.get("kind", "inline_dot_leader")
        loc = ph["locator"]
        fmt = ph.get("formatting", {})
        c = ph.get("constraints", {})
        ai = ph.get("ai_rules", {})
        raw_val = payload.get(key)

        is_empty = raw_val is None or (isinstance(raw_val, str) and not raw_val.strip()) or (isinstance(raw_val, list) and not raw_val)
        if is_empty:
            if c.get("required") and allow_draft_markers:
                raw_val = f"[CHƯA CÓ: {ph.get('label', key)}]"
            else:
                behavior = ai.get("empty_behavior", "keep_template")
                if behavior == "keep_template":
                    continue
                if behavior == "default_value" and ai.get("default_value") is not None:
                    raw_val = ai["default_value"]
                elif behavior == "clear":
                    raw_val = ""
                else:
                    continue

        if kind == "textbox_checkbox":
            options_map = loc.get("options_map", {})
            if options_map:
                selected = raw_val if isinstance(raw_val, list) else [raw_val]
                selected_norm = {str(x).strip().lower() for x in selected if x is not None}
                mark_char = loc.get("checked_mark", "✓")
                for opt_key, shape_name in options_map.items():
                    mark = mark_char if opt_key.lower() in selected_norm else ""
                    if not set_docx_textbox_value(doc, shape_name, mark, fmt):
                        warnings.append(f"Shape {shape_name!r} not found for '{key}'")
            else:
                checked = _coerce_value(raw_val, "boolean")
                mark = loc.get("checked_mark", "✓") if checked else ""
                if not set_docx_textbox_value(doc, loc["shape_name"], mark, fmt):
                    warnings.append(f"Shape {loc['shape_name']!r} not found for '{key}'")
            continue

        p_el = resolve_docx_paragraph(doc, loc)

        if kind == "composite_slots":
            slots = loc.get("slots", [])
            slot_vals = _parse_composite_value(raw_val, slots)
            # Resolve all slot spans against the unmodified paragraph first, then splice right-to-left
            resolved_slots: list[tuple[int, int, str]] = []
            for slot in slots:
                s_key = slot.get("slot_key")
                if s_key not in slot_vals:
                    continue
                full_t, _, start_c, end_c = find_docx_span(p_el, slot)
                prev_ch = full_t[start_c - 1] if start_c > 0 else " "
                next_ch = full_t[end_c] if end_c < len(full_t) else ""
                val_s = str(slot_vals[s_key]).strip()
                prefix_sp = "" if prev_ch in (" ", "\t", "/") else " "
                suffix_sp = "" if (not next_ch or next_ch in (" ", "\t", ",", "/")) else " "
                resolved_slots.append((start_c, end_c, f"{prefix_sp}{val_s}{suffix_sp}"))
            for start_c, end_c, rep_txt in sorted(resolved_slots, key=lambda x: x[0], reverse=True):
                splice_paragraph_span(p_el, start_c, end_c, rep_txt, fmt)
            continue

        val_str = str(_coerce_value(raw_val, ph.get("type", "string"))).strip()
        if kind == "table_cell_blank":
            tc = get_table_physical_cell(doc.tables[int(loc["table_index"])], int(loc["row_index"]), int(loc["cell_index"]))
            set_cell_paragraph_text(tc, val_str, fmt)
            continue

        full_t, _, start_c, end_c = find_docx_span(p_el, loc)
        dot_mode = fmt.get("dot_leader_mode", "replace_keep_prefix_space")
        if val_str and dot_mode == "replace_keep_prefix_space":
            prev_ch = full_t[start_c - 1] if start_c > 0 else " "
            if start_c > 0 and prev_ch not in (" ", "\t", "\n"):
                val_str = " " + val_str
            # Keep clean spacing before anchor_after if inline multiple fields share a line
            aa = loc.get("anchor_after") or ""
            next_ch = full_t[end_c] if end_c < len(full_t) else " "
            if aa and next_ch not in (" ", "\t", "\n"):
                val_str = val_str + "   "
        splice_paragraph_span(p_el, start_c, end_c, val_str, fmt)

        # Clear continuation dot lines (e.g., Hiện trạng line 2, Đề xuất line 2)
        for cont_idx in loc.get("continuation_paragraphs", []):
            cont_p = resolve_docx_paragraph(
                doc, {"scope": loc.get("scope", "body_paragraph"), "paragraph_index": cont_idx}
            )
            splice_paragraph_span(cont_p, 0, len("".join(cont_p.xpath(".//w:t/text()"))), "", fmt)
            has_media = any(
                etree.QName(el).localname in ("drawing", "AlternateContent", "pict")
                for el in cont_p.iter()
            )
            if not has_media and len(val_str.strip()) > 65:
                # Collapse vertical height to 1pt without removing <w:p> so paragraph indices stay invariant
                ppr = cont_p.find(w_tag("pPr"))
                if ppr is None:
                    ppr = etree.Element(w_tag("pPr"))
                    cont_p.insert(0, ppr)
                sp_el = ppr.find(w_tag("spacing"))
                if sp_el is None:
                    sp_el = etree.SubElement(ppr, w_tag("spacing"))
                sp_el.set(w_tag("before"), "0")
                sp_el.set(w_tag("after"), "0")
                sp_el.set(w_tag("line"), "20")
                sp_el.set(w_tag("lineRule"), "exact")

    # 2. Fill tables
    for tbl_spec in rules.get("tables", []):
        t_key = tbl_spec["key"]
        rows_data = payload.get(t_key) or []
        if not rows_data:
            continue
        loc = tbl_spec["locator"]
        table = doc.tables[int(loc["table_index"])]
        start_row = int(loc["data_start_row"])
        tpl_count = int(loc.get("template_row_count", 1))
        policy = tbl_spec.get("overflow_policy", "clone_rows")

        if len(rows_data) > tpl_count:
            if policy == "truncate_warn":
                warnings.append(f"Table '{t_key}' truncated from {len(rows_data)} to {tpl_count} rows.")
                rows_data = rows_data[:tpl_count]
            elif policy == "clone_rows":
                extra = len(rows_data) - tpl_count
                last_tpl_idx = start_row + tpl_count - 1
                for i in range(extra):
                    clone_docx_table_row(table._tbl, last_tpl_idx, last_tpl_idx + i)
            elif policy == "paginate_form":
                warnings.append(
                    f"Table '{t_key}' has {len(rows_data)} rows (> {tpl_count}); filling first {tpl_count} rows and exporting continuation page."
                )
                extra_rows = rows_data[tpl_count:]
                rows_data = rows_data[:tpl_count]
                extra_out = out_path.with_stem(out_path.stem + "_page2")
                extra_payload = dict(payload)
                extra_payload[t_key] = extra_rows
                warnings.extend(_fill_docx(tpl_path, rules, extra_payload, extra_out, allow_draft_markers))

        for r_offset, row_obj in enumerate(rows_data):
            tr_idx = start_row + r_offset
            for col in tbl_spec.get("columns", []):
                c_idx = int(col["col_index"])
                c_key = col["key"]
                if col.get("auto_sequence") and c_key not in row_obj:
                    cell_val = str(r_offset + 1)
                else:
                    raw_c = row_obj.get(c_key)
                    cell_val = "" if raw_c is None else str(raw_c)
                if cell_val == "":
                    continue
                tc = get_table_physical_cell(table, tr_idx, c_idx)
                set_cell_paragraph_text(tc, cell_val, col.get("formatting"))

    doc.save(str(out_path))
    return warnings


def _fill_xlsx(
    tpl_path: Path,
    rules: dict[str, Any],
    payload: dict[str, Any],
    out_path: Path,
    allow_draft_markers: bool = False,
) -> list[str]:
    warnings: list[str] = []
    out_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(tpl_path, out_path)
    keep_vba = tpl_path.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(str(out_path), keep_vba=keep_vba)

    for ph in rules.get("placeholders", []):
        key = ph["key"]
        loc = ph["locator"]
        c = ph.get("constraints", {})
        ai = ph.get("ai_rules", {})
        raw_val = payload.get(key)

        is_empty = raw_val is None or (isinstance(raw_val, str) and not raw_val.strip())
        if is_empty:
            if c.get("required") and allow_draft_markers:
                raw_val = f"[CHƯA CÓ: {ph.get('label', key)}]"
            else:
                behavior = ai.get("empty_behavior", "keep_template")
                if behavior == "default_value" and ai.get("default_value") is not None:
                    raw_val = ai["default_value"]
                elif behavior == "clear":
                    raw_val = ""
                else:
                    continue

        val = _coerce_value(raw_val, ph.get("type", "string"))
        ws = wb[loc["sheet"]]
        write_xlsx_cell(
            ws,
            loc["cell"],
            val,
            ph.get("formatting"),
            allow_formula_overwrite=bool(loc.get("allow_formula_overwrite", False)),
        )

    for tbl_spec in rules.get("tables", []):
        rows_data = payload.get(tbl_spec["key"]) or []
        if not rows_data:
            continue
        ws = wb[tbl_spec["locator"]["sheet"]]
        warnings.extend(fill_xlsx_table(ws, tbl_spec, rows_data))

    wb.save(str(out_path))
    return warnings


def validate_payload_against_rules(
    rules: dict[str, Any],
    payload: dict[str, Any],
    allow_draft_markers: bool = False,
) -> tuple[list[str], list[str]]:
    """Check required fields and constraints; returns (missing_required, constraint_errors)."""
    missing: list[str] = []
    errors: list[str] = []
    for ph in rules.get("placeholders", []):
        key = ph["key"]
        c = ph.get("constraints", {})
        val = payload.get(key)
        is_empty = val is None or (isinstance(val, str) and not val.strip()) or (isinstance(val, list) and not val)
        if c.get("required") and is_empty and not allow_draft_markers:
            missing.append(f"{key} ({ph.get('label', key)})")
        elif not is_empty:
            errors.extend(_check_constraints(key, val, ph))

    for tbl in rules.get("tables", []):
        t_key = tbl["key"]
        rows = payload.get(t_key) or []
        tc = tbl.get("constraints", {})
        if tc.get("required") and len(rows) < int(tc.get("min_items", 1)) and not allow_draft_markers:
            missing.append(f"{t_key} (bảng dữ liệu cần tối thiểu {tc.get('min_items', 1)} dòng)")
    return missing, errors


def fill_single(
    form_dir: Path,
    payload: dict[str, Any],
    out_path: Path,
    allow_draft_markers: bool = False,
) -> dict[str, Any]:
    """Validate payload and execute deterministic form filling."""
    rules = load_json(form_dir / "rules.json")
    form_meta = rules["form"]
    tpl_path = form_dir / form_meta["template_file"]

    missing, c_errs = validate_payload_against_rules(rules, payload, allow_draft_markers=allow_draft_markers)
    if missing or c_errs:
        return {
            "status": "MISSING_REQUIRED" if missing else "CONSTRAINT_ERROR",
            "form_code": form_meta["form_code"],
            "missing_required": missing,
            "constraint_errors": c_errs,
        }

    fmt = form_meta["format"].lower()
    if fmt == "docx":
        warnings = _fill_docx(tpl_path, rules, payload, out_path, allow_draft_markers)
    elif fmt in ("xlsx", "xlsm"):
        warnings = _fill_xlsx(tpl_path, rules, payload, out_path, allow_draft_markers)
    else:
        raise ValueError(f"Unsupported format: {fmt}")

    return {
        "status": "FILLED",
        "form_code": form_meta["form_code"],
        "output_file": str(out_path.resolve()),
        "warnings": warnings,
    }


def _load_batch_records(batch_path: Path) -> list[dict[str, Any]]:
    ext = batch_path.suffix.lower()
    if ext == ".json":
        data = load_json(batch_path)
        if isinstance(data, list):
            return data
        if isinstance(data, dict) and isinstance(data.get("records"), list):
            return data["records"]
        raise ValueError("Batch JSON must be a list of objects or {'records': [...]}")
    if ext == ".csv":
        with open(batch_path, "r", encoding="utf-8-sig", newline="") as fh:
            return [dict(row) for row in csv.DictReader(fh)]
    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(str(batch_path), data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return []
        headers = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(rows[0])]
        records = []
        for r in rows[1:]:
            if all(v is None for v in r):
                continue
            records.append({headers[i]: r[i] for i in range(min(len(headers), len(r)))})
        return records
    raise ValueError(f"Unsupported batch file extension: {ext}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Fill an Enterprise Form (.docx/.xlsx) using rules.json.")
    parser.add_argument("--form", help="Form code in catalog.json (e.g. BPSX-BM02)")
    parser.add_argument("--form-dir", help="Explicit path to form bundle directory")
    parser.add_argument("--registry", help="Registry repository root path")
    parser.add_argument("--data", help="JSON payload file for single form fill")
    parser.add_argument("--batch", help="Batch input (.json, .csv, .xlsx) for multiple forms")
    parser.add_argument("--out", required=True, help="Output file path (single) or directory (batch)")
    parser.add_argument("--name-field", help="Payload field used in batch output filename")
    parser.add_argument("--allow-draft-markers", action="store_true", help="Insert [CHƯA CÓ: ...] instead of failing on missing required fields")
    args = parser.parse_args()

    form_dir = resolve_form_dir(args.form, args.form_dir, args.registry)
    rules = load_json(form_dir / "rules.json")
    form_code = rules["form"]["form_code"]
    ext = rules["form"]["format"].lower()

    if args.batch:
        records = _load_batch_records(Path(args.batch))
        out_dir = Path(args.out).resolve()
        out_dir.mkdir(parents=True, exist_ok=True)
        results = []
        any_error = False
        for idx, rec in enumerate(records, start=1):
            label = slugify_vi(str(rec.get(args.name_field, ""))) if args.name_field and rec.get(args.name_field) else f"{idx:03d}"
            out_file = out_dir / f"{form_code}_{label}.{ext}"
            res = fill_single(form_dir, rec, out_file, allow_draft_markers=args.allow_draft_markers)
            if res["status"] != "FILLED":
                any_error = True
            results.append(res)
        print(json.dumps({"batch_total": len(records), "results": results}, ensure_ascii=False, indent=2))
        return 2 if any_error else 0

    if not args.data:
        parser.error("Provide --data <payload.json> or --batch <records>")
    payload = load_json(args.data)
    res = fill_single(form_dir, payload, Path(args.out).resolve(), allow_draft_markers=args.allow_draft_markers)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["status"] == "FILLED" else 2


if __name__ == "__main__":
    raise SystemExit(main())

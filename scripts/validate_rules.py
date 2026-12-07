"""Schema, template integrity, and locator resolution validator for rules.json."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any

import docx
import openpyxl

from docx_engine import find_docx_span, list_docx_textboxes, resolve_docx_paragraph
from form_common import file_sha256, load_json
from xlsx_engine import is_formula_cell, resolve_writable_coord

VALID_STATUSES = {"draft", "approved", "deprecated"}
VALID_ENGINES = {"docx", "xlsx", "xlsm"}


def validate_form_bundle(
    form_dir: Path | str,
    require_approved: bool = False,
    strict_sha: bool = True,
) -> tuple[bool, list[str], list[str]]:
    """Validate a form bundle directory containing rules.json and original.<ext>.

    Returns (is_valid, errors, warnings).
    """
    form_path = Path(form_dir).resolve()
    errors: list[str] = []
    warnings: list[str] = []

    rules_file = form_path / "rules.json"
    if not rules_file.exists():
        return False, [f"Missing rules.json in {form_path}"], warnings

    try:
        rules = load_json(rules_file)
    except Exception as exc:
        return False, [f"Invalid JSON in {rules_file}: {exc}"], warnings

    if rules.get("$schema") != "enterprise-form-rules/v1.0":
        errors.append(f"Unexpected $schema: {rules.get('$schema')!r} (expected 'enterprise-form-rules/v1.0')")

    form_meta = rules.get("form")
    if not isinstance(form_meta, dict):
        return False, ["Missing or invalid 'form' metadata object"], warnings

    for req_key in ("form_code", "title", "category", "template_file", "format", "status"):
        if not form_meta.get(req_key):
            errors.append(f"Missing form.{req_key}")

    status = form_meta.get("status")
    if status not in VALID_STATUSES:
        errors.append(f"Invalid form.status={status!r}; must be one of {sorted(VALID_STATUSES)}")
    if require_approved and status != "approved":
        errors.append(f"Form '{form_meta.get('form_code')}' status is {status!r}; must be 'approved' before syncing")

    tpl_name = form_meta.get("template_file", "")
    tpl_path = form_path / tpl_name
    if not tpl_path.exists():
        return False, errors + [f"Template file not found: {tpl_path}"], warnings

    expected_sha = form_meta.get("template_sha256")
    actual_sha = file_sha256(tpl_path)
    if expected_sha and strict_sha and expected_sha != actual_sha:
        errors.append(
            f"Original template '{tpl_name}' was modified! Expected SHA-256 {expected_sha[:12]}..., got {actual_sha[:12]}..."
        )
    elif not expected_sha:
        warnings.append("form.template_sha256 is missing; integrity protection disabled until re-analyzed/approved.")

    fmt = (form_meta.get("format") or "").lower()
    if fmt not in VALID_ENGINES:
        errors.append(f"Unsupported form.format={fmt!r}")
        return False, errors, warnings

    # Open template once to verify every locator
    doc = None
    wb = None
    textbox_names: set[str] = set()
    try:
        if fmt == "docx":
            doc = docx.Document(str(tpl_path))
            textbox_names = {b["shape_name"] for b in list_docx_textboxes(doc)}
        else:
            wb = openpyxl.load_workbook(str(tpl_path), data_only=False)
    except Exception as exc:
        return False, errors + [f"Failed to open template {tpl_path}: {exc}"], warnings

    seen_keys: set[str] = set()
    placeholders = rules.get("placeholders", [])
    if not isinstance(placeholders, list):
        errors.append("'placeholders' must be a list")
        placeholders = []

    for idx, ph in enumerate(placeholders):
        key = ph.get("key")
        if not key:
            errors.append(f"placeholders[{idx}] missing 'key'")
            continue
        if key in seen_keys:
            errors.append(f"Duplicate placeholder key: {key!r}")
        seen_keys.add(key)

        ph_status = ph.get("status", "draft")
        if require_approved and ph_status != "approved":
            errors.append(f"Placeholder '{key}' status is {ph_status!r} (must be 'approved')")

        if not ph.get("ai_rules", {}).get("extraction_context"):
            warnings.append(f"Placeholder '{key}' lacks ai_rules.extraction_context")
        if not ph.get("ai_rules", {}).get("writing_tone"):
            warnings.append(f"Placeholder '{key}' lacks ai_rules.writing_tone")

        loc = ph.get("locator")
        if not isinstance(loc, dict):
            errors.append(f"Placeholder '{key}' missing 'locator'")
            continue

        _validate_placeholder_locator(key, ph, loc, doc, wb, textbox_names, errors, warnings)

    tables = rules.get("tables", [])
    if not isinstance(tables, list):
        errors.append("'tables' must be a list")
        tables = []

    for idx, tbl in enumerate(tables):
        key = tbl.get("key")
        if not key:
            errors.append(f"tables[{idx}] missing 'key'")
            continue
        if key in seen_keys:
            errors.append(f"Duplicate table/placeholder key: {key!r}")
        seen_keys.add(key)
        _validate_table_spec(key, tbl, doc, wb, require_approved, errors)

    return len(errors) == 0, errors, warnings


def _validate_placeholder_locator(
    key: str,
    ph: dict[str, Any],
    loc: dict[str, Any],
    doc: docx.Document | None,
    wb: openpyxl.Workbook | None,
    textbox_names: set[str],
    errors: list[str],
    warnings: list[str],
) -> None:
    engine = loc.get("engine")
    kind = ph.get("kind", "")

    if engine == "docx":
        if doc is None:
            errors.append(f"Placeholder '{key}' uses docx engine on non-docx form")
            return
        if kind == "textbox_checkbox" or loc.get("scope") == "textbox":
            shape_name = loc.get("shape_name")
            if not shape_name or shape_name not in textbox_names:
                # Also support radio/group of shapes inside options_map
                options_map = loc.get("options_map", {})
                if options_map:
                    for opt_val, s_name in options_map.items():
                        if s_name not in textbox_names:
                            errors.append(f"Placeholder '{key}' option {opt_val!r} shape {s_name!r} not found in DOCX")
                else:
                    errors.append(f"Placeholder '{key}' textbox shape_name={shape_name!r} not found in DOCX")
            return

        try:
            p_el = resolve_docx_paragraph(doc, loc)
            if kind == "composite_slots":
                slots = loc.get("slots", [])
                if not slots:
                    errors.append(f"Composite placeholder '{key}' has empty 'slots'")
                for s_idx, slot in enumerate(slots):
                    find_docx_span(p_el, slot)
            elif kind != "table_cell_blank":
                find_docx_span(p_el, loc)
            for cont_idx in loc.get("continuation_paragraphs", []):
                _ = resolve_docx_paragraph(doc, {"scope": loc.get("scope", "body_paragraph"), "paragraph_index": cont_idx})
        except Exception as exc:
            errors.append(f"Placeholder '{key}' docx locator invalid: {exc}")

    elif engine in ("xlsx", "xlsm"):
        if wb is None:
            errors.append(f"Placeholder '{key}' uses xlsx engine on non-xlsx form")
            return
        sheet = loc.get("sheet")
        cell = loc.get("cell")
        if not sheet or sheet not in wb.sheetnames:
            errors.append(f"Placeholder '{key}' sheet={sheet!r} not found")
            return
        if not cell:
            errors.append(f"Placeholder '{key}' missing 'cell'")
            return
        ws = wb[sheet]
        try:
            resolve_writable_coord(ws, cell)
            if is_formula_cell(ws, cell) and not loc.get("allow_formula_overwrite"):
                warnings.append(f"Placeholder '{key}' targets formula cell {sheet}!{cell}; protected unless formula flag changes")
        except Exception as exc:
            errors.append(f"Placeholder '{key}' invalid cell {sheet}!{cell}: {exc}")
    else:
        errors.append(f"Placeholder '{key}' has unknown locator.engine={engine!r}")


def _validate_table_spec(
    key: str,
    tbl: dict[str, Any],
    doc: docx.Document | None,
    wb: openpyxl.Workbook | None,
    require_approved: bool,
    errors: list[str],
) -> None:
    if require_approved and tbl.get("status", "draft") != "approved":
        errors.append(f"Table '{key}' status is {tbl.get('status')!r} (must be 'approved')")
    loc = tbl.get("locator") or {}
    engine = loc.get("engine")
    if engine == "docx" and doc is not None:
        t_idx = int(loc.get("table_index", -1))
        if t_idx < 0 or t_idx >= len(doc.tables):
            errors.append(f"Table '{key}' table_index={t_idx} out of range")
            return
        start_row = int(loc.get("data_start_row", 1))
        tpl_rows = int(loc.get("template_row_count", 1))
        if start_row + tpl_rows > len(doc.tables[t_idx]._tbl.tr_lst):
            errors.append(f"Table '{key}' data_start_row+template_row_count exceeds actual table row count")
    elif engine in ("xlsx", "xlsm") and wb is not None:
        sheet = loc.get("sheet")
        if not sheet or sheet not in wb.sheetnames:
            errors.append(f"Table '{key}' sheet={sheet!r} not found")
    else:
        errors.append(f"Table '{key}' invalid or mismatched locator.engine={engine!r}")

    if not tbl.get("columns"):
        errors.append(f"Table '{key}' has no columns defined")


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate an Enterprise Form rule bundle.")
    parser.add_argument("form_dir", help="Path to form directory containing rules.json and original.<ext>")
    parser.add_argument("--require-approved", action="store_true", help="Require status == 'approved'")
    parser.add_argument("--no-sha-check", action="store_true", help="Skip SHA-256 comparison on original template")
    args = parser.parse_args()

    ok, errors, warnings = validate_form_bundle(
        args.form_dir,
        require_approved=args.require_approved,
        strict_sha=not args.no_sha_check,
    )
    for w in warnings:
        print(f"[WARN] {w}")
    for e in errors:
        print(f"[ERROR] {e}", file=sys.stderr)
    if ok:
        print(f"[OK] Validated form bundle: {Path(args.form_dir).resolve()}")
        return 0
    return 1


if __name__ == "__main__":
    raise SystemExit(main())

"""Two-layer post-fill verification for Enterprise Forms (Layer 1 XML/Cell + Layer 2 PDF render)."""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

import docx
import openpyxl
from lxml import etree

from docx_engine import list_docx_textboxes, resolve_docx_paragraph
from fill_form import resolve_form_dir
from form_common import (
    DOT_LEADER_RE,
    extract_paragraph_text_and_spans,
    file_sha256,
    load_json,
    read_ppr_formatting,
    read_rpr_formatting,
)
from xlsx_engine import resolve_writable_coord


def _verify_docx_layer1(
    tpl_path: Path,
    filled_path: Path,
    rules: dict[str, Any],
    payload: dict[str, Any] | None,
) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []

    tpl_doc = docx.Document(str(tpl_path))
    out_doc = docx.Document(str(filled_path))

    # Page setup check
    if len(tpl_doc.sections) == len(out_doc.sections):
        ts, os_ = tpl_doc.sections[0], out_doc.sections[0]
        if abs(ts.page_width.mm - os_.page_width.mm) > 0.5 or abs(ts.page_height.mm - os_.page_height.mm) > 0.5:
            errors.append("Page dimensions shifted compared to original template")

    # Table count check
    if len(tpl_doc.tables) != len(out_doc.tables):
        errors.append(f"Table count changed ({len(tpl_doc.tables)} -> {len(out_doc.tables)})")

    out_boxes = {b["shape_name"]: b["text"] for b in list_docx_textboxes(out_doc)}

    for ph in rules.get("placeholders", []):
        key = ph["key"]
        kind = ph.get("kind", "inline_dot_leader")
        loc = ph["locator"]
        fmt = ph.get("formatting", {})
        c = ph.get("constraints", {})

        if kind == "textbox_checkbox":
            if loc.get("options_map"):
                for opt_k, s_name in loc["options_map"].items():
                    if s_name not in out_boxes:
                        errors.append(f"Checkbox shape {s_name!r} disappeared from filled document")
            elif loc.get("shape_name") not in out_boxes:
                errors.append(f"Checkbox shape {loc.get('shape_name')!r} disappeared from filled document")
            continue

        try:
            p_el = resolve_docx_paragraph(out_doc, loc)
        except Exception as exc:
            errors.append(f"Cannot resolve paragraph for '{key}' in filled document: {exc}")
            continue

        text, spans = extract_paragraph_text_and_spans(p_el)

        # Verify expected payload text appears if payload provided
        if payload and payload.get(key) not in (None, "") and kind != "composite_slots":
            expected_snip = str(payload[key]).strip()
            if expected_snip and expected_snip not in text:
                errors.append(f"Filled value for '{key}' not found in target paragraph: {text!r}")

        if "[CHƯA CÓ:" in text:
            warnings.append(f"Draft marker present for '{key}' in output")

        # Verify font name/size at target runs when specified in formatting
        expected_font = fmt.get("font_name")
        expected_size = fmt.get("font_size_pt")
        if spans and (expected_font or expected_size):
            matched_run = False
            for sp in spans:
                r_fmt = read_rpr_formatting(sp["run_el"], p_el)
                if expected_font and r_fmt.get("font_name") and r_fmt["font_name"] != expected_font:
                    continue
                if expected_size and r_fmt.get("font_size_pt") and abs(float(r_fmt["font_size_pt"]) - float(expected_size)) > 0.5:
                    continue
                matched_run = True
                break
            if not matched_run:
                warnings.append(
                    f"Run formatting on '{key}' may differ from expected ({expected_font} {expected_size}pt)"
                )

        # Verify required inline dot-leader doesn't still contain raw unresolved dots
        if c.get("required") and kind == "inline_dot_leader" and payload and payload.get(key):
            ab = loc.get("anchor_before") or ""
            aa = loc.get("anchor_after") or ""
            if ab and aa and f"{ab}{DOT_LEADER_RE.pattern}{aa}" in text:
                errors.append(f"Stray dot leader remains for required '{key}'")

        # Check paragraph alignment preservation
        expected_align = fmt.get("alignment")
        if expected_align:
            actual_align = read_ppr_formatting(p_el).get("alignment")
            if actual_align != expected_align:
                warnings.append(f"Paragraph alignment for '{key}' is {actual_align!r}, expected {expected_align!r}")

    return errors, warnings


def _verify_xlsx_layer1(
    tpl_path: Path,
    filled_path: Path,
    rules: dict[str, Any],
    payload: dict[str, Any] | None,
) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []

    tpl_wb = openpyxl.load_workbook(str(tpl_path), data_only=False)
    out_wb = openpyxl.load_workbook(str(filled_path), data_only=False)

    # Check placeholders & formulas
    for ph in rules.get("placeholders", []):
        key = ph["key"]
        loc = ph["locator"]
        ws_out = out_wb[loc["sheet"]]
        tl, _ = resolve_writable_coord(ws_out, loc["cell"])
        val = ws_out[tl].value
        if ph.get("constraints", {}).get("required") and (val is None or str(val).strip() == ""):
            errors.append(f"Required Excel placeholder '{key}' ({loc['sheet']}!{tl}) is empty")
        if isinstance(val, str) and any(err in val for err in ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A")):
            errors.append(f"Excel formula error {val!r} at {loc['sheet']}!{tl}")

    # Verify template formula cells that were not dynamic table data remain formulas
    for tbl in rules.get("tables", []):
        sheet = tbl["locator"]["sheet"]
        ws_out = out_wb[sheet]
        start_r = int(tbl["locator"]["data_start_row"])
        rows_cnt = len(payload.get(tbl["key"], [])) if payload else int(tbl["locator"].get("template_row_count", 1))
        for fc in tbl.get("formula_columns", []):
            c_idx = int(fc["col_index"])
            for r in range(start_r, start_r + rows_cnt):
                v = ws_out.cell(row=r, column=c_idx).value
                if not (isinstance(v, str) and v.startswith("=")):
                    errors.append(f"Missing row formula in table '{tbl['key']}' at {sheet}!R{r}C{c_idx}")

    # General check: no formula error strings anywhere in output workbook
    for ws in out_wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str) and any(err in v for err in ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!")):
                    errors.append(f"Formula error {v!r} detected in sheet {ws.title}")

    _ = tpl_wb
    return errors, warnings


def _try_layer2_render(filled_path: Path, expected_pages: int | None) -> dict[str, Any]:
    """Optional Layer 2 PDF render via LibreOffice or Windows MS Office COM."""
    soffice = shutil.which("soffice")
    if soffice:
        with tempfile.TemporaryDirectory() as tmpdir:
            proc = subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmpdir, str(filled_path)],
                capture_output=True,
                text=True,
                timeout=60,
            )
            pdf_path = Path(tmpdir) / f"{filled_path.stem}.pdf"
            if proc.returncode == 0 and pdf_path.exists():
                page_count = _count_pdf_pages(pdf_path)
                return {
                    "ran": True,
                    "engine": "libreoffice",
                    "page_count": page_count,
                    "page_overflow": bool(expected_pages and page_count and page_count > expected_pages),
                }

    # Try Windows COM fallback only if pywin32 is installed and docx/xlsx
    try:
        import win32com.client  # type: ignore

        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_out = Path(tmpdir) / f"{filled_path.stem}.pdf"
            ext = filled_path.suffix.lower()
            if ext == ".docx":
                word = win32com.client.DispatchEx("Word.Application")
                word.Visible = False
                doc = word.Documents.Open(str(filled_path.resolve()), ReadOnly=True)
                doc.SaveAs(str(pdf_out), FileFormat=17)
                doc.Close(False)
                word.Quit()
            elif ext in (".xlsx", ".xlsm"):
                excel = win32com.client.DispatchEx("Excel.Application")
                excel.Visible = False
                wb = excel.Workbooks.Open(str(filled_path.resolve()), ReadOnly=True)
                wb.ExportAsFixedFormat(0, str(pdf_out))
                wb.Close(False)
                excel.Quit()
            if pdf_out.exists():
                page_count = _count_pdf_pages(pdf_out)
                return {
                    "ran": True,
                    "engine": "ms_office_com",
                    "page_count": page_count,
                    "page_overflow": bool(expected_pages and page_count and page_count > expected_pages),
                }
    except Exception:
        pass

    return {
        "ran": False,
        "engine": None,
        "reason": "LibreOffice (soffice) / pywin32 COM unavailable; Layer 1 structural check completed.",
    }


def _count_pdf_pages(pdf_path: Path) -> int | None:
    """Best-effort PDF page count without mandatory external deps."""
    try:
        import pypdf  # type: ignore
        return len(pypdf.PdfReader(str(pdf_path)).pages)
    except Exception:
        pass
    data = pdf_path.read_bytes()
    matches = data.count(b"/Type /Page") - data.count(b"/Type /Pages")
    return matches if matches > 0 else None


def verify_filled_file(
    form_dir: Path,
    filled_file: Path,
    payload: dict[str, Any] | None = None,
    run_layer2: bool = True,
) -> dict[str, Any]:
    """Run Layer 1 structural/style/formula check and optional Layer 2 render check."""
    rules = load_json(form_dir / "rules.json")
    form_meta = rules["form"]
    tpl_path = form_dir / form_meta["template_file"]

    errors: list[str] = []
    warnings: list[str] = []

    expected_sha = form_meta.get("template_sha256")
    if expected_sha and file_sha256(tpl_path) != expected_sha:
        errors.append("Original template SHA-256 mismatch — template file was altered!")

    fmt = form_meta["format"].lower()
    if fmt == "docx":
        e1, w1 = _verify_docx_layer1(tpl_path, filled_file, rules, payload)
    elif fmt in ("xlsx", "xlsm"):
        e1, w1 = _verify_xlsx_layer1(tpl_path, filled_file, rules, payload)
    else:
        e1, w1 = [f"Unsupported format {fmt!r}"], []

    errors.extend(e1)
    warnings.extend(w1)

    layer2 = {"ran": False}
    if run_layer2:
        expected_pages = form_meta.get("page_setup", {}).get("expected_pages")
        layer2 = _try_layer2_render(filled_file, expected_pages)
        if layer2.get("page_overflow"):
            warnings.append(
                f"Page overflow detected: rendered {layer2['page_count']} pages (template expects {expected_pages})."
            )

    return {
        "verified": len(errors) == 0,
        "form_code": form_meta["form_code"],
        "filled_file": str(filled_file.resolve()),
        "layer1_errors": errors,
        "warnings": warnings,
        "layer2_render": layer2,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify a filled Enterprise Form against rules.json.")
    parser.add_argument("--form", help="Form code in catalog.json")
    parser.add_argument("--form-dir", help="Explicit form directory")
    parser.add_argument("--registry", help="Registry root path")
    parser.add_argument("--file", required=True, help="Filled output .docx/.xlsx file to verify")
    parser.add_argument("--data", help="Optional JSON payload to cross-check inserted values")
    parser.add_argument("--no-layer2", action="store_true", help="Skip optional Layer 2 PDF render check")
    args = parser.parse_args()

    form_dir = resolve_form_dir(args.form, args.form_dir, args.registry)
    payload = load_json(args.data) if args.data else None
    report = verify_filled_file(form_dir, Path(args.file), payload=payload, run_layer2=not args.no_layer2)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["verified"] else 1


if __name__ == "__main__":
    raise SystemExit(main())

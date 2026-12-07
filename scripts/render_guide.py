"""Deterministically render GUIDE.md from rules.json and rebuild catalog.json."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Any

from form_common import load_json, resolve_registry_path, save_json


def _fmt_summary(fmt: dict[str, Any]) -> str:
    parts: list[str] = []
    if fmt.get("font_name"):
        parts.append(str(fmt["font_name"]))
    if fmt.get("font_size_pt"):
        sz = fmt["font_size_pt"]
        parts.append(f"{int(sz) if float(sz).is_integer() else sz}pt")
    style_flags = []
    if fmt.get("bold"):
        style_flags.append("Đậm")
    if fmt.get("italic"):
        style_flags.append("Nghiêng")
    if fmt.get("underline"):
        style_flags.append("Gạch chân")
    if style_flags:
        parts.append("/".join(style_flags))
    align = fmt.get("alignment") or fmt.get("alignment_horizontal")
    if align:
        parts.append(f"căn {align}")
    if fmt.get("number_format") and fmt.get("number_format") != "General":
        parts.append(f"fmt `{fmt['number_format']}`")
    return ", ".join(parts) or "Kế thừa template"


def render_guide_markdown(rules: dict[str, Any]) -> str:
    """Render human/AI readable GUIDE.md strictly from rules.json."""
    form = rules.get("form", {})
    lines: list[str] = [
        f"# {form.get('form_code', 'FORM')} — {form.get('title', 'Biểu mẫu doanh nghiệp')}",
        "",
        "> **Lưu ý:** File này được sinh tự động từ `rules.json` (Single Source of Truth). Mọi chỉnh sửa quy tắc phải cập nhật vào `rules.json` rồi chạy lại `render_guide.py`.",
        "",
        "## 1. Thông tin tổng quan",
        f"- **Mã biểu mẫu:** `{form.get('form_code')}`",
        f"- **Nhóm / Phòng ban:** `{form.get('category')}` ({form.get('department', '')})",
        f"- **Định dạng gốc:** `{form.get('template_file')}` (`{form.get('format')}`)",
        f"- **Trạng thái:** `{form.get('status')}` (v{form.get('version', '1.0.0')})",
        f"- **Từ khóa nhận diện (aliases):** {', '.join(form.get('aliases', [])) or 'N/A'}",
    ]

    ps = form.get("page_setup", {})
    if ps:
        margins = ps.get("margins_mm", {})
        lines.append(
            f"- **Khổ trang mẫu:** {ps.get('paper', 'A4')} {ps.get('orientation', 'portrait')} "
            f"(Lề mm: T={margins.get('top')}, B={margins.get('bottom')}, L={margins.get('left')}, R={margins.get('right')}; "
            f"Dự kiến {ps.get('expected_pages', 1)} trang)"
        )

    lines.extend(
        [
            "",
            "## 2. Văn phong chung & Quy tắc toàn cục",
            f"- **Văn phong:** {form.get('global_writing_tone', 'Chưa khai báo')}",
        ]
    )
    for instr in form.get("special_instructions", []):
        lines.append(f"- **Yêu cầu đặc biệt:** {instr}")

    lines.extend(
        [
            "",
            "## 3. Quy tắc từng Placeholder",
            "",
            "| Key | Nhãn | Kiểu | Bắt buộc | Định dạng mẫu | Ngữ cảnh trích xuất | Văn phong & Yêu cầu đặc biệt |",
            "| :--- | :--- | :--- | :---: | :--- | :--- | :--- |",
        ]
    )

    for ph in rules.get("placeholders", []):
        c = ph.get("constraints", {})
        ai = ph.get("ai_rules", {})
        fmt_s = _fmt_summary(ph.get("formatting", {}))
        req = "Có" if c.get("required") else "Không"
        tone_special = " / ".join(
            x for x in [ai.get("writing_tone"), ai.get("special_requirements")] if x
        ) or "—"
        lines.append(
            f"| `{ph.get('key')}` | {ph.get('label', '')} | `{ph.get('type', 'string')}` | {req} | "
            f"{fmt_s} | {ai.get('extraction_context', '—')} | {tone_special} |"
        )

    tables = rules.get("tables", [])
    if tables:
        lines.extend(["", "## 4. Quy tắc Bảng dữ liệu", ""])
        for tbl in tables:
            loc = tbl.get("locator", {})
            ai = tbl.get("ai_rules", {})
            lines.append(f"### Bảng `{tbl.get('key')}` — {tbl.get('label', '')}")
            lines.append(f"- **Chính sách tràn dòng (`overflow_policy`):** `{tbl.get('overflow_policy', 'clone_rows')}` (dòng mẫu sẵn có: {loc.get('template_row_count', '?')})")
            if ai.get("extraction_context"):
                lines.append(f"- **Ngữ cảnh trích xuất:** {ai['extraction_context']}")
            if ai.get("special_requirements"):
                lines.append(f"- **Yêu cầu đặc biệt:** {ai['special_requirements']}")
            lines.append("")
            lines.append("| Cột | Key | Kiểu | Định dạng | Văn phong / Công thức |")
            lines.append("| :---: | :--- | :--- | :--- | :--- |")
            for col in tbl.get("columns", []):
                col_ai = col.get("ai_rules", {})
                col_fmt = _fmt_summary(col.get("formatting", {}))
                col_note = col_ai.get("writing_tone") or col_ai.get("special_requirements") or "—"
                lines.append(f"| {col.get('col_index')} | `{col.get('key')}` ({col.get('header', '')}) | `{col.get('type', 'string')}` | {col_fmt} | {col_note} |")
            lines.append("")

    lines.extend(
        [
            "## 5. Lệnh điền & Kiểm định chuẩn",
            "```powershell",
            f"python scripts/fill_form.py --form {form.get('form_code')} --data payload.json --out output.{form.get('format', 'docx')}",
            f"python scripts/verify_form.py --form {form.get('form_code')} --file output.{form.get('format', 'docx')}",
            "```",
            "",
        ]
    )
    return "\n".join(lines)


def write_guide_for_form(form_dir: Path | str) -> Path:
    """Read rules.json inside form_dir and write GUIDE.md."""
    fp = Path(form_dir).resolve()
    rules = load_json(fp / "rules.json")
    guide_path = fp / "GUIDE.md"
    guide_path.write_text(render_guide_markdown(rules), encoding="utf-8")
    return guide_path


def rebuild_catalog(registry_root: Path | str) -> Path:
    """Scan forms/*/*/rules.json and regenerate root catalog.json."""
    root = Path(registry_root).resolve()
    forms_dir = root / "forms"
    entries: list[dict[str, Any]] = []
    if forms_dir.is_dir():
        for rules_path in sorted(forms_dir.glob("*/*/rules.json")):
            rules = load_json(rules_path)
            form = rules.get("form", {})
            rel_dir = rules_path.parent.relative_to(root).as_posix()
            entries.append(
                {
                    "form_code": form.get("form_code"),
                    "title": form.get("title"),
                    "category": form.get("category"),
                    "department": form.get("department", ""),
                    "format": form.get("format"),
                    "status": form.get("status", "draft"),
                    "version": form.get("version", "1.0.0"),
                    "aliases": form.get("aliases", []),
                    "path": rel_dir,
                    "placeholder_count": len(rules.get("placeholders", [])),
                    "table_count": len(rules.get("tables", [])),
                }
            )
    catalog = {
        "$schema": "enterprise-form-catalog/v1.0",
        "total_forms": len(entries),
        "forms": entries,
    }
    out_path = root / "catalog.json"
    save_json(out_path, catalog)
    return out_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Render GUIDE.md from rules.json and optionally rebuild catalog.json.")
    parser.add_argument("--form-dir", help="Form directory containing rules.json")
    parser.add_argument("--registry", help="Registry root to rebuild catalog.json")
    args = parser.parse_args()

    if args.form_dir:
        gp = write_guide_for_form(args.form_dir)
        print(f"[OK] Rendered {gp}")
    if args.registry or not args.form_dir:
        reg = resolve_registry_path(args.registry)
        cp = rebuild_catalog(reg)
        print(f"[OK] Rebuilt catalog {cp}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

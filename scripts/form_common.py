"""Shared utilities for Enterprise Form Governor & Consumer Engine."""

from __future__ import annotations

import hashlib
import json
import os
import re
from pathlib import Path
from typing import Any

from lxml import etree

# XML Namespaces used across OOXML WordprocessingML / DrawingML / VML
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"

NSMAP = {
    "w": W_NS,
    "mc": MC_NS,
    "wps": WPS_NS,
    "wp": WP_NS,
    "a": A_NS,
    "v": V_NS,
}

DEFAULT_CONFIG_DIR = Path.home() / ".enterprise-forms"
DEFAULT_CONFIG_PATH = DEFAULT_CONFIG_DIR / "config.json"
DEFAULT_REGISTRY_PATH = Path(r"D:\Enterprise-Forms-Registry")

DOT_LEADER_RE = re.compile(r"[…\.]{3,}|_{3,}")
CELL_REF_RE = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")
RANGE_REF_RE = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+):(\$?)([A-Z]{1,3})(\$?)(\d+)")


def w_tag(local_name: str) -> str:
    """Return Clark-notation tag for WordprocessingML namespace."""
    return f"{{{W_NS}}}{local_name}"


def load_json(path: Path | str) -> Any:
    """Load UTF-8 JSON file (tolerating Windows UTF-8 BOM)."""
    with open(path, "r", encoding="utf-8-sig") as fh:
        return json.load(fh)


def save_json(path: Path | str, data: Any) -> None:
    """Save JSON file with UTF-8 encoding and clean formatting."""
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with open(target, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
        fh.write("\n")


def file_sha256(path: Path | str) -> str:
    """Compute SHA-256 hex digest of a file."""
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def load_global_config() -> dict[str, Any]:
    """Load global configuration or return sensible defaults."""
    if DEFAULT_CONFIG_PATH.exists():
        try:
            cfg = load_json(DEFAULT_CONFIG_PATH)
            if isinstance(cfg, dict):
                return cfg
        except Exception:
            pass
    return {
        "registry_path": str(DEFAULT_REGISTRY_PATH),
        "github_remote": "",
        "default_branch": "main",
        "auto_pull_on_session_start": True,
        "auto_push_on_approve": True,
    }


def save_global_config(cfg: dict[str, Any]) -> None:
    """Persist global configuration."""
    save_json(DEFAULT_CONFIG_PATH, cfg)


def resolve_registry_path(explicit_path: str | Path | None = None) -> Path:
    """Resolve the active Form Registry path from explicit arg, env, cwd, or config."""
    if explicit_path:
        return Path(explicit_path).resolve()
    env_path = os.environ.get("ENTERPRISE_FORMS_REGISTRY")
    if env_path:
        return Path(env_path).resolve()
    cwd = Path.cwd()
    for candidate in [cwd, *cwd.parents]:
        if (candidate / "catalog.json").exists() and (candidate / "forms").is_dir():
            return candidate
    cfg = load_global_config()
    return Path(cfg.get("registry_path") or DEFAULT_REGISTRY_PATH).resolve()


def slugify_vi(text: str, keep_upper: bool = False) -> str:
    """Convert Vietnamese text into an ASCII kebab/snake identifier."""
    replacements = {
        "à": "a", "á": "a", "ạ": "a", "ả": "a", "ã": "a",
        "â": "a", "ầ": "a", "ấ": "a", "ậ": "a", "ẩ": "a", "ẫ": "a",
        "ă": "a", "ằ": "a", "ắ": "a", "ặ": "a", "ẳ": "a", "ẵ": "a",
        "è": "e", "é": "e", "ẹ": "e", "ẻ": "e", "ẽ": "e",
        "ê": "e", "ề": "e", "ế": "e", "ệ": "e", "ể": "e", "ễ": "e",
        "ì": "i", "í": "i", "ị": "i", "ỉ": "i", "ĩ": "i",
        "ò": "o", "ó": "o", "ọ": "o", "ỏ": "o", "õ": "o",
        "ô": "o", "ồ": "o", "ố": "o", "ộ": "o", "ổ": "o", "ỗ": "o",
        "ơ": "o", "ờ": "o", "ớ": "o", "ợ": "o", "ở": "o", "ỡ": "o",
        "ù": "u", "ú": "u", "ụ": "u", "ủ": "u", "ũ": "u",
        "ư": "u", "ừ": "u", "ứ": "u", "ự": "u", "ử": "u", "ữ": "u",
        "ỳ": "y", "ý": "y", "ỵ": "y", "ỷ": "y", "ỹ": "y",
        "đ": "d",
    }
    out = []
    for ch in text.strip():
        low = ch.lower()
        mapped = replacements.get(low, ch if keep_upper else low)
        if not keep_upper and low in replacements:
            out.append(mapped)
        elif keep_upper and low in replacements:
            out.append(mapped.upper() if ch.isupper() else mapped)
        else:
            out.append(mapped)
    joined = "".join(out)
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", joined).strip("_")
    return cleaned if keep_upper else cleaned.lower()


def iter_active_paragraph_runs(p_el: etree._Element) -> list[etree._Element]:
    """Return top-level <w:r> children of a paragraph (ignores nested textbox runs)."""
    return [child for child in p_el if etree.QName(child).localname == "r"]


def extract_run_text(r_el: etree._Element) -> str:
    """Extract active visible text from a single <w:r>, ignoring <mc:Fallback>."""
    parts: list[str] = []
    for child in r_el:
        local = etree.QName(child).localname
        if local == "t":
            parts.append(child.text or "")
        elif local == "tab":
            parts.append("\t")
        elif local in ("br", "cr"):
            parts.append("\n")
        # Intentionally skip mc:AlternateContent / drawing / pict text so
        # floating textboxes are handled separately as explicit shape controls.
    return "".join(parts)


def extract_paragraph_text_and_spans(
    p_el: etree._Element,
) -> tuple[str, list[dict[str, Any]]]:
    """Flatten a paragraph's top-level runs into logical text + character spans."""
    full_parts: list[str] = []
    spans: list[dict[str, Any]] = []
    cursor = 0
    for r_idx, r_el in enumerate(iter_active_paragraph_runs(p_el)):
        r_text = extract_run_text(r_el)
        start = cursor
        end = cursor + len(r_text)
        spans.append(
            {
                "run_index": r_idx,
                "run_el": r_el,
                "text": r_text,
                "start": start,
                "end": end,
            }
        )
        full_parts.append(r_text)
        cursor = end
    return "".join(full_parts), spans


def read_rpr_formatting(r_el: etree._Element | None, p_el: etree._Element | None = None) -> dict[str, Any]:
    """Extract font/size/bold/italic/underline/color from <w:rPr> (falling back to <w:pPr>/<w:rPr>)."""
    rpr = None
    if r_el is not None:
        rpr = r_el.find(w_tag("rPr"))
    p_rpr = None
    if p_el is not None:
        ppr = p_el.find(w_tag("pPr"))
        if ppr is not None:
            p_rpr = ppr.find(w_tag("rPr"))

    def _pick(tag: str) -> etree._Element | None:
        if rpr is not None:
            el = rpr.find(w_tag(tag))
            if el is not None:
                return el
        if p_rpr is not None:
            return p_rpr.find(w_tag(tag))
        return None

    def _bool_prop(tag: str) -> bool | None:
        el = _pick(tag)
        if el is None:
            return None
        val = el.get(w_tag("val"))
        if val is None:
            return True
        return val.lower() not in ("0", "false", "off")

    font_name = None
    rfonts = _pick("rFonts")
    if rfonts is not None:
        font_name = rfonts.get(w_tag("ascii")) or rfonts.get(w_tag("hAnsi")) or rfonts.get(w_tag("cs"))

    size_pt = None
    sz = _pick("sz")
    if sz is not None and sz.get(w_tag("val")):
        try:
            size_pt = int(sz.get(w_tag("val"))) / 2.0
        except ValueError:
            pass

    underline = False
    u_el = _pick("u")
    if u_el is not None:
        u_val = u_el.get(w_tag("val"), "single")
        underline = u_val.lower() not in ("none", "false", "0")

    color_hex = None
    col = _pick("color")
    if col is not None and col.get(w_tag("val")) and col.get(w_tag("val")).lower() != "auto":
        color_hex = f"#{col.get(w_tag('val')).upper()}"

    return {
        "font_name": font_name,
        "font_size_pt": size_pt,
        "bold": _bool_prop("b"),
        "italic": _bool_prop("i"),
        "underline": underline,
        "color_hex": color_hex,
    }


def read_ppr_formatting(p_el: etree._Element) -> dict[str, Any]:
    """Extract alignment and spacing from <w:pPr>."""
    ppr = p_el.find(w_tag("pPr"))
    if ppr is None:
        return {"alignment": "left", "line_spacing": None, "space_before_pt": None, "space_after_pt": None}

    jc_el = ppr.find(w_tag("jc"))
    jc_map = {"left": "left", "center": "center", "right": "right", "both": "justify", "distribute": "justify"}
    alignment = jc_map.get(jc_el.get(w_tag("val"), "left"), "left") if jc_el is not None else "left"

    spacing = ppr.find(w_tag("spacing"))
    line_spacing = None
    before_pt = None
    after_pt = None
    if spacing is not None:
        if spacing.get(w_tag("line")) and spacing.get(w_tag("lineRule"), "auto") == "auto":
            try:
                line_spacing = round(int(spacing.get(w_tag("line"))) / 240.0, 2)
            except ValueError:
                pass
        if spacing.get(w_tag("before")):
            try:
                before_pt = round(int(spacing.get(w_tag("before"))) / 20.0, 2)
            except ValueError:
                pass
        if spacing.get(w_tag("after")):
            try:
                after_pt = round(int(spacing.get(w_tag("after"))) / 20.0, 2)
            except ValueError:
                pass

    return {
        "alignment": alignment,
        "line_spacing": line_spacing,
        "space_before_pt": before_pt,
        "space_after_pt": after_pt,
    }


def col_letter_to_idx(col: str) -> int:
    """Convert Excel column letters (e.g. 'A', 'AA') to 1-based index."""
    idx = 0
    for ch in col.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def idx_to_col_letter(idx: int) -> str:
    """Convert 1-based column index to Excel column letters."""
    chars = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def _split_formula_strings(formula: str) -> list[tuple[bool, str]]:
    """Split an Excel formula into (is_string_literal, segment) chunks."""
    segments: list[tuple[bool, str]] = []
    cur: list[str] = []
    in_str = False
    i = 0
    while i < len(formula):
        ch = formula[i]
        if ch == '"':
            if in_str and i + 1 < len(formula) and formula[i + 1] == '"':
                cur.append('""')
                i += 2
                continue
            cur.append(ch)
            if in_str:
                segments.append((True, "".join(cur)))
                cur = []
                in_str = False
            else:
                if len(cur) > 1:
                    segments.append((False, "".join(cur[:-1])))
                    cur = ['"']
                in_str = True
        else:
            cur.append(ch)
        i += 1
    if cur:
        segments.append((in_str, "".join(cur)))
    return segments


def shift_formula_references(
    formula: str,
    row_delta: int = 0,
    col_delta: int = 0,
    min_row: int = 1,
) -> str:
    """Shift relative/mixed cell references in an Excel formula outside string literals."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula

    def _replace(match: re.Match[str]) -> str:
        abs_c, col_s, abs_r, row_s = match.groups()
        row_num = int(row_s)
        col_num = col_letter_to_idx(col_s)
        if not abs_r and row_num >= min_row:
            row_num = max(1, row_num + row_delta)
        if not abs_c:
            col_num = max(1, col_num + col_delta)
        return f"{abs_c}{idx_to_col_letter(col_num)}{abs_r}{row_num}"

    out: list[str] = []
    for is_str, seg in _split_formula_strings(formula):
        out.append(seg if is_str else CELL_REF_RE.sub(_replace, seg))
    return "".join(out)


def expand_aggregate_ranges(
    formula: str,
    start_row: int,
    old_end_row: int,
    new_end_row: int,
) -> str:
    """Expand cell ranges ending at old_end_row (e.g. SUM(F10:F14) -> SUM(F10:F18))."""
    if not isinstance(formula, str) or not formula.startswith("=") or new_end_row == old_end_row:
        return formula

    def _replace_range(match: re.Match[str]) -> str:
        ac1, c1, ar1, r1, ac2, c2, ar2, r2 = match.groups()
        r1_i, r2_i = int(r1), int(r2)
        if r1_i == start_row and r2_i == old_end_row:
            r2_i = new_end_row
        return f"{ac1}{c1}{ar1}{r1_i}:{ac2}{c2}{ar2}{r2_i}"

    out: list[str] = []
    for is_str, seg in _split_formula_strings(formula):
        out.append(seg if is_str else RANGE_REF_RE.sub(_replace_range, seg))
    return "".join(out)

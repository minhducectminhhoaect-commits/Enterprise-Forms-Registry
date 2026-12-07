"""Deterministic Word (.docx) XML locator, splicer, table, and textbox engine."""

from __future__ import annotations

import copy
import re
from typing import Any

import docx
from lxml import etree

from form_common import (
    MC_NS,
    V_NS,
    W_NS,
    WP_NS,
    WPS_NS,
    extract_paragraph_text_and_spans,
    iter_active_paragraph_runs,
    read_ppr_formatting,
    read_rpr_formatting,
    w_tag,
)

XML_NS = "http://www.w3.org/XML/1998/namespace"


def _local(el: etree._Element) -> str:
    return etree.QName(el).localname


def get_table_physical_cell(table: Any, row_idx: int, cell_idx: int) -> etree._Element:
    """Return physical <w:tc> element by row and physical tc index (avoids python-docx merge bugs)."""
    tr_lst = table._tbl.tr_lst
    if row_idx < 0 or row_idx >= len(tr_lst):
        raise IndexError(f"Row index {row_idx} out of range (0..{len(tr_lst)-1})")
    tc_lst = tr_lst[row_idx].tc_lst
    if cell_idx < 0 or cell_idx >= len(tc_lst):
        raise IndexError(f"Cell index {cell_idx} out of range (0..{len(tc_lst)-1}) at row {row_idx}")
    return tc_lst[cell_idx]


def resolve_docx_paragraph(doc: docx.Document, locator: dict[str, Any]) -> etree._Element:
    """Resolve any Word paragraph element from a placeholder locator dict."""
    scope = locator.get("scope", "body_paragraph")
    p_idx = int(locator.get("paragraph_index", 0))

    if scope == "body_paragraph":
        if p_idx < 0 or p_idx >= len(doc.paragraphs):
            raise IndexError(f"Body paragraph_index {p_idx} out of range")
        return doc.paragraphs[p_idx]._p

    if scope == "table_cell":
        t_idx = int(locator["table_index"])
        r_idx = int(locator["row_index"])
        c_idx = int(locator["cell_index"])
        if t_idx < 0 or t_idx >= len(doc.tables):
            raise IndexError(f"Table index {t_idx} out of range")
        tc = get_table_physical_cell(doc.tables[t_idx], r_idx, c_idx)
        p_els = [child for child in tc if _local(child) == "p"]
        if p_idx < 0 or p_idx >= len(p_els):
            raise IndexError(f"Table ({t_idx},{r_idx},{c_idx}) paragraph_index {p_idx} out of range")
        return p_els[p_idx]

    if scope in ("header_paragraph", "footer_paragraph", "header_table_cell", "footer_table_cell"):
        sec_idx = int(locator.get("section_index", 0))
        sec = doc.sections[sec_idx]
        container = sec.header if scope.startswith("header") else sec.footer
        if scope.endswith("paragraph"):
            return container.paragraphs[p_idx]._p
        t_idx = int(locator["table_index"])
        r_idx = int(locator["row_index"])
        c_idx = int(locator["cell_index"])
        tc = get_table_physical_cell(container.tables[t_idx], r_idx, c_idx)
        p_els = [child for child in tc if _local(child) == "p"]
        return p_els[p_idx]

    raise ValueError(f"Unsupported docx locator scope: {scope!r}")


def find_docx_span(
    p_el: etree._Element,
    locator: dict[str, Any],
) -> tuple[str, list[dict[str, Any]], int, int]:
    """Locate exact [start, end) character span inside a paragraph using anchors/regex."""
    full_text, spans = extract_paragraph_text_and_spans(p_el)
    mode = locator.get("match_mode", "anchor_regex")

    if mode == "whole_paragraph":
        return full_text, spans, 0, len(full_text)

    anchor_before = locator.get("anchor_before") or ""
    anchor_after = locator.get("anchor_after") or ""
    regex_pat = locator.get("placeholder_regex") or r"[…\.]{2,}|_{2,}"
    occurrence = int(locator.get("occurrence_index", 0))

    flags = re.DOTALL
    if anchor_before or anchor_after:
        pattern = re.escape(anchor_before) + f"({regex_pat})" + re.escape(anchor_after)
    else:
        pattern = f"({regex_pat})"

    matches = list(re.finditer(pattern, full_text, flags))
    if not matches and (anchor_before or anchor_after):
        # Fallback: tolerate minor whitespace variation around anchors
        b_pat = r"\s*".join(re.escape(tok) for tok in anchor_before.split()) if anchor_before else ""
        a_pat = r"\s*".join(re.escape(tok) for tok in anchor_after.split()) if anchor_after else ""
        relaxed = f"{b_pat}\\s*({regex_pat})\\s*{a_pat}"
        matches = list(re.finditer(relaxed, full_text, flags))

    if not matches:
        raise ValueError(
            f"Placeholder pattern not found in paragraph {full_text!r} "
            f"(before={anchor_before!r}, regex={regex_pat!r}, after={anchor_after!r})"
        )
    if occurrence >= len(matches):
        raise ValueError(f"Occurrence {occurrence} not found (only {len(matches)} matches) in {full_text!r}")

    m = matches[occurrence]
    return full_text, spans, m.start(1), m.end(1)


def _apply_formatting_to_rpr(rpr: etree._Element, fmt: dict[str, Any] | None) -> None:
    """Apply explicit formatting overrides onto a cloned <w:rPr> element."""
    if not fmt:
        return

    def _set_or_remove_bool(tag: str, val: bool | None) -> None:
        if val is None:
            return
        existing = rpr.find(w_tag(tag))
        if val:
            if existing is None:
                etree.SubElement(rpr, w_tag(tag))
            elif w_tag("val") in existing.attrib:
                del existing.attrib[w_tag("val")]
        else:
            if existing is not None:
                existing.set(w_tag("val"), "0")

    if fmt.get("font_name"):
        rfonts = rpr.find(w_tag("rFonts"))
        if rfonts is None:
            rfonts = etree.Element(w_tag("rFonts"))
            rpr.insert(0, rfonts)
        fn = fmt["font_name"]
        rfonts.set(w_tag("ascii"), fn)
        rfonts.set(w_tag("hAnsi"), fn)
        rfonts.set(w_tag("cs"), fn)

    if fmt.get("font_size_pt"):
        half_pts = str(int(round(float(fmt["font_size_pt"]) * 2)))
        for tag in ("sz", "szCs"):
            el = rpr.find(w_tag(tag))
            if el is None:
                el = etree.SubElement(rpr, w_tag(tag))
            el.set(w_tag("val"), half_pts)

    _set_or_remove_bool("b", fmt.get("bold"))
    _set_or_remove_bool("i", fmt.get("italic"))

    if fmt.get("underline") is not None:
        u_el = rpr.find(w_tag("u"))
        if fmt["underline"]:
            if u_el is None:
                u_el = etree.SubElement(rpr, w_tag("u"))
            u_el.set(w_tag("val"), "single")
        elif u_el is not None:
            u_el.set(w_tag("val"), "none")

    if fmt.get("color_hex"):
        col = rpr.find(w_tag("color"))
        if col is None:
            col = etree.SubElement(rpr, w_tag("color"))
        col.set(w_tag("val"), fmt["color_hex"].lstrip("#").upper())


def _build_text_run(text: str, template_rpr: etree._Element | None) -> etree._Element:
    """Create a new <w:r> element preserving template <w:rPr> and handling newlines/spaces."""
    r = etree.Element(w_tag("r"))
    if template_rpr is not None:
        r.append(copy.deepcopy(template_rpr))
    lines = text.split("\n")
    for idx, part in enumerate(lines):
        if idx > 0:
            etree.SubElement(r, w_tag("br"))
        t = etree.SubElement(r, w_tag("t"))
        if part.startswith(" ") or part.endswith(" ") or "  " in part:
            t.set(f"{{{XML_NS}}}space", "preserve")
        t.text = part
    return r


def _apply_ppr_alignment(p_el: etree._Element, alignment: str | None) -> None:
    if not alignment:
        return
    jc_rev = {"left": "left", "center": "center", "right": "right", "justify": "both"}
    val = jc_rev.get(alignment.lower())
    if not val:
        return
    ppr = p_el.find(w_tag("pPr"))
    if ppr is None:
        ppr = etree.Element(w_tag("pPr"))
        p_el.insert(0, ppr)
    jc = ppr.find(w_tag("jc"))
    if jc is None:
        jc = etree.SubElement(ppr, w_tag("jc"))
    jc.set(w_tag("val"), val)


def splice_paragraph_span(
    p_el: etree._Element,
    start_char: int,
    end_char: int,
    replacement: str,
    formatting: dict[str, Any] | None = None,
) -> None:
    """Replace character span [start_char, end_char) inside p_el preserving XML styles & drawings."""
    _, spans = extract_paragraph_text_and_spans(p_el)

    # Determine template rPr from the first run intersecting [start_char, end_char)
    base_rpr: etree._Element | None = None
    for sp in spans:
        if sp["end"] > start_char and sp["start"] < end_char:
            rpr = sp["run_el"].find(w_tag("rPr"))
            if rpr is not None:
                base_rpr = copy.deepcopy(rpr)
                break
    if base_rpr is None:
        ppr = p_el.find(w_tag("pPr"))
        if ppr is not None and ppr.find(w_tag("rPr")) is not None:
            base_rpr = copy.deepcopy(ppr.find(w_tag("rPr")))
        elif spans:
            rpr = spans[0]["run_el"].find(w_tag("rPr"))
            if rpr is not None:
                base_rpr = copy.deepcopy(rpr)
    if base_rpr is None:
        base_rpr = etree.Element(w_tag("rPr"))

    # Apply explicit overrides only when preserve_template_run_style is False or explicit overrides exist
    preserve = True if not formatting else formatting.get("preserve_template_run_style", True)
    if formatting and (not preserve or any(formatting.get(k) is not None for k in ("font_name", "font_size_pt", "bold", "italic", "underline", "color_hex"))):
        _apply_formatting_to_rpr(base_rpr, formatting)

    if formatting and formatting.get("alignment") and not preserve:
        _apply_ppr_alignment(p_el, formatting["alignment"])

    if not spans:
        p_el.append(_build_text_run(replacement, base_rpr))
        return

    # Walk intersecting runs in reverse document order so XML insertion indices stay exact
    inserted_replacement = False
    for sp in spans:
        r_el = sp["run_el"]
        r_start, r_end, r_text = sp["start"], sp["end"], sp["text"]
        if r_end <= start_char or r_start >= end_char:
            continue

        # Check if run carries non-text drawing/shape payload that must never be dropped
        has_media = any(_local(ch) in ("drawing", "AlternateContent", "pict") for ch in r_el)
        if has_media:
            continue

        orig_rpr = r_el.find(w_tag("rPr"))
        idx_in_p = list(p_el).index(r_el)

        prefix_len = max(0, start_char - r_start)
        suffix_start = max(0, end_char - r_start)
        prefix = r_text[:prefix_len]
        suffix = r_text[suffix_start:] if suffix_start < len(r_text) else ""

        new_nodes: list[etree._Element] = []
        if prefix:
            new_nodes.append(_build_text_run(prefix, orig_rpr))
        if not inserted_replacement:
            if replacement:
                new_nodes.append(_build_text_run(replacement, base_rpr))
            inserted_replacement = True
        if suffix:
            new_nodes.append(_build_text_run(suffix, orig_rpr))

        p_el.remove(r_el)
        for offset, node in enumerate(new_nodes):
            p_el.insert(idx_in_p + offset, node)

    if not inserted_replacement and replacement:
        p_el.append(_build_text_run(replacement, base_rpr))


def list_docx_textboxes(doc: docx.Document) -> list[dict[str, Any]]:
    """Inspect DrawingML TextBoxes across document body paragraphs."""
    boxes: list[dict[str, Any]] = []
    for p_idx, p in enumerate(doc.paragraphs):
        for r_idx, r_el in enumerate(iter_active_paragraph_runs(p._p)):
            for ac in r_el.iter():
                if _local(ac) != "AlternateContent":
                    continue
                doc_pr = None
                pos_h = None
                pos_v = None
                tx_text = ""
                for sub in ac.iter():
                    ln = _local(sub)
                    if ln == "docPr" and doc_pr is None:
                        doc_pr = sub.get("name") or sub.get("id")
                    elif ln == "posOffset" and sub.getparent() is not None:
                        parent_ln = _local(sub.getparent())
                        if parent_ln == "positionH" and pos_h is None:
                            try:
                                pos_h = int(sub.text or "0")
                            except ValueError:
                                pass
                        elif parent_ln == "positionV" and pos_v is None:
                            try:
                                pos_v = int(sub.text or "0")
                            except ValueError:
                                pass
                    elif ln == "txbxContent" and not tx_text:
                        tx_text = "".join(
                            t.text or "" for t in sub.iter() if _local(t) == "t"
                        ).strip()
                if doc_pr:
                    boxes.append(
                        {
                            "paragraph_index": p_idx,
                            "run_index": r_idx,
                            "shape_name": doc_pr,
                            "pos_h_emu": pos_h,
                            "pos_v_emu": pos_v,
                            "text": tx_text,
                        }
                    )
    return boxes


def set_docx_textbox_value(
    doc: docx.Document,
    shape_name: str,
    value: str,
    formatting: dict[str, Any] | None = None,
) -> bool:
    """Set text inside both DrawingML (<wps:txbx>) and VML (<v:textbox>) copies of a shape."""
    found = False
    for p in doc.paragraphs:
        for ac in p._p.iter():
            if _local(ac) != "AlternateContent":
                continue
            matched = False
            for el in ac.iter():
                if (_local(el) == "docPr" and el.get("name") == shape_name) or (
                    _local(el) == "shape" and el.get("id") == shape_name
                ):
                    matched = True
                    break
            if not matched:
                continue
            found = True
            for txbx in ac.iter():
                if _local(txbx) != "txbxContent":
                    continue
                p_list = [ch for ch in txbx if _local(ch) == "p"]
                if not p_list:
                    target_p = etree.SubElement(txbx, w_tag("p"))
                else:
                    target_p = p_list[0]
                    for extra in p_list[1:]:
                        txbx.remove(extra)
                # Remove existing runs in textbox paragraph while keeping pPr
                for ch in list(target_p):
                    if _local(ch) != "pPr":
                        target_p.remove(ch)
                _apply_ppr_alignment(target_p, (formatting or {}).get("alignment") or "center")
                rpr = etree.Element(w_tag("rPr"))
                _apply_formatting_to_rpr(
                    rpr,
                    formatting or {"font_name": "Arial", "font_size_pt": 11.0, "bold": True},
                )
                if value:
                    target_p.append(_build_text_run(value, rpr))
    return found


def set_cell_paragraph_text(
    tc_el: etree._Element,
    text: str,
    formatting: dict[str, Any] | None = None,
) -> None:
    """Write text into a table cell's primary paragraph preserving existing style."""
    p_els = [ch for ch in tc_el if _local(ch) == "p"]
    if not p_els:
        p_el = etree.SubElement(tc_el, w_tag("p"))
    else:
        p_el = p_els[0]
        for extra in p_els[1:]:
            tc_el.remove(extra)

    # Capture existing rPr from first run or pPr/rPr
    base_rpr = None
    existing_runs = iter_active_paragraph_runs(p_el)
    if existing_runs:
        rpr = existing_runs[0].find(w_tag("rPr"))
        if rpr is not None:
            base_rpr = copy.deepcopy(rpr)
    if base_rpr is None:
        ppr = p_el.find(w_tag("pPr"))
        if ppr is not None and ppr.find(w_tag("rPr")) is not None:
            base_rpr = copy.deepcopy(ppr.find(w_tag("rPr")))
    if base_rpr is None:
        base_rpr = etree.Element(w_tag("rPr"))

    if formatting:
        _apply_formatting_to_rpr(base_rpr, formatting)
        if formatting.get("alignment"):
            _apply_ppr_alignment(p_el, formatting["alignment"])

    for ch in list(p_el):
        if _local(ch) != "pPr":
            p_el.remove(ch)
    if text != "":
        p_el.append(_build_text_run(text, base_rpr))


def clone_docx_table_row(tbl_el: etree._Element, template_row_idx: int, insert_after_idx: int) -> etree._Element:
    """Deep-clone a Word table row XML preserving borders/widths/shading and clear text."""
    tr_lst = tbl_el.tr_lst
    src_tr = tr_lst[template_row_idx]
    new_tr = copy.deepcopy(src_tr)
    for tc in new_tr.tc_lst:
        p_els = [ch for ch in tc if _local(ch) == "p"]
        for p_el in p_els[1:]:
            tc.remove(p_el)
        if p_els:
            for ch in list(p_els[0]):
                if _local(ch) != "pPr":
                    p_els[0].remove(ch)
    anchor_tr = tbl_el.tr_lst[insert_after_idx]
    anchor_tr.addnext(new_tr)
    return new_tr


def read_docx_cell_formatting(tc_el: etree._Element) -> dict[str, Any]:
    """Read dominant formatting of a Word table cell."""
    p_els = [ch for ch in tc_el if _local(ch) == "p"]
    if not p_els:
        return {"font_name": None, "font_size_pt": None, "bold": None, "italic": None, "underline": False, "color_hex": None, "alignment": "left"}
    p_el = p_els[0]
    runs = iter_active_paragraph_runs(p_el)
    r_el = runs[0] if runs else None
    fmt = read_rpr_formatting(r_el, p_el)
    fmt.update(read_ppr_formatting(p_el))
    return fmt

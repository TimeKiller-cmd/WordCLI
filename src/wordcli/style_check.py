"""Profile-driven Word (.docx) typography and structure checker."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from .ir import WordCLIError, _protection, load_ir
from .patch_ooxml import _advance_field, _atomic_save

PROFILES_DIR = Path(__file__).resolve().parents[2] / "profiles"


def list_profiles() -> list[dict[str, str]]:
    """List available built-in formatting profiles."""
    items: list[dict[str, str]] = []
    if not PROFILES_DIR.is_dir():
        return items
    for path in sorted(PROFILES_DIR.glob("*.json")):
        data = json.loads(path.read_text(encoding="utf-8"))
        items.append({
            "name": data.get("name", path.stem),
            "title": data.get("title", ""),
            "path": str(path),
        })
    return items


def load_profile(profile: str) -> dict[str, Any]:
    """Load a named built-in profile ('daily', 'thesis') or a JSON file path."""
    candidate = Path(profile)
    if candidate.is_file():
        return json.loads(candidate.read_text(encoding="utf-8"))
    builtin = PROFILES_DIR / f"{profile.strip().lower()}.json"
    if builtin.is_file():
        return json.loads(builtin.read_text(encoding="utf-8"))
    available = ", ".join(item["name"] for item in list_profiles())
    raise WordCLIError(f"Unknown style profile: {profile!r} (available: {available})")


def _style_rpr(doc: Document, name: str):
    try:
        style = doc.styles[name]
    except KeyError:
        return None, None
    el = style._element
    return el.find(qn("w:rPr")), el.find(qn("w:pPr"))


def _apply_style_font(style, spec: dict[str, Any], size_key: str) -> None:
    fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
    for attribute in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        fonts.attrib.pop(qn(f"w:{attribute}"), None)
    fonts.set(qn("w:eastAsia"), spec["east_asia_font"])
    fonts.set(qn("w:ascii"), spec["ascii_font"])
    fonts.set(qn("w:hAnsi"), spec["ascii_font"])
    style.font.size = Pt(float(spec[size_key]))


def _clean_body_fonts(doc: Document) -> int:
    cleaned = 0
    fields: list[str] = []
    paragraph_tag, run_tag, field_tag = (qn(name) for name in ("w:p", "w:r", "w:fldChar"))
    props_tag, fonts_tag = qn("w:rPr"), qn("w:rFonts")
    drawing_tags = {qn(name) for name in ("w:drawing", "w:pict", "w:object")}
    for block in doc.element.body:
        if block.tag == paragraph_tag and not fields:
            flags = _protection(block)
            if not (flags.has_field or flags.has_zotero or flags.has_math
                    or flags.has_hyperlink or flags.has_tracked_changes):
                for run in block.iterchildren(run_tag):
                    props = run.find(props_tag)
                    if props is None or any(child.tag in drawing_tags for child in run.iterdescendants()):
                        continue
                    fonts = props.find(fonts_tag)
                    if fonts is not None:
                        props.remove(fonts)
                        cleaned += 1
        for marker in block.iter(field_tag):
            _advance_field(marker, fields)
    return cleaned


def apply_style_profile(
    docx_path: str | Path,
    profile_name: str = "daily",
    *,
    out_path: str | Path | None = None,
    overwrite: bool = False,
) -> dict[str, object]:
    """Apply a formatting profile offline, preserving protected paragraph content."""
    import shutil
    from .ir import WordCLIError

    source = Path(docx_path).resolve()
    if not source.is_file():
        raise FileNotFoundError(source)
    target = Path(out_path).resolve() if out_path is not None else source
    if target != source:
        if target.exists() and not overwrite:
            raise WordCLIError(f"Output file already exists: {target} (pass --overwrite to replace)")
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, target)

    path = target
    profile = load_profile(profile_name)
    doc = Document(str(path))

    page = profile["page"]
    for section in doc.sections:
        section.page_width = Cm(float(page["width_cm"]))
        section.page_height = Cm(float(page["height_cm"]))
        for side in ("top", "bottom", "left", "right"):
            setattr(section, f"{side}_margin", Cm(float(page[f"margin_{side}_cm"])))

    normal = doc.styles["Normal"]
    _apply_style_font(normal, profile["body"], "size_pt")
    normal.paragraph_format.line_spacing = 1.5
    indent = normal.element.get_or_add_pPr().get_or_add_ind()
    for attribute in ("firstLine", "hanging", "hangingChars"):
        indent.attrib.pop(qn(f"w:{attribute}"), None)
    indent.set(qn("w:firstLineChars"), "200")

    for level in range(1, 4):
        name = f"Heading {level}"
        if name not in doc.styles:
            continue
        heading = doc.styles[name]
        _apply_style_font(heading, profile["headings"], f"h{level}_size_pt")
        heading.font.bold = True
        heading.font.color.rgb = RGBColor(0, 0, 0)
        heading.paragraph_format.first_line_indent = Pt(0)
        indent = heading.element.get_or_add_pPr().get_or_add_ind()
        indent.attrib.pop(qn("w:hangingChars"), None)
        indent.set(qn("w:firstLineChars"), "0")
        heading.paragraph_format.keep_with_next = True
        if level == 1 and profile["name"] == "thesis":
            heading.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

    cleaned_runs = _clean_body_fonts(doc)
    _atomic_save(doc, path)
    return {
        "ok": True,
        "mode": "ooxml",
        "profile": profile["name"],
        "output": str(path),
        "cleaned_runs": cleaned_runs,
        "audit": check_style(path, profile_name=profile_name),
    }


def _font_matches(actual: str | None, expected: str) -> bool:
    if not actual:
        return False
    a = actual.strip().lower()
    e = expected.strip().lower()
    aliases = {
        "宋体": {"宋体", "simsun"},
        "黑体": {"黑体", "simhei"},
        "times new roman": {"times new roman"},
    }
    return a == e or a in aliases.get(e, {e})


def check_style(docx_path: str | Path, profile_name: str = "daily") -> dict[str, Any]:
    """Audit a DOCX file against a formatting profile (page, Normal fonts/size, headings, images)."""
    path = Path(docx_path)
    if not path.is_file():
        raise FileNotFoundError(path)
    profile = load_profile(profile_name)
    doc = Document(str(path))
    ir = load_ir(path, use_cache=False)

    issues: list[dict[str, Any]] = []

    def add_issue(severity: str, category: str, message: str, *, anchor: str | None = None) -> None:
        item: dict[str, Any] = {"severity": severity, "category": category, "message": message}
        if anchor:
            item["anchor"] = anchor
        issues.append(item)

    # 1. Page size & margins
    page_spec = profile.get("page", {})
    if doc.sections and page_spec:
        sec = doc.sections[0]
        tol = float(page_spec.get("tolerance_cm", 0.4))
        w_cm, h_cm = round(sec.page_width.cm, 2), round(sec.page_height.cm, 2)
        exp_w, exp_h = float(page_spec.get("width_cm", 21.0)), float(page_spec.get("height_cm", 29.7))
        if abs(w_cm - exp_w) > tol or abs(h_cm - exp_h) > tol:
            add_issue("error", "page", f"Page size is {w_cm}x{h_cm} cm, expected {exp_w}x{exp_h} cm ({page_spec.get('size', 'A4')}).")

    # 2. Normal style font family & size
    body_spec = profile.get("body", {})
    rpr, ppr = _style_rpr(doc, "Normal")
    if rpr is not None and body_spec:
        rf = rpr.find(qn("w:rFonts"))
        east_asia = rf.get(qn("w:eastAsia")) if rf is not None else None
        ascii_f = rf.get(qn("w:ascii")) if rf is not None else None
        exp_ea = body_spec.get("east_asia_font")
        exp_asc = body_spec.get("ascii_font")
        if exp_ea and not _font_matches(east_asia, exp_ea):
            add_issue("warning", "font", f"Normal eastAsia font is {east_asia!r}, expected {exp_ea!r}.")
        if exp_asc and not _font_matches(ascii_f, exp_asc):
            add_issue("warning", "font", f"Normal ascii font is {ascii_f!r}, expected {exp_asc!r}.")
        sz = rpr.find(qn("w:sz"))
        sz_pt = int(sz.get(qn("w:val"))) / 2.0 if (sz is not None and sz.get(qn("w:val"))) else None
        exp_sz = body_spec.get("size_pt")
        if exp_sz is not None and sz_pt is not None and abs(sz_pt - float(exp_sz)) > 0.25:
            add_issue("warning", "font_size", f"Normal font size is {sz_pt} pt, expected {exp_sz} pt.")

    # 3. Empty headings check (catches phantom auto-numbering like empty 2.2.1)
    if profile.get("headings", {}).get("no_empty_headings", True):
        for node in ir.paragraphs:
            if node.heading_level is not None and not node.text.strip():
                add_issue("error", "heading", f"Empty Heading {node.heading_level} detected (causes phantom numbering).", anchor=node.anchor_id)

    # 4. Image paragraphs: centered & zero first-line indent
    fig_spec = profile.get("figures", {})
    if fig_spec.get("zero_first_line_indent", True):
        for img in ir.images:
            para_node = next((p for p in ir.paragraphs if p.anchor_id == img.paragraph_anchor), None)
            if para_node is None:
                continue
            p_el = doc.paragraphs[para_node.index - 1]._p
            ind = p_el.find(qn("w:pPr") + "/" + qn("w:ind"))
            if ind is not None:
                fl = ind.get(qn("w:firstLine"))
                flc = ind.get(qn("w:firstLineChars"))
                if (fl and fl != "0") or (flc and flc != "0"):
                    add_issue("warning", "figure", f"Image {img.image_id} paragraph has non-zero first-line indent (shifts image off-center).", anchor=img.paragraph_anchor)

    errors = sum(1 for x in issues if x["severity"] == "error")
    warnings = sum(1 for x in issues if x["severity"] == "warning")
    return {
        "ok": errors == 0,
        "profile": profile.get("name", profile_name),
        "profile_title": profile.get("title", ""),
        "errors": errors,
        "warnings": warnings,
        "issues": issues,
    }

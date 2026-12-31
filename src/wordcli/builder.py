"""Build profile-formatted DOCX documents from a Markdown subset."""

from __future__ import annotations

import re
from pathlib import Path
from uuid import uuid4

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from .patch_ooxml import _atomic_save
from .style_check import load_profile

_HEADING = re.compile(r"(#{1,3})[ \t]+(\S.*)")
_IMAGE = re.compile(r"!\[([^\]]*)\]\((<[^>]+>|.+)\)")
_LIST = re.compile(r"([-*]|[0-9]+\.)[ \t]+(\S.*)")
_FENCE = re.compile(r"(`{3,})[^`]*")
_INLINE = re.compile(r"`([^`]+)`|\*\*([^*]+)\*\*|\*([^*]+)\*")


def _element(parent, name, **attrs):
    child = OxmlElement(f"w:{name}")
    for key, value in attrs.items():
        child.set(qn(f"w:{key}"), str(value))
    parent.append(child)
    return child


def _font(owner, east_asia, ascii_font, size):
    owner.font.name = ascii_font
    owner.font.size = Pt(size)
    fonts = owner._element.get_or_add_rPr().rFonts
    for theme in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme"):
        fonts.attrib.pop(qn(f"w:{theme}"), None)
    fonts.set(qn("w:eastAsia"), east_asia)


def _indent(owner, chars):
    ind = owner._element.get_or_add_pPr().get_or_add_ind()
    for attr in ("hanging", "hangingChars"):
        ind.attrib.pop(qn(f"w:{attr}"), None)
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:firstLineChars"), str(chars))


def _configure(doc, data, preserve):
    page = data["page"]
    for section in doc.sections:
        for attr, value in (("page_width", page.get("width_cm", 21.0)),
                            ("page_height", page.get("height_cm", 29.7))):
            if not preserve or getattr(section, attr) is None:
                setattr(section, attr, Cm(value))
        for side in ("top", "bottom", "left", "right"):
            attr = f"{side}_margin"
            if not preserve or getattr(section, attr) is None:
                setattr(section, attr, Cm(page[f"margin_{side}_cm"]))

    body = data["body"]
    normal = doc.styles["Normal"]
    if not preserve or normal._element.rPr is None:
        _font(normal, body["east_asia_font"], body["ascii_font"], body["size_pt"])
    if not preserve or normal.paragraph_format.line_spacing is None:
        normal.paragraph_format.line_spacing = 1.5
    ind = normal._element.get_or_add_pPr().find(qn("w:ind"))
    if not preserve or ind is None:
        _indent(normal, body.get("first_line_chars", 200))

    headings = data["headings"]
    for level in (1, 2, 3):
        name = f"Heading {level}"
        if name in doc.styles:
            if preserve:
                continue
            style = doc.styles[name]
        else:
            style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            style.base_style = normal
            _element(style._element.get_or_add_pPr(), "outlineLvl", val=level - 1)
        _font(style, headings["east_asia_font"], headings["ascii_font"],
              headings[f"h{level}_size_pt"])
        style.font.bold = True
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.paragraph_format.alignment = (
            WD_ALIGN_PARAGRAPH.CENTER if level == 1 and data["name"] == "thesis"
            else WD_ALIGN_PARAGRAPH.LEFT
        )
        _indent(style, 0)


def _runs(paragraph, text):
    start = 0
    for match in _INLINE.finditer(text):
        if match.start() > start:
            yield paragraph.add_run(text[start:match.start()]), False
        run = paragraph.add_run(match.group(match.lastindex))
        if match.lastindex == 2:
            run.bold = True
        elif match.lastindex == 3:
            run.italic = True
        yield run, match.lastindex == 1
        start = match.end()
    if start < len(text):
        yield paragraph.add_run(text[start:]), False


def _inline(paragraph, text):
    for run, is_code in _runs(paragraph, text):
        if is_code:
            run.font.name = "Consolas"


def _cells(line):
    if not line.startswith("|"):
        return []
    content = line[1:]
    if content.endswith("|") and not content.endswith(r"\|"):
        content = content[:-1]
    return [cell.strip().replace(r"\|", "|") for cell in re.split(r"(?<!\\)\|", content)]


def _border(parent, edge, color, size):
    _element(parent, edge, val="single", color=color, sz=size)


def _table(doc, rows, data):
    spec = data["tables"]
    body = data["body"]
    table = doc.add_table(rows=0, cols=len(rows[0]))
    borders = _element(table._tbl.tblPr, "tblBorders")
    three_line = spec["style"] == "three-line"
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if not three_line:
            _border(borders, edge, "BFBFBF", 4)
        elif edge in ("top", "bottom"):
            _border(borders, edge, "000000", 12)
        else:
            _element(borders, edge, val="nil")
    for index, values in enumerate(rows):
        row = table.add_row()
        props = row._tr.get_or_add_trPr()
        _element(props, "cantSplit")
        if index == 0:
            _element(props, "tblHeader")
        for cell, value in zip(row.cells, values):
            if index == 0:
                props = cell._tc.get_or_add_tcPr()
                if three_line:
                    _border(_element(props, "tcBorders"), "bottom", "000000", 6)
                else:
                    _element(props, "shd", val="clear", fill="F2F2F2")
            paragraph = cell.paragraphs[0]
            _indent(paragraph, 0)
            for run, _ in _runs(paragraph, value):
                _font(run, body["east_asia_font"], body["ascii_font"], spec["cell_size_pt"])
                if index == 0:
                    run.bold = True


def _image(doc, match, source, data):
    caption, filename = match.groups()
    if filename.startswith("<") and filename.endswith(">"):
        filename = filename[1:-1]
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _indent(paragraph, 0)
    section = doc.sections[-1]
    width = min(Cm(12), section.page_width - section.left_margin - section.right_margin)
    paragraph.add_run().add_picture(str(source.parent / filename), width=width)
    if caption.strip():
        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _indent(paragraph, 0)
        body = data["body"]
        for run, _ in _runs(paragraph, caption):
            _font(run, body["east_asia_font"], body["ascii_font"],
                  data["figures"]["caption_size_pt"])


def _render(doc, source, data):
    lines = source.read_text(encoding="utf-8-sig").splitlines()
    pending = []

    def flush():
        if pending:
            _inline(doc.add_paragraph(), " ".join(pending))
            pending.clear()

    index = 0
    while index < len(lines):
        line = lines[index].strip()
        index += 1
        heading = _HEADING.fullmatch(line)
        image = _IMAGE.fullmatch(line)
        item = _LIST.fullmatch(line)
        fence = _FENCE.fullmatch(line)
        header = _cells(line)
        separator = _cells(lines[index].strip()) if header and index < len(lines) else []
        if not line:
            flush()
        elif fence:
            flush()
            code = []
            closing = re.compile(r"`{%d,}" % len(fence[1]))
            while index < len(lines) and not closing.fullmatch(lines[index].strip()):
                code.append(lines[index])
                index += 1
            if index < len(lines):
                index += 1
            paragraph = doc.add_paragraph()
            _indent(paragraph, 0)
            props = paragraph._p.get_or_add_pPr()
            props.insert(props.index(props.find(qn("w:ind"))), OxmlElement("w:shd"))
            props.find(qn("w:shd")).set(qn("w:fill"), "F5F5F5")
            _font(paragraph.add_run("\n".join(code)), "Consolas", "Consolas", 9.5)
        elif heading and (title := re.sub(r"(?:^|[ 	]+)#+$", "", heading[2]).strip()):
            flush()
            _inline(doc.add_paragraph(style=f"Heading {len(heading[1])}"), title)
        elif image:
            flush()
            _image(doc, image, source, data)
        elif item:
            flush()
            paragraph = doc.add_paragraph()
            _indent(paragraph, 0)
            marker = item[1] if item[1].endswith(".") else "•"
            _inline(paragraph, f"{marker} {item[2]}")
        elif separator and len(header) == len(separator) and all(
            re.fullmatch(r":?-{3,}:?", cell) for cell in separator
        ):
            flush()
            rows = [header]
            index += 1
            while index < len(lines) and (row := _cells(lines[index].strip())):
                rows.append((row + [""] * len(header))[:len(header)])
                index += 1
            _table(doc, rows, data)
        else:
            pending.append(line)
    flush()


def _assign_para_ids(doc):
    attr = qn("w14:paraId")
    paragraphs = list(doc._element.body.iter(qn("w:p")))
    reserved = {paragraph.get(attr, "").upper() for paragraph in paragraphs}
    used = set()
    for paragraph in paragraphs:
        identifier = paragraph.get(attr, "").upper()
        if not re.fullmatch(r"[0-9A-F]{8}", identifier) or identifier in used:
            identifier = f"{uuid4().int & 0x7FFFFFFF:08X}"
            while identifier in reserved or identifier in used or identifier == "00000000":
                identifier = f"{uuid4().int & 0x7FFFFFFF:08X}"
        paragraph.set(attr, identifier)
        used.add(identifier)


def build_docx_from_markdown(
    md_path: str | Path,
    out_path: str | Path,
    *,
    profile: str = "daily",
    template_path: str | Path | None = None,
) -> dict[str, object]:
    """Append rendered Markdown to a fresh DOCX or a supplied template."""
    profile_data = load_profile(profile)
    source, output = Path(md_path).resolve(), Path(out_path).resolve()
    if output == source or (template_path is not None and output == Path(template_path).resolve()):
        raise ValueError("Output must not replace the Markdown source or DOCX template.")
    doc = Document(str(template_path)) if template_path is not None else Document()
    _configure(doc, profile_data, preserve=template_path is not None)
    _render(doc, source, profile_data)
    _assign_para_ids(doc)
    output.parent.mkdir(parents=True, exist_ok=True)
    _atomic_save(doc, output)
    return {
        "ok": True,
        "profile": profile_data["name"],
        "source": str(source),
        "output": str(output),
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
    }

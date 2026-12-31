"""Repair body layout properties without rewriting document content."""

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml.etree import _Element

from .ir import AnchorConflictError, load_ir
from .patch_ooxml import _atomic_save


def _zero_first_line(indent: _Element) -> bool:
    changed = False
    for name in ("w:firstLine", "w:firstLineChars"):
        attr = qn(name)
        if indent.get(attr) != "0":
            indent.set(attr, "0")
            changed = True
    for name in ("w:hanging", "w:hangingChars"):
        attr = qn(name)
        if attr in indent.attrib:
            del indent.attrib[attr]
            changed = True
    return changed


def fix_layout(
    docx_path: str | Path,
    *,
    fix_tables: bool = True,
    fix_headings: bool = True,
    fix_images: bool = True,
) -> dict[str, object]:
    """Apply requested layout repairs and return counts of affected items."""
    path = Path(docx_path).resolve()
    doc = Document(path)
    paragraphs = doc.paragraphs if fix_headings or fix_images else []
    tables_fixed = headings_fixed = images_fixed = 0
    rows_changed = False

    if fix_tables:
        for table in doc.tables:
            for index, row in enumerate(table.rows):
                props = row._tr.get_or_add_trPr()
                if index == 0 and props.find(qn("w:tblHeader")) is None:
                    props.insert_element_before(
                        OxmlElement("w:tblHeader"),
                        "w:tblCellSpacing", "w:jc", "w:hidden", "w:ins", "w:del", "w:trPrChange",
                    )
                    tables_fixed += 1
                if props.find(qn("w:cantSplit")) is None:
                    props.insert_element_before(
                        OxmlElement("w:cantSplit"), "w:trHeight", "w:tblHeader",
                        "w:tblCellSpacing", "w:jc", "w:hidden", "w:ins", "w:del", "w:trPrChange",
                    )
                    rows_changed = True

    if fix_headings:
        nodes = load_ir(path, use_cache=False).paragraphs
        if len(nodes) != len(paragraphs):
            raise AnchorConflictError("Body paragraph count changed while reading the document.")
        for node in nodes:
            if node.heading_level is None or not node.text.strip():
                continue
            paragraph = paragraphs[node.index - 1]
            if paragraph.text != node.text or paragraph._p.get(qn("w14:paraId")) != node.para_id:
                raise AnchorConflictError(f"Heading {node.anchor_id!r} changed while reading the document.")
            props = paragraph._p.get_or_add_pPr()
            if props.find(qn("w:keepNext")) is None:
                props.get_or_add_keepNext()
                headings_fixed += 1

    if fix_images:
        for paragraph in paragraphs:
            if paragraph.text.strip() or next(paragraph._p.iter(qn("w:drawing")), None) is None:
                continue
            alignment_changed = paragraph.alignment != WD_ALIGN_PARAGRAPH.CENTER
            if alignment_changed:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            indent = paragraph._p.get_or_add_pPr().get_or_add_ind()
            if _zero_first_line(indent) or alignment_changed:
                images_fixed += 1

    if rows_changed or tables_fixed or headings_fixed or images_fixed:
        _atomic_save(doc, path)

    return {
        "ok": True,
        "mode": "ooxml",
        "tables_fixed": tables_fixed,
        "headings_fixed": headings_fixed,
        "images_fixed": images_fixed,
    }

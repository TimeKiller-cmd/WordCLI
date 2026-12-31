"""Read-only intermediate representation of the Word document body."""

from __future__ import annotations

import os
import re
from collections import Counter
from dataclasses import asdict, dataclass
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from typing import Any

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.dml import MSO_COLOR_TYPE
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from lxml.etree import _Element


class WordCLIError(Exception):
    pass


class AnchorConflictError(WordCLIError):
    pass


class ProtectedContentError(WordCLIError):
    pass


class _Serializable:
    __slots__ = ()

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class ProtectionFlags(_Serializable):
    has_field: bool = False
    has_zotero: bool = False
    has_math: bool = False
    has_hyperlink: bool = False
    has_drawing: bool = False
    has_tracked_changes: bool = False

    @property
    def any_protected(self) -> bool:
        return any(self._labels())

    def _labels(self) -> list[str]:
        return [
            label
            for label, present in (
                ("field", self.has_field and not self.has_zotero),
                ("zotero", self.has_zotero),
                ("math", self.has_math),
                ("hyperlink", self.has_hyperlink),
                ("drawing", self.has_drawing),
                ("tracked_changes", self.has_tracked_changes),
            )
            if present
        ]


@dataclass(slots=True)
class ParagraphNode(_Serializable):
    index: int
    anchor_id: str
    para_id: str | None
    short_id: str
    style: str
    heading_level: int | None
    section: str
    text: str
    text_hash: str
    protection: ProtectionFlags


@dataclass(slots=True)
class TableNode(_Serializable):
    index: int
    table_id: str
    section: str
    rows: int
    cols: int
    has_merged_cells: bool
    caption: str
    preview_rows: list[list[str]]


@dataclass(slots=True)
class ImageNode(_Serializable):
    index: int
    image_id: str
    paragraph_anchor: str
    section: str
    caption: str
    width_cm: float | None
    height_cm: float | None


@dataclass(slots=True)
class DocumentIR(_Serializable):
    path: str
    mtime_ns: int
    size: int
    paragraphs: list[ParagraphNode]
    tables: list[TableNode]
    images: list[ImageNode]
    styles: list[str]


_CACHE: dict[str, tuple[tuple[int, int, bytes], DocumentIR]] = {}
_PARA_ID = "{http://schemas.microsoft.com/office/word/2010/wordml}paraId"
REVISION_TAGS = frozenset(qn("w:" + name) for name in (
    "ins", "del", "moveFrom", "moveTo", "moveFromRangeStart", "moveFromRangeEnd",
    "moveToRangeStart", "moveToRangeEnd", "rPrChange", "pPrChange", "sectPrChange",
    "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd",
    "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
    "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart",
    "customXmlDelRangeEnd", "cellIns", "cellDel", "cellMerge", "tcPrChange",
))
_INDEX_ANCHOR = re.compile(r"p_idx[1-9][0-9]*_([0-9a-f]{6})")
_HASH_PREFIX = re.compile(r"[0-9a-f]{6,8}")
_COMPOSITE_ANCHOR = re.compile(
    r"\[(?P<id>p_[^\s|\[\]]+) \| (?P<short>P[1-9][0-9]*) \| [^\r\n]*"
    r" \| hash:(?P<hash>[0-9a-f]{8})\]",
    re.IGNORECASE | re.ASCII,
)
_HEADING = re.compile(r"Heading\s*([1-9])", re.IGNORECASE)
_ZOTERO = re.compile(r"ADDIN\s+ZOTERO|ZOTERO_ITEM", re.IGNORECASE)


def _text_hash(text: str) -> str:
    return sha256(text.encode("utf-8")).hexdigest()[:8]


def _heading_level(paragraph: Paragraph) -> int | None:
    style = paragraph.style
    properties = paragraph._p.pPr
    visited: set[str] = set()
    while True:
        if properties is not None:
            outline = properties.find(qn("w:outlineLvl"))
            if outline is not None:
                value = outline.get(qn("w:val"))
                if value in {str(level) for level in range(10)}:
                    level = int(value)
                    return level + 1 if level < 9 else None
        if style is None or style.style_id in visited:
            return None
        visited.add(style.style_id)
        for name in (style.name, style.style_id):
            match = _HEADING.fullmatch(name or "")
            if match:
                return int(match[1])
        properties = style.element.find(qn("w:pPr"))
        style = style.base_style


def _protection(element: _Element) -> ProtectionFlags:
    tags = {child.tag for child in element.iterdescendants()}

    def has(*names: str) -> bool:
        return any(qn(name) in tags for name in names)

    instructions = [node.text or "" for node in element.iter(qn("w:instrText"))]
    return ProtectionFlags(
        has_field=has("w:fldChar", "w:instrText", "w:fldSimple"),
        has_zotero=bool(_ZOTERO.search("".join(instructions))) or any(
            _ZOTERO.search(part) for part in instructions
        ),
        has_math=has("m:oMath", "m:oMathPara"),
        has_hyperlink=has("w:hyperlink"),
        has_drawing=has("w:drawing", "w:pict"),
        has_tracked_changes=bool(tags & REVISION_TAGS),
    )


def _caption(blocks: list[Paragraph | Table], position: int, kind: str) -> str:
    offsets = (-1, 1) if kind == "table" else (1, -1)
    numbered_prefix = {
        "image": r"^(图\s*\d+|figure\s*\d+|fig\.?\s*\d+)",
        "table": r"^(表\s*\d+|table\s*\d+)",
    }.get(kind)
    for offset in offsets:
        neighbor = position + offset
        if not 0 <= neighbor < len(blocks):
            continue
        block = blocks[neighbor]
        if not isinstance(block, Paragraph):
            continue
        caption = block.text.strip()
        if not caption:
            continue
        style = block.style
        style_name = ((style.name if style is not None else None) or "").casefold()
        if "caption" in style_name or "题注" in style_name:
            prefix = re.match(r"(table|figure|fig\.?)(?=\s|\d)|^[表图]", caption, re.I)
            if prefix and bool(re.match(r"table|表", prefix[0], re.I)) != (kind == "table"):
                continue
            return caption
        if (
            numbered_prefix is not None
            and len(caption) <= 100
            and re.match(numbered_prefix, caption, re.I)
            and _heading_level(block) is None
        ):
            return caption
    return ""


def _table_node(table: Table, index: int, section: str, caption: str) -> TableNode:
    spans = table._tbl.iter(qn("w:gridSpan"))
    merged = any(int(span.get(qn("w:val"), "1")) > 1 for span in spans) or next(
        table._tbl.iter(qn("w:vMerge")), None
    ) is not None
    cols = len(table.columns)
    preview_rows = []
    for row in table.rows:
        cells = [""] * row.grid_cols_before + [cell.text.strip() for cell in row.cells]
        preview_rows.append(cells + [""] * max(0, cols - len(cells)))
    return TableNode(index, f"T{index}", section, len(preview_rows), cols, merged, caption, preview_rows)


def _cm(extent: _Element | None, attribute: str) -> float | None:
    value = extent.get(attribute) if extent is not None else None
    try:
        return int(value) / 360_000 if value is not None else None
    except ValueError:
        return None


def _read_snapshot(docx_path: str | Path) -> tuple[Path, os.stat_result, bytes]:
    path = Path(docx_path).resolve()
    with path.open("rb") as stream:
        before = os.fstat(stream.fileno())
        data = stream.read()
        after = os.fstat(stream.fileno())
    if (before.st_mtime_ns, before.st_size) != (after.st_mtime_ns, after.st_size) or (
        len(data) != after.st_size
    ):
        raise AnchorConflictError(f"Document changed while reading: {path}")
    return path, after, data


def load_ir(docx_path: str | Path, use_cache: bool = True) -> DocumentIR:
    """Read the body without changing the DOCX; cache by actual package bytes."""
    path, stat, data = _read_snapshot(docx_path)
    if not use_cache:
        return _build_ir(Document(BytesIO(data)), path, stat)

    key = (stat.st_mtime_ns, stat.st_size, sha256(data).digest())
    cached = _CACHE.get(str(path))
    if cached is not None and cached[0] == key:
        return cached[1]
    ir = _build_ir(Document(BytesIO(data)), path, stat)
    _CACHE[str(path)] = (key, ir)
    return ir


def _build_ir(document: DocxDocument, path: Path, stat: os.stat_result) -> DocumentIR:
    body = document._body
    blocks = [
        Paragraph(element, body) if element.tag == qn("w:p") else Table(element, body)
        for element in body._element
        if element.tag in (qn("w:p"), qn("w:tbl"))
    ]
    paragraphs: list[ParagraphNode] = []
    tables: list[TableNode] = []
    images: list[ImageNode] = []
    headings: list[tuple[int, str]] = []
    section = ""
    for position, block in enumerate(blocks):
        if isinstance(block, Table):
            caption = _caption(blocks, position, "table")
            tables.append(_table_node(block, len(tables) + 1, section, caption))
            continue

        index = len(paragraphs) + 1
        text = block.text
        text_hash = _text_hash(text)
        para_id = block._p.get(_PARA_ID)
        anchor = f"p_{para_id}" if para_id is not None else f"p_idx{index}_{text_hash[:6]}"
        level = _heading_level(block)
        if level is not None:
            while headings and headings[-1][0] >= level:
                headings.pop()
            if text.strip():
                headings.append((level, text.strip()))
            section = " / ".join(title for _, title in headings)
        paragraphs.append(ParagraphNode(
            index, anchor, para_id, f"P{index}", block.style.name, level,
            section, text, text_hash, _protection(block._p),
        ))
        for drawing in block._p.iter(qn("w:drawing")):
            for placement in drawing.iterchildren(qn("wp:inline"), qn("wp:anchor")):
                extent = placement.find(qn("wp:extent"))
                image_index = len(images) + 1
                caption = _caption(blocks, position, "image")
                images.append(ImageNode(
                    image_index, f"IMG{image_index}", anchor, section, caption,
                    _cm(extent, "cx"), _cm(extent, "cy"),
                ))

    return DocumentIR(
        str(path), stat.st_mtime_ns, stat.st_size, paragraphs, tables, images,
        [style.name for style in document.styles],
    )


def resolve_anchor(
    ir: DocumentIR, anchor: str, expected_hash: str | None = None,
) -> ParagraphNode:
    """Resolve an ID or a Markdown header without retargeting a stale position."""
    composite = _COMPOSITE_ANCHOR.fullmatch(anchor)
    lookup = (composite["id"] if composite is not None else anchor).casefold()
    matches = [
        node for node in ir.paragraphs
        if any(value is not None and value.casefold() == lookup
               for value in (node.para_id, node.anchor_id, node.short_id))
    ]
    if len(matches) != 1:
        raise AnchorConflictError(f"Anchor {anchor!r}: expected one match, found {len(matches)}")
    node = matches[0]
    index_anchor = _INDEX_ANCHOR.fullmatch(lookup)
    hashes = [expected_hash] if expected_hash is not None else []
    if composite is not None:
        if lookup != node.anchor_id.casefold() or composite["short"].casefold() != node.short_id.casefold():
            raise AnchorConflictError(f"Anchor {anchor!r}: paragraph ID or position changed")
        hashes.append(composite["hash"])
    if index_anchor is not None:
        if node.para_id is not None or lookup != node.anchor_id.casefold():
            raise AnchorConflictError(f"Anchor {anchor!r}: not a generated index anchor")
        hashes.append(index_anchor[1])
    for supplied in hashes:
        expected = supplied.casefold()
        if not _HASH_PREFIX.fullmatch(expected) or not node.text_hash.startswith(expected):
            raise AnchorConflictError(
                f"Anchor {anchor!r}: expected hash {supplied!r}, found {node.text_hash!r}"
            )
    if hashes and (index_anchor is not None or lookup == node.short_id.casefold()):
        strongest = max(hashes, key=len).casefold()
        if any(other is not node and other.text_hash.startswith(strongest) for other in ir.paragraphs):
            raise AnchorConflictError(f"Anchor {anchor!r}: ambiguous positional hash {strongest!r}")
    return node


def render_outline(ir: DocumentIR) -> str:
    counts = Counter(node.section for node in ir.paragraphs)
    lines = [f"# {Path(ir.path).name}"]
    if counts[""]:
        lines.append(f"- Unsectioned: {counts['']} paragraph(s)")
    for node in ir.paragraphs:
        if node.heading_level is not None and node.text.strip():
            indent = "  " * (node.heading_level - 1)
            lines.append(f"{indent}- {node.text.strip()} ({counts[node.section]} paragraph(s))")
    if ir.tables:
        lines.append("## Tables")
        for table in ir.tables:
            detail = " — ".join(filter(None, (table.section, table.caption)))
            suffix = f" — {detail}" if detail else ""
            lines.append(f"- {table.table_id}: {table.rows}x{table.cols}{suffix}")
    if ir.images:
        lines.append("## Images")
        for image in ir.images:
            detail = " — ".join(filter(None, (image.section, image.caption)))
            suffix = f" — {detail}" if detail else ""
            lines.append(f"- {image.image_id}: {image.paragraph_anchor}{suffix}")
    return "\n".join(lines)


def render_outline_data(doc: DocumentIR) -> dict[str, object]:
    """Return a JSON-ready summary of the document body."""
    return {
        "ok": True,
        "path": doc.path,
        "paragraph_count": len(doc.paragraphs),
        "table_count": len(doc.tables),
        "image_count": len(doc.images),
        "headings": [
            dict(anchor_id=node.anchor_id, para_id=node.para_id, short_id=node.short_id,
                 index=node.index, level=node.heading_level, text=node.text, text_hash=node.text_hash)
            for node in doc.paragraphs if node.heading_level is not None and node.text.strip()
        ],
        "tables": [
            dict(table_id=table.table_id, rows=table.rows, cols=table.cols,
                 headers=list(table.preview_rows[0]) if table.preview_rows else [])
            for table in doc.tables
        ],
        "images": [image.to_dict() for image in doc.images],
    }


def _render_table(table: TableNode) -> str:
    merged = " | merged" if table.has_merged_cells else ""
    header = f"[{table.table_id} | {table.rows}x{table.cols}{merged}]"
    lines = [f"{header} {table.caption}" if table.caption else header]
    for index, row in enumerate(table.preview_rows):
        cells = [cell.replace("\\", "\\\\").replace("|", r"\|").replace("\n", "<br>") for cell in row]
        lines.append("| " + " | ".join(cells) + " |")
        if index == 0:
            lines.append("| " + " | ".join(["---"] * len(cells)) + " |")
    return "\n".join(lines)


def _filter_read_view(
    ir: DocumentIR, section: str | None = None, anchor: str | None = None,
    table_id: str | None = None,
) -> tuple[list[ParagraphNode], list[TableNode]]:
    needle = section.casefold() if section is not None else ""
    paragraphs = ir.paragraphs if anchor is None else [resolve_anchor(ir, anchor)]
    paragraphs = [
        node for node in paragraphs
        if needle in node.section.casefold()
        or (node.heading_level is not None and needle in node.text.casefold())
    ] if table_id is None else []
    tables = [
        table for table in ir.tables
        if needle in table.section.casefold()
        and (table_id is None or table.table_id.casefold() == table_id.casefold())
    ] if anchor is None else []
    return paragraphs, tables


def render_markdown_view(
    ir: DocumentIR, section: str | None = None, anchor: str | None = None,
    table_id: str | None = None,
) -> str:
    paragraphs, tables = _filter_read_view(ir, section, anchor, table_id)
    lines = []
    for node in paragraphs:
        labels = node.protection._labels()
        protected = f" [PROTECTED:{','.join(labels)}]" if labels else ""
        prefix = f"[{node.anchor_id} | {node.short_id} | {node.style} | hash:{node.text_hash}]"
        lines.append(f"{prefix}{protected} {node.text}".rstrip())
    lines.extend(_render_table(table) for table in tables)
    return "\n\n".join(lines)


def render_read_data(
    doc: DocumentIR, *, section: str | None = None, anchor: str | None = None,
    table_id: str | None = None,
) -> dict[str, object]:
    """Return JSON-ready body content using the Markdown view's filters."""
    paragraphs, tables = _filter_read_view(doc, section, anchor, table_id)
    return {
        "ok": True,
        "paragraphs": [
            dict(anchor_id=node.anchor_id, para_id=node.para_id, short_id=node.short_id,
                 index=node.index, style=node.style, heading_level=node.heading_level,
                 text=node.text, text_hash=node.text_hash, protection=node.protection.to_dict())
            for node in paragraphs
        ],
        "tables": [table.to_dict() for table in tables],
    }


def read_paragraph_runs(docx_path: str | Path, anchor: str) -> dict[str, object]:
    """Read a body paragraph's runs and direct formatting without modifying the file."""
    path, stat, data = _read_snapshot(docx_path)
    document = Document(BytesIO(data))
    node = resolve_anchor(_build_ir(document, path, stat), anchor)
    paragraph = document.paragraphs[node.index - 1]

    runs = []
    for index, run in enumerate(paragraph.runs):
        font = run.font
        color = font.color
        rgb = color.rgb if color.type == MSO_COLOR_TYPE.RGB else None
        size = font.size
        properties = run._r.rPr
        fonts = properties.find(qn("w:rFonts")) if properties is not None else None
        runs.append(dict(
            index=index, text=run.text, bold=run.bold, italic=run.italic,
            color=f"#{rgb}" if rgb is not None else None, font_name=font.name,
            font_east_asia=fonts.get(qn("w:eastAsia")) if fonts is not None else None,
            font_size_pt=size.pt if size is not None else None,
        ))
    return dict(ok=True, anchor_id=node.anchor_id, text=node.text, text_hash=node.text_hash,
                style=node.style, runs=runs)


def _column_name(index: int) -> str:
    letters = ""
    while index:
        index, digit = divmod(index - 1, 26)
        letters = chr(ord("A") + digit) + letters
    return letters


def search_ir(ir: DocumentIR, query: str, case_sensitive: bool = False) -> list[dict[str, str]]:
    needle = query if case_sensitive else query.casefold()

    def matches(text: str) -> bool:
        return needle in (text if case_sensitive else text.casefold())

    results = [
        dict(kind="paragraph", anchor_id=node.anchor_id, short_id=node.short_id,
             section=node.section, text=node.text, text_hash=node.text_hash)
        for node in ir.paragraphs if matches(node.text)
    ]
    for table in ir.tables:
        for row_index, row in enumerate(table.preview_rows, 1):
            for col_index, text in enumerate(row, 1):
                if matches(text):
                    results.append(dict(
                        kind="table_cell", anchor_id=table.table_id, table_id=table.table_id,
                        cell=f"{_column_name(col_index)}{row_index}", section=table.section,
                        text=text, text_hash=_text_hash(text),
                    ))
    return results

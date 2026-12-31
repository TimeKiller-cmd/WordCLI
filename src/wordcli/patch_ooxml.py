"""Run-preserving offline DOCX patches."""

from __future__ import annotations

import os
import re
from copy import deepcopy
from dataclasses import dataclass
from difflib import unified_diff
from pathlib import Path
from shutil import copyfile
from tempfile import NamedTemporaryFile
from uuid import uuid4

from docx import Document
from docx.document import Document as WordDocument
from docx.oxml import OxmlElement
from docx.table import Table
from lxml.etree import _Element

from .ir import (
    REVISION_TAGS, AnchorConflictError, ProtectedContentError, WordCLIError,
    _text_hash, load_ir, resolve_anchor,
)

_W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
_M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
_PARA_ID = '{http://schemas.microsoft.com/office/word/2010/wordml}paraId'
_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
_FIELD = _W + 'fldChar'
_INSTRUCTION = _W + 'instrText'
_OBJECTS = {
    _W + 'fldSimple': 'field', _W + 'hyperlink': 'hyperlink',
    **dict.fromkeys(REVISION_TAGS, 'revision'),
    _M + 'oMath': 'math', _M + 'oMathPara': 'math',
}
_TEXT = {_W + 't', _W + 'delText', _M + 't'}
_CONTROLS = {_W + 'tab': '\t', _W + 'br': '\n', _W + 'cr': '\n'}
_PROTECTED = 'Target text overlaps protected Word object (field/Zotero/math/hyperlink/revision).'


@dataclass(frozen=True, slots=True)
class _Span:
    start: int
    end: int
    element: _Element
    protected: str | None
    writable: bool


def _atomic_save(doc: WordDocument, target_path: Path) -> None:
    with NamedTemporaryFile(
        dir=target_path.parent, prefix='.wordcli_tmp_', suffix='.docx', delete=False
    ) as stream:
        temporary = Path(stream.name)
    try:
        doc.save(str(temporary))
        os.replace(temporary, target_path)
    except BaseException:
        temporary.unlink(missing_ok=True)
        raise


def _advance_field(element: _Element, fields: list[str]) -> None:
    if element.tag == _FIELD:
        kind = element.get(_W + 'fldCharType')
        if kind == 'begin':
            fields.append('')
        elif kind == 'end' and fields:
            fields.pop()
    elif element.tag == _INSTRUCTION and fields:
        fields[-1] += element.text or ''


def _preceding_fields(paragraph: _Element) -> list[str]:
    fields: list[str] = []
    for element in paragraph.getroottree().getroot().iter():
        if element is paragraph:
            break
        _advance_field(element, fields)
    return fields


def _text_map(paragraph: _Element) -> tuple[str, list[_Span]]:
    fields = _preceding_fields(paragraph)
    chunks: list[str] = []
    spans: list[_Span] = []
    offset = 0

    def append(element: _Element, value: str, kind: str | None, writable: bool) -> None:
        nonlocal offset
        spans.append(_Span(offset, offset + len(value), element, kind, writable))
        chunks.append(value)
        offset += len(value)

    def field_kind() -> str | None:
        if fields:
            return 'zotero' if any('ZOTERO' in code.upper() for code in fields) else 'field'
        return None

    def walk(element: _Element, container: str | None = None) -> None:
        tag = element.tag
        if tag in _OBJECTS:
            container = _OBJECTS[tag]
            if tag == _W + 'fldSimple' and 'ZOTERO' in element.get(_W + 'instr', '').upper():
                container = 'zotero'
            append(element, '', container, False)
        if tag in {_FIELD, _INSTRUCTION}:
            _advance_field(element, fields)
            append(element, '', field_kind() or 'field', False)
            return
        kind = container or field_kind()
        if tag in _TEXT:
            append(element, element.text or '', kind, True)
        elif tag in _CONTROLS:
            append(element, _CONTROLS[tag], kind, False)
        elif tag == _W + 'r' or container:
            for child in element:
                if child.tag != _W + 'rPr':
                    walk(child, container)
        elif tag != _W + 'pPr':
            append(element, '', kind or 'unsupported', False)
        if tag in _OBJECTS:
            append(element, '', container, False)

    for child in paragraph:
        walk(child)
    return ''.join(chunks), spans


def _set_text(element: _Element, value: str) -> None:
    element.text = value
    if value and (value[0].isspace() or value[-1].isspace()):
        element.set(_SPACE, 'preserve')


def _normalize_hex_color(color: str) -> str:
    cleaned = color.strip().lstrip('#').upper()
    if not re.fullmatch(r'[0-9A-F]{6}', cleaned):
        raise WordCLIError(f'Invalid RGB hex color (expected #RRGGBB): {color!r}')
    return cleaned


def _apply_run_style(run_el: _Element, *, color: str | None = None, bold: bool | None = None, italic: bool | None = None) -> None:
    rpr = run_el.find(_W + 'rPr')
    if rpr is None:
        rpr = OxmlElement('w:rPr')
        run_el.insert(0, rpr)
    if color is not None:
        hex_val = _normalize_hex_color(color)
        for existing in list(rpr.findall(_W + 'color')):
            rpr.remove(existing)
        color_el = OxmlElement('w:color')
        color_el.set(_W + 'val', hex_val)
        rpr.append(color_el)
    if bold is not None:
        for existing in list(rpr.findall(_W + 'b')):
            rpr.remove(existing)
        b_el = OxmlElement('w:b')
        if not bold:
            b_el.set(_W + 'val', '0')
        rpr.append(b_el)
    if italic is not None:
        for existing in list(rpr.findall(_W + 'i')):
            rpr.remove(existing)
        i_el = OxmlElement('w:i')
        if not italic:
            i_el.set(_W + 'val', '0')
        rpr.append(i_el)


def _new_text_run(template_run: _Element, text: str) -> _Element:
    run = OxmlElement('w:r')
    rpr = template_run.find(_W + 'rPr')
    if rpr is not None:
        run.append(deepcopy(rpr))
    t_el = OxmlElement('w:t')
    _set_text(t_el, text)
    run.append(t_el)
    return run


def replace_text_in_paragraph(
    docx_path: str | Path, anchor: str, old: str, new: str, *,
    expected_hash: str | None = None, allow_protected: bool = False,
    replace_all: bool = False, color: str | None = None,
    bold: bool | None = None, italic: bool | None = None,
) -> dict[str, object]:
    if not old:
        raise WordCLIError('Target text must not be empty.')
    if color is not None:
        _normalize_hex_color(color)
    path = Path(docx_path)
    node = resolve_anchor(load_ir(path, use_cache=False), anchor, expected_hash=expected_hash)
    doc = Document(str(path))
    flat_text, spans = _text_map(doc.paragraphs[node.index - 1]._p)
    if not allow_protected and node.protection.has_tracked_changes:
        raise ProtectedContentError(_PROTECTED)
    candidates: list[tuple[int, int, list[_Span]]] = []
    blocked = not allow_protected and any(
        span.element.tag == _INSTRUCTION and old in (span.element.text or '') for span in spans
    )
    for match in re.finditer(re.escape(old), flat_text):
        start, end = match.span()
        overlapping = [span for span in spans if span.start < end and span.end > start]
        if not allow_protected and any(
            span.protected not in (None, 'unsupported') for span in overlapping
        ):
            blocked = True
            continue
        if any(span.protected == 'unsupported' or (not span.writable and span.start < span.end)
               for span in overlapping):
            continue
        affected = [span for span in overlapping if span.writable and span.start < span.end]
        if affected:
            candidates.append((start, end, affected))
    if blocked and (replace_all or not candidates):
        raise ProtectedContentError(_PROTECTED)
    if not candidates:
        raise WordCLIError(f'Text not found in {node.anchor_id}: {old!r}')
    if len(candidates) > 1 and not replace_all:
        raise AnchorConflictError(f'{node.anchor_id}: {len(candidates)} occurrences of {old!r}; use replace_all.')
    styling = any(opt is not None for opt in (color, bold, italic))
    for start, end, affected in reversed(candidates):
        for index, span in enumerate(affected):
            value = span.element.text or ''
            prefix = value[:max(start - span.start, 0)]
            suffix = value[min(end, span.end) - span.start:]
            if index == 0 and styling:
                run_el = span.element.getparent()
                if run_el is not None and run_el.tag == _W + 'r':
                    styled_run = _new_text_run(run_el, new)
                    _apply_run_style(styled_run, color=color, bold=bold, italic=italic)
                    if prefix and suffix:
                        _set_text(span.element, prefix)
                        after_run = _new_text_run(run_el, suffix)
                        run_el.addnext(styled_run)
                        styled_run.addnext(after_run)
                    elif prefix:
                        _set_text(span.element, prefix)
                        run_el.addnext(styled_run)
                    elif suffix:
                        _set_text(span.element, suffix)
                        run_el.addprevious(styled_run)
                    else:
                        _set_text(span.element, new)
                        _apply_run_style(run_el, color=color, bold=bold, italic=italic)
                    continue
            _set_text(span.element, prefix + (new if index == 0 else '') + suffix)
    _atomic_save(doc, path)
    updated = load_ir(path, use_cache=False).paragraphs[node.index - 1]
    return {
        'ok': True, 'mode': 'ooxml', 'anchor_id': node.anchor_id,
        'old_hash': node.text_hash, 'new_hash': updated.text_hash,
        'replacements': len(candidates), 'before_text': node.text, 'after_text': updated.text,
        'diff': compute_text_diff(node.text, updated.text, node.anchor_id),
        'new_text_hash': updated.text_hash,
        'applied_style': {'color': color, 'bold': bold, 'italic': italic},
    }


def insert_paragraph(
    docx_path: str | Path, *, after: str | None = None, before: str | None = None,
    text: str, style: str | None = None, expected_hash: str | None = None,
) -> dict[str, object]:
    if (after is None) == (before is None):
        raise WordCLIError('Provide exactly one of after or before.')
    anchor = after if after is not None else before
    assert anchor is not None
    path = Path(docx_path)
    node = resolve_anchor(load_ir(path, use_cache=False), anchor, expected_hash=expected_hash)
    doc = Document(str(path))
    target = doc.paragraphs[node.index - 1]._p
    paragraph = OxmlElement('w:p')
    inherited = target.find(f'{_W}pPr/{_W}pStyle') if (style is None and node.heading_level is None) else None
    if style is not None:
        inherited = OxmlElement('w:pStyle')
        inherited.set(_W + 'val', style)
    if inherited is not None:
        paragraph.get_or_add_pPr().append(deepcopy(inherited))
    used = {
        element.get(_PARA_ID, '').upper()
        for part in doc.part.package.parts
        if (root := getattr(part, 'element', None)) is not None
        for element in root.iter(_W + 'p')
    }
    while (para_id := uuid4().hex[:8].upper()) in used or para_id == '00000000':
        pass
    paragraph.set(_PARA_ID, para_id)
    paragraph.add_r().text = text
    if after is not None:
        target.addnext(paragraph)
    else:
        target.addprevious(paragraph)
    _atomic_save(doc, path)
    return {
        'ok': True, 'mode': 'ooxml', 'new_anchor_id': f'p_{para_id}', 'para_id': para_id,
        'inserted_relative_to': node.anchor_id, 'position': 'after' if after is not None else 'before',
        'text': text,
        'new_text_hash': _text_hash(text),
    }


def _next_para_id(doc: WordDocument) -> str:
    used = {
        element.get(_PARA_ID, '').upper()
        for part in doc.part.package.parts
        if (root := getattr(part, 'element', None)) is not None
        for element in root.iter(_W + 'p')
    }
    while (para_id := uuid4().hex[:8].upper()) in used or para_id == '00000000':
        pass
    return para_id


def _zero_first_line_indent(p_el: _Element) -> None:
    ppr = p_el.get_or_add_pPr()
    for existing in list(ppr.findall(_W + 'ind')):
        ppr.remove(existing)
    ind = OxmlElement('w:ind')
    ind.set(_W + 'firstLine', '0')
    ind.set(_W + 'firstLineChars', '0')
    ppr.append(ind)


def insert_image(
    docx_path: str | Path, *, after: str | None = None, before: str | None = None,
    image_path: str | Path, width_cm: float = 12.0, caption: str | None = None,
    expected_hash: str | None = None,
) -> dict[str, object]:
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm

    if (after is None) == (before is None):
        raise WordCLIError('Provide exactly one of after or before.')
    if width_cm <= 0:
        raise WordCLIError('width_cm must be positive.')
    img = Path(image_path)
    if not img.is_file():
        raise FileNotFoundError(img)
    anchor = after if after is not None else before
    assert anchor is not None
    path = Path(docx_path)
    node = resolve_anchor(load_ir(path, use_cache=False), anchor, expected_hash=expected_hash)
    doc = Document(str(path))
    target = doc.paragraphs[node.index - 1]._p

    img_para = doc.add_paragraph()
    img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _zero_first_line_indent(img_para._p)
    img_para.add_run().add_picture(str(img), width=Cm(width_cm))
    img_para_id = _next_para_id(doc)
    img_para._p.set(_PARA_ID, img_para_id)
    if after is not None:
        target.addnext(img_para._p)
    else:
        target.addprevious(img_para._p)

    caption_anchor_id: str | None = None
    if caption:
        cap_para = doc.add_paragraph(caption)
        cap_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _zero_first_line_indent(cap_para._p)
        cap_para_id = _next_para_id(doc)
        cap_para._p.set(_PARA_ID, cap_para_id)
        img_para._p.addnext(cap_para._p)
        caption_anchor_id = f'p_{cap_para_id}'

    _atomic_save(doc, path)
    return {
        'ok': True, 'mode': 'ooxml', 'image_anchor_id': f'p_{img_para_id}',
        'caption_anchor_id': caption_anchor_id, 'inserted_relative_to': node.anchor_id,
        'position': 'after' if after is not None else 'before',
        'image_file': str(img.resolve()), 'width_cm': width_cm, 'caption': caption,
    }


def parse_cell_ref(cell_ref: str) -> tuple[int, int]:
    ref = cell_ref.strip().upper()
    if match := re.fullmatch(r'R([1-9][0-9]*)C([1-9][0-9]*)', ref):
        return int(match[1]) - 1, int(match[2]) - 1
    if match := re.fullmatch(r'([A-Z]+)([1-9][0-9]*)', ref):
        col = 0
        for letter in match[1]:
            col = col * 26 + ord(letter) - ord('A') + 1
        return int(match[2]) - 1, col - 1
    raise WordCLIError(f'Invalid cell reference: {cell_ref!r}')


def _get_table(doc: WordDocument, table_id: str) -> Table:
    match = re.fullmatch(r'T([1-9][0-9]*)', table_id.strip().upper())
    if match is None:
        raise WordCLIError(f'Invalid table ID: {table_id!r}')
    index = int(match[1]) - 1
    tables = doc.tables
    if index >= len(tables):
        raise WordCLIError(f'Table not found: {table_id}')
    return tables[index]


def table_get(docx_path: str | Path, table_id: str) -> dict[str, object]:
    table = _get_table(Document(str(docx_path)), table_id)
    return {
        'ok': True, 'mode': 'ooxml', 'table_id': table_id,
        'rows': len(table.rows), 'cols': len(table.columns),
        'cells': [[cell.text for cell in row.cells] for row in table.rows],
    }


def table_set(docx_path: str | Path, table_id: str, cell_ref: str, value: str) -> dict[str, object]:
    path = Path(docx_path)
    doc = Document(str(path))
    table = _get_table(doc, table_id)
    row, col = parse_cell_ref(cell_ref)
    if row >= len(table.rows) or col >= len(table.columns):
        raise WordCLIError(f'Cell not found in {table_id}: {cell_ref}')
    table_row = table.rows[row]
    row_col = col - table_row.grid_cols_before
    cells = table_row.cells
    if not 0 <= row_col < len(cells):
        raise WordCLIError(f'Cell not found in {table_id}: {cell_ref}')
    cell = cells[row_col]
    if any(element.tag in _OBJECTS or element.tag in {_FIELD, _INSTRUCTION}
           for element in cell._tc.iter()):
        raise ProtectedContentError(_PROTECTED)
    if any(_preceding_fields(element) for element in cell._tc.iter(_W + 'p')):
        raise ProtectedContentError(_PROTECTED)
    before_value = cell.text
    paragraph = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
    runs = paragraph.runs
    first_run = runs[0] if runs else paragraph.add_run()
    for run in runs:
        for element in list(run._r):
            if element.tag == _W + 't' or element.tag in _CONTROLS:
                run._r.remove(element)
    new_run = OxmlElement('w:r')
    new_run.text = value
    for element in reversed(list(new_run)):
        first_run._r.insert(int(first_run._r.rPr is not None), element)
    after_value = cell.text
    _atomic_save(doc, path)
    return {
        'ok': True, 'mode': 'ooxml', 'table_id': table_id, 'cell': cell_ref,
        'before_value': before_value, 'after_value': after_value,
    }


def delete_paragraph(
    docx_path: str | Path, anchor: str, *, expected_hash: str | None = None,
    allow_protected: bool = False,
) -> dict[str, object]:
    path = Path(docx_path)
    node = resolve_anchor(load_ir(path, use_cache=False), anchor, expected_hash=expected_hash)
    if node.protection.any_protected and not allow_protected:
        raise ProtectedContentError(_PROTECTED)
    doc = Document(str(path))
    paragraph = doc.paragraphs[node.index - 1]._p
    if not allow_protected and (
        _preceding_fields(paragraph) or paragraph.xpath(
            ".//w:sectPr | .//w:bookmarkStart | .//w:bookmarkEnd | "
            ".//w:commentRangeStart | .//w:commentRangeEnd | .//w:commentReference | "
            ".//w:footnoteReference | .//w:endnoteReference | .//w:sdt | .//w:object"
        )
    ):
        raise ProtectedContentError("Cannot delete a paragraph with a field, reference or structural marker.")
    paragraph.getparent().remove(paragraph)
    _atomic_save(doc, path)
    return {
        'ok': True, 'mode': 'ooxml',
        'deleted_anchor_id': node.anchor_id, 'deleted_text': node.text,
    }


def _apply_batch_op(path: Path, op: dict[str, object]) -> dict[str, object]:
    name = op.get('op')
    allow_protected = op.get('allow_protected', False)
    if name in ('replace', 'delete') and not isinstance(allow_protected, bool):
        raise WordCLIError('allow_protected must be a boolean.')
    expected_hash = op.get('hash')
    try:
        if name == 'replace':
            return replace_text_in_paragraph(
                path, op['id'], op['old'], op['new'], expected_hash=expected_hash,
                allow_protected=allow_protected, replace_all=op.get('all', False),
                color=op.get('color'), bold=op.get('bold'), italic=op.get('italic'),
            )
        if name == 'insert':
            return insert_paragraph(
                path, after=op.get('after'), before=op.get('before'), text=op['text'],
                style=op.get('style'), expected_hash=expected_hash,
            )
        if name == 'delete':
            return delete_paragraph(
                path, op['id'], expected_hash=expected_hash, allow_protected=allow_protected,
            )
        if name == 'table_set':
            return table_set(path, op['id'], op['cell'], op['value'])
        if name == 'image_insert':
            return insert_image(
                path, after=op.get('after'), before=op.get('before'), image_path=op['file'],
                width_cm=op.get('width_cm', 12.0), caption=op.get('caption'),
                expected_hash=expected_hash,
            )
    except KeyError as exc:
        raise WordCLIError(f'Invalid batch operation {name!r}: missing key {exc}.') from exc
    raise WordCLIError(f'Unknown batch operation: {name!r}.')


def apply_batch(docx_path: str | Path, ops: list[dict[str, object]]) -> dict[str, object]:
    if not isinstance(ops, list) or not ops or not all(isinstance(op, dict) for op in ops):
        raise WordCLIError('Batch operations must be a non-empty list of dictionaries.')
    path = Path(docx_path)
    with NamedTemporaryFile(dir=path.parent, prefix='.wordcli_batch_', suffix='.docx', delete=False) as stream:
        temporary = Path(stream.name)
    try:
        copyfile(path, temporary)
        results = [_apply_batch_op(temporary, op) for op in ops]
        os.replace(temporary, path)
    except BaseException:
        temporary.unlink(missing_ok=True)
        raise
    return {'ok': True, 'mode': 'ooxml', 'count': len(results), 'results': results}


def compute_text_diff(before_md: str, after_md: str, label: str = 'document') -> str:
    return '\n'.join(unified_diff(
        before_md.splitlines(), after_md.splitlines(),
        fromfile=f'{label}:before', tofile=f'{label}:after', lineterm='',
    ))

"""Read-only comparison of DOCX body text, table cells and embedded images."""

from collections import Counter
from difflib import SequenceMatcher
from hashlib import sha256
from itertools import zip_longest
from json import dumps
from os import PathLike
from typing import BinaryIO

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml.ns import qn


_PARA_ID = qn("w14:paraId")
_PICTURE_REFS = {
    qn("a:blip"): qn("r:embed"),
    "{urn:schemas-microsoft-com:vml}imagedata": qn("r:id"),
}


def _pairs(before, after, replace=zip_longest):
    """Align unchanged items, then pair the remaining replacement spans in order."""
    matcher = SequenceMatcher(None, before, after, autojunk=False)
    for op, old_start, old_end, new_start, new_end in matcher.get_opcodes():
        old_span, new_span = range(old_start, old_end), range(new_start, new_end)
        yield from (replace if op == "replace" else zip_longest)(old_span, new_span)


def _paragraph_replacements(old_span, new_span, before, after):
    """Use similarity to place gaps in small, uneven replacement spans."""
    old_size, new_size = len(old_span), len(new_span)
    if old_size == new_size or old_size * new_size > 1024:
        yield from zip_longest(old_span, new_span)
        return

    shorter, longer = (old_span, new_span) if old_size < new_size else (new_span, old_span)
    short_text, long_text = (before, after) if old_size < new_size else (after, before)
    extra = len(longer) - len(shorter)
    scores = [[0.0] * (extra + 2) for _ in range(len(shorter) + 1)]
    matches = [[False] * (extra + 1) for _ in shorter]
    for pos in reversed(range(len(shorter))):
        for skipped in reversed(range(extra + 1)):
            similarity = SequenceMatcher(
                None, short_text[shorter[pos]], long_text[longer[pos + skipped]]
            ).ratio()
            paired = similarity + scores[pos + 1][skipped]
            if skipped == extra or paired >= scores[pos][skipped + 1]:
                scores[pos][skipped] = paired
                matches[pos][skipped] = True
            else:
                scores[pos][skipped] = scores[pos][skipped + 1]

    pos = skipped = 0
    for long_idx in longer:
        short_idx = None
        if pos < len(shorter) and matches[pos][skipped]:
            short_idx = shorter[pos]
            pos += 1
        else:
            skipped += 1
        yield (short_idx, long_idx) if old_size < new_size else (long_idx, short_idx)


def _paragraph_keys(before, after):
    old_ids = Counter(paragraph._p.get(_PARA_ID) for paragraph in before)
    new_ids = Counter(paragraph._p.get(_PARA_ID) for paragraph in after)
    shared = {key for key, count in old_ids.items() if key and count == new_ids[key] == 1}

    def keys(paragraphs):
        return [
            ("id", para_id) if (para_id := paragraph._p.get(_PARA_ID)) in shared
            else ("text", paragraph.text)
            for paragraph in paragraphs
        ]

    return keys(before), keys(after)


def _images(document):
    hashes = {}
    images = []
    for element in document.element.body.iter(*_PICTURE_REFS):
        rel_id = element.get(_PICTURE_REFS[element.tag])
        relation = document.part.rels.get(rel_id)
        if relation is None or relation.is_external or relation.reltype != RELATIONSHIP_TYPE.IMAGE:
            continue
        if rel_id not in hashes:
            hashes[rel_id] = sha256(relation.target_part.blob).hexdigest()
        images.append(hashes[rel_id])
    return images


def _table_rows(table):
    return tuple(
        (None,) * row.grid_cols_before + tuple(cell.text for cell in row.cells)
        for row in table.rows
    )


def diff_documents(
    before: str | PathLike[str] | BinaryIO, after: str | PathLike[str] | BinaryIO
) -> dict:
    """Compare DOCX paths or streams without opening Word or writing the inputs.

    P, T and I locations are one-based in each input. Table positions are
    logical grid coordinates. Values are text or, for pictures, SHA-256 hashes.
    Unchanged sequence items and shared unique paragraph IDs anchor alignment;
    small uneven paragraph replacement spans use text similarity to place gaps.
    Other replacements are paired in order. Formatting and document parts outside
    the main body are not compared.
    """
    old_doc = Document(str(before) if isinstance(before, PathLike) else before)
    new_doc = Document(str(after) if isinstance(after, PathLike) else after)
    changes = []

    def record(kind, old_location, new_location, old_value, new_value):
        if old_value != new_value:
            changes.append({
                "kind": kind,
                "op": "insert" if old_value is None else "delete" if new_value is None else "modify",
                "before_location": old_location,
                "after_location": new_location,
                "before": old_value,
                "after": new_value,
            })

    old_paragraphs, new_paragraphs = old_doc.paragraphs, new_doc.paragraphs
    old_text = [paragraph.text for paragraph in old_paragraphs]
    new_text = [paragraph.text for paragraph in new_paragraphs]

    def paragraph_replacements(old_span, new_span):
        return _paragraph_replacements(old_span, new_span, old_text, new_text)

    for old_idx, new_idx in _pairs(
        *_paragraph_keys(old_paragraphs, new_paragraphs), replace=paragraph_replacements
    ):
        record(
            "paragraph",
            f"P{old_idx + 1}" if old_idx is not None else None,
            f"P{new_idx + 1}" if new_idx is not None else None,
            old_text[old_idx] if old_idx is not None else None,
            new_text[new_idx] if new_idx is not None else None,
        )

    old_tables = [_table_rows(table) for table in old_doc.tables]
    new_tables = [_table_rows(table) for table in new_doc.tables]
    for old_idx, new_idx in _pairs(old_tables, new_tables):
        old_rows = old_tables[old_idx] if old_idx is not None else ()
        new_rows = new_tables[new_idx] if new_idx is not None else ()
        for old_row, new_row in _pairs(old_rows, new_rows):
            old_cells = old_rows[old_row] if old_row is not None else ()
            new_cells = new_rows[new_row] if new_row is not None else ()
            for col, (old_value, new_value) in enumerate(zip_longest(old_cells, new_cells), 1):
                record(
                    "cell",
                    f"T{old_idx + 1} R{old_row + 1}C{col}" if old_value is not None else None,
                    f"T{new_idx + 1} R{new_row + 1}C{col}" if new_value is not None else None,
                    old_value,
                    new_value,
                )

    old_images, new_images = _images(old_doc), _images(new_doc)
    for old_idx, new_idx in _pairs(old_images, new_images):
        record(
            "image",
            f"I{old_idx + 1}" if old_idx is not None else None,
            f"I{new_idx + 1}" if new_idx is not None else None,
            old_images[old_idx] if old_idx is not None else None,
            new_images[new_idx] if new_idx is not None else None,
        )

    return {"changed": bool(changes), "changes": changes}


def render_diff(result: dict) -> str:
    """Render each change with both input locations and values."""
    if not result["changed"]:
        return "No changes."
    lines = []
    for change in result["changes"]:
        old_location = change["before_location"] or "-"
        new_location = change["after_location"] or "-"
        old_value = dumps(change["before"], ensure_ascii=False)
        new_value = dumps(change["after"], ensure_ascii=False)
        lines.append(
            f'{change["op"]} {change["kind"]} {old_location} -> {new_location}: '
            f"{old_value} -> {new_value}"
        )
    return "\n".join(lines)

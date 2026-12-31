import os
from io import BytesIO
from zipfile import ZIP_STORED, ZipFile

import pytest
from docx import Document
from docx.oxml.ns import qn

from wordcli import ir, patch_ooxml


def add_paragraph(doc, text, para_id=None):
    paragraph = doc.add_paragraph(text)
    if para_id is not None:
        paragraph._p.set(qn("w14:paraId"), para_id)
    return paragraph


def test_composite_checks_id_position_and_both_hashes(tmp_path):
    path = tmp_path / "composite.docx"
    doc = Document()
    first = add_paragraph(doc, "first", "12AB34CD")
    second = add_paragraph(doc, "second", "ABCD1234")
    doc.save(path)
    initial = ir.load_ir(path)
    node = initial.paragraphs[0]
    header = ir.render_markdown_view(initial, anchor=node.anchor_id).split("]", 1)[0] + "]"
    assert ir.resolve_anchor(initial, header, node.text_hash[:7].upper()) is node
    for alias in (node.para_id.lower(), node.anchor_id.upper(), node.short_id.lower()):
        assert ir.resolve_anchor(initial, alias) is node
        for length in (6, 7, 8):
            assert ir.resolve_anchor(initial, alias, node.text_hash[:length].upper()) is node
    assert ir.read_paragraph_runs(path, header)["text"] == "first"
    with pytest.raises(ir.AnchorConflictError, match="expected hash"):
        ir.resolve_anchor(initial, header, initial.paragraphs[1].text_hash)
    for malformed in ("", node.text_hash[:5], node.text_hash + "0", "zzzzzz"):
        with pytest.raises(ir.AnchorConflictError, match="expected hash"):
            ir.resolve_anchor(initial, node.anchor_id, malformed)

    first.runs[0].text = "edited"
    doc.save(path)
    with pytest.raises(ir.AnchorConflictError, match="expected hash"):
        ir.resolve_anchor(ir.load_ir(path), header)

    first.runs[0].text = "first"
    first._p.addprevious(second._p)
    doc.save(path)
    moved = ir.load_ir(path)
    assert ir.resolve_anchor(moved, node.anchor_id, node.text_hash).index == 2
    with pytest.raises(ir.AnchorConflictError, match="position changed"):
        ir.resolve_anchor(moved, header)


def test_duplicate_word_ids_are_not_disambiguated_by_hash(tmp_path):
    path = tmp_path / "duplicate-id.docx"
    doc = Document()
    add_paragraph(doc, "first", "ABCD1234")
    add_paragraph(doc, "second", "abcd1234")
    doc.save(path)
    initial = ir.load_ir(path)
    first = initial.paragraphs[0]
    header = f"[{first.anchor_id} | {first.short_id} | Normal | hash:{first.text_hash}]"
    for anchor in (first.para_id, first.anchor_id, header):
        with pytest.raises(ir.AnchorConflictError, match="found 2"):
            ir.resolve_anchor(initial, anchor, first.text_hash)


def test_moved_duplicate_text_refuses_positional_write(tmp_path):
    path = tmp_path / "duplicate-text.docx"
    doc = Document()
    original = add_paragraph(doc, "same")
    original.runs[0].bold = True
    doc.save(path)
    initial = ir.load_ir(path)
    old = initial.paragraphs[0]
    assert ir.resolve_anchor(initial, old.anchor_id) is old

    replacement = add_paragraph(doc, "same")
    original._p.addprevious(replacement._p)
    doc.save(path)
    before = path.read_bytes()
    for anchor, expected in ((old.anchor_id, None), (old.short_id, old.text_hash)):
        with pytest.raises(ir.AnchorConflictError, match="ambiguous positional hash"):
            patch_ooxml.replace_text_in_paragraph(path, anchor, "same", "changed", expected_hash=expected)
        assert path.read_bytes() == before
    assert ir.resolve_anchor(ir.load_ir(path), old.short_id).index == 1


def test_generated_anchor_does_not_follow_paragraph_to_new_position(tmp_path):
    path = tmp_path / "moved.docx"
    doc = Document()
    first = add_paragraph(doc, "first")
    second = add_paragraph(doc, "second")
    doc.save(path)
    node = ir.load_ir(path).paragraphs[0]
    first._p.addprevious(second._p)
    doc.save(path)
    moved = ir.load_ir(path)
    with pytest.raises(ir.AnchorConflictError, match="found 0"):
        ir.resolve_anchor(moved, node.anchor_id)
    with pytest.raises(ir.AnchorConflictError, match="expected hash"):
        ir.resolve_anchor(moved, node.short_id, node.text_hash)


def test_changed_package_with_identical_size_and_mtime_invalidates_cache(tmp_path):
    path = tmp_path / "cached.docx"
    doc = Document()
    add_paragraph(doc, "OLD_CONTENT", "ABCD1234")
    packed = BytesIO()
    doc.save(packed)
    with ZipFile(packed) as source, ZipFile(path, "w", compression=ZIP_STORED) as target:
        for name in source.namelist():
            target.writestr(name, source.read(name))

    initial = ir.load_ir(path)
    assert ir.load_ir(path) is initial
    before = path.stat()
    with ZipFile(path) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    parts["word/document.xml"] = parts["word/document.xml"].replace(b"OLD_CONTENT", b"NEW_CONTENT")
    with ZipFile(path, "w", compression=ZIP_STORED) as target:
        for name, data in parts.items():
            target.writestr(name, data)
    os.utime(path, ns=(before.st_atime_ns, before.st_mtime_ns))
    after = path.stat()
    assert (after.st_mtime_ns, after.st_size) == (before.st_mtime_ns, before.st_size)

    updated = ir.load_ir(path)
    assert updated is not initial
    assert updated.paragraphs[0].text == "NEW_CONTENT"
    assert ir.load_ir(path) is updated
    assert ir.read_paragraph_runs(path, "p_ABCD1234")["runs"][0]["text"] == "NEW_CONTENT"

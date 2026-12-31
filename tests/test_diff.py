"""Regression tests using only generated DOCX documents."""

from hashlib import sha256
from io import BytesIO
from json import dumps, loads
from struct import pack
from unittest import TestCase
from zlib import compress, crc32

from docx import Document
from docx.oxml.ns import qn

from wordcli.diff import diff_documents, render_diff


def _docx(document):
    stream = BytesIO()
    document.save(stream)
    stream.seek(0)
    return stream


def _paragraphs(*texts):
    document = Document()
    for text in texts:
        document.add_paragraph(text)
    return document


def _png(red):
    def chunk(tag, data):
        return pack(">I", len(data)) + tag + data + pack(">I", crc32(tag + data))

    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", compress(bytes((0, red, 0, 0))))
        + chunk(b"IEND", b"")
    )


class DiffTest(TestCase):
    def test_unchanged_document(self):
        document = _paragraphs("相同内容")
        document.add_picture(BytesIO(_png(0)))
        result = diff_documents(_docx(document), _docx(document))
        self.assertEqual(result, {"changed": False, "changes": []})
        self.assertEqual(render_diff(result), "No changes.")

    def test_paragraph_insert_delete_and_edit_without_index_drift(self):
        before = _paragraphs("保留甲", "旧内容", "保留乙", "删除我", "保留丙")
        after = _paragraphs("新增", "保留甲", "新内容", "保留乙", "保留丙")
        result = diff_documents(_docx(before), _docx(after))
        self.assertTrue(result["changed"])
        self.assertEqual(loads(dumps(result)), result)
        self.assertEqual(result["changes"], [
            {"kind": "paragraph", "op": "insert", "before_location": None,
             "after_location": "P1", "before": None, "after": "新增"},
            {"kind": "paragraph", "op": "modify", "before_location": "P2",
             "after_location": "P3", "before": "旧内容", "after": "新内容"},
            {"kind": "paragraph", "op": "delete", "before_location": "P4",
             "after_location": None, "before": "删除我", "after": None},
        ])
        self.assertIn('modify paragraph P2 -> P3: "旧内容" -> "新内容"', render_diff(result))

    def test_shared_paragraph_id_anchors_edit_next_to_insertion(self):
        before = _paragraphs("旧内容", "保留")
        after = _paragraphs("新增", "完全重写", "保留")
        before.paragraphs[0]._p.set(qn("w14:paraId"), "F00DCAFE")
        after.paragraphs[1]._p.set(qn("w14:paraId"), "F00DCAFE")
        changes = diff_documents(_docx(before), _docx(after))["changes"]
        self.assertEqual([(item["op"], item["after_location"]) for item in changes],
                         [("insert", "P1"), ("modify", "P2")])
        self.assertEqual(changes[1]["before_location"], "P1")
        self.assertEqual(changes[1]["before"], "旧内容")

    def test_edit_next_to_insertion_or_deletion_without_paragraph_ids(self):
        before = _paragraphs("实验温度为 20 °C", "保留")
        after = _paragraphs("新增说明", "实验温度为 22 °C", "保留")
        forward = diff_documents(_docx(before), _docx(after))["changes"]
        reverse = diff_documents(_docx(after), _docx(before))["changes"]
        self.assertEqual([(item["op"], item["after"]) for item in forward],
                         [("insert", "新增说明"), ("modify", "实验温度为 22 °C")])
        self.assertEqual([(item["op"], item["before"]) for item in reverse],
                         [("delete", "新增说明"), ("modify", "实验温度为 22 °C")])

    def test_table_detects_cell_past_preview_and_handles_row_shift(self):
        before = Document()
        after = Document()
        old_table = before.add_table(rows=8, cols=2)
        new_table = after.add_table(rows=9, cols=2)
        new_table.cell(0, 0).paragraphs[0].add_run("新增行")
        for row in range(8):
            for col in range(2):
                text = f"{row + 1}/{col + 1}"
                old_table.cell(row, col).paragraphs[0].add_run(text)
                value = "更新" if (row, col) == (7, 1) else text
                new_table.cell(row + 1, col).paragraphs[0].add_run(value)
        result = diff_documents(_docx(before), _docx(after))
        self.assertEqual([item["op"] for item in result["changes"]], ["insert", "insert", "modify"])
        self.assertEqual(result["changes"][-1], {
            "kind": "cell", "op": "modify", "before_location": "T1 R8C2",
            "after_location": "T1 R9C2", "before": "8/2", "after": "更新",
        })
        self.assertIn("T1 R8C2 -> T1 R9C2", render_diff(result))

    def test_embedded_image_content_change_with_same_dimensions(self):
        old_bytes, new_bytes = _png(0), _png(255)
        before, after = Document(), Document()
        for document, data in ((before, old_bytes), (after, new_bytes)):
            cell = document.add_table(rows=1, cols=1).cell(0, 0)
            cell.paragraphs[0].add_run().add_picture(BytesIO(data))
        result = diff_documents(_docx(before), _docx(after))
        self.assertEqual(result["changes"], [{
            "kind": "image", "op": "modify", "before_location": "I1", "after_location": "I1",
            "before": sha256(old_bytes).hexdigest(), "after": sha256(new_bytes).hexdigest(),
        }])
        self.assertIn("modify image I1 -> I1", render_diff(result))

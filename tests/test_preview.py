"""Exercise the read, preview, apply, diff cycle on disposable files."""
import io
import json
import unittest
from contextlib import redirect_stdout, redirect_stderr
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from docx import Document

from wordcli import cli, ir


class PatchWorkflow(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "实验.docx"
        self.ops = self.path.with_suffix(".json")
        doc = Document()
        doc.add_heading("实验", 1)
        p = doc.add_paragraph()
        p.add_run("输入 ").bold = True
        p.add_run("532 nm").italic = True
        doc.add_table(rows=7, cols=2).cell(6, 1).text = "旧值"
        doc.save(self.path)
        self.original = self.path.read_bytes()
        node = ir.load_ir(self.path).paragraphs[1]
        self.items = [
            {"op": "replace", "id": node.anchor_id, "hash": node.text_hash,
             "old": "532", "new": "1064"},
            {"op": "table_set", "id": "T1", "cell": "B7", "value": "新值"},
        ]
        self.active = patch("wordcli.com_engine.is_open_in_word", return_value=False)
        self.live = self.active.start()
        self.addCleanup(self.active.stop)

    def command(self, args, code=0):
        out, err = io.StringIO(), io.StringIO()
        with redirect_stdout(out), redirect_stderr(err):
            actual = cli.main([*map(str, args), "--json"])
        self.assertEqual(actual, code, err.getvalue())
        return json.loads((err if code else out).getvalue())

    def run_patch(self, token=None, code=0):
        self.ops.write_text(json.dumps(self.items), encoding="utf-8")
        args = ["patch", self.path, "--ops", self.ops]
        if token:
            args.extend(["--apply", token])
        return self.command(args, code)

    def test_preview_apply_and_diff(self):
        result = self.run_patch()
        self.assertFalse(result["applied"])
        self.assertEqual(self.path.read_bytes(), self.original)
        self.assertIn("新值", json.dumps(result["changes"], ensure_ascii=False))
        self.assertTrue(self.run_patch(result["preview_token"])["applied"])
        doc = Document(self.path)
        self.assertTrue(doc.paragraphs[1].runs[0].bold)
        self.assertEqual(doc.paragraphs[1].text, "输入 1064 nm")
        self.assertEqual(doc.tables[0].cell(6, 1).text, "新值")
        old = self.path.with_name("旧.docx")
        old.write_bytes(self.original)
        self.assertTrue(self.command(["diff", old, self.path])["changed"])
        self.run_patch(result["preview_token"], 2)

    def test_bad_package_returns_structured_error(self):
        other = self.path.with_name("坏包.docx")
        other.write_bytes(b"not a package")
        error = self.command(["diff", self.path, other], 1)
        self.assertFalse(error["ok"])
        self.assertEqual(self.path.read_bytes(), self.original)

    def test_delete_cannot_discard_section_or_bookmark(self):
        from docx.oxml import OxmlElement

        for tag in ("w:sectPr", "w:bookmarkStart", "w:commentRangeEnd"):
            with self.subTest(tag=tag):
                doc = Document(io.BytesIO(self.original))
                node = doc.paragraphs[1]._p
                if tag == "w:sectPr":
                    node = node.get_or_add_pPr()
                node.append(OxmlElement(tag))
                doc.save(self.path)
                original = self.path.read_bytes()
                p = ir.load_ir(self.path).paragraphs[1]
                self.items = [{"op": "delete", "id": p.anchor_id, "hash": p.text_hash}]
                self.run_patch(code=3)
                self.assertEqual(self.path.read_bytes(), original)

    def test_insert_then_delete_a_plain_paragraph(self):
        p = ir.load_ir(self.path).paragraphs[1]
        self.items = [{"op": "insert", "after": p.anchor_id,
                       "hash": p.text_hash, "text": "新段落"}]
        self.run_patch(self.run_patch()["preview_token"])
        inserted = ir.load_ir(self.path).paragraphs[2]
        self.assertEqual(inserted.text, "新段落")
        self.items = [{"op": "delete", "id": inserted.anchor_id, "hash": inserted.text_hash}]
        self.run_patch(self.run_patch()["preview_token"])
        self.assertEqual(len(Document(self.path).paragraphs), 2)

    def test_move_markup_blocks_patch_without_losing_either_endpoint(self):
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        for tag in ("moveTo", "moveFrom", "moveFromRangeStart", "moveFromRangeEnd",
                    "moveToRangeStart", "moveToRangeEnd", "rPrChange", "pPrChange"):
            with self.subTest(tag=tag):
                doc = Document(io.BytesIO(self.original))
                for paragraph, name in zip(doc.paragraphs, ("moveFrom", tag)):
                    marker = OxmlElement("w:" + name)
                    marker.set(qn("w:id"), "8")
                    if name in {"moveTo", "moveFrom"}:
                        run = OxmlElement("w:r")
                        run.text = "Moved content"
                        marker.append(run)
                    paragraph._p.append(marker)
                doc.save(self.path)
                original = self.path.read_bytes()
                p = ir.load_ir(self.path).paragraphs[1]
                self.items = [{"op": "delete", "id": p.anchor_id, "hash": p.text_hash}]
                self.run_patch(code=3)
                self.assertTrue(p.protection.has_tracked_changes)
                self.assertEqual(self.path.read_bytes(), original)

    def test_stale_data_and_changed_operations(self):
        token = self.run_patch()["preview_token"]
        self.items[1]["value"] = "另一个改动"
        self.run_patch(token, 2)
        self.assertEqual(self.path.read_bytes(), self.original)
        self.items[1]["value"] = "新值"
        doc = Document(self.path)
        doc.add_paragraph("人工编辑")
        doc.save(self.path)
        edited = self.path.read_bytes()
        self.run_patch(token, 2)
        self.assertEqual(self.path.read_bytes(), edited)

    def test_block_unsafe_or_incomplete_operations(self):
        self.live.return_value = True
        self.run_patch(code=1)
        self.live.return_value = False
        self.items[1]["cell"] = "Z99"
        self.run_patch(code=1)
        self.items[0].pop("hash")
        self.run_patch(code=1)
        self.assertEqual(self.path.read_bytes(), self.original)

    def test_multiline_cell_is_not_silently_partially_updated(self):
        doc = Document(self.path)
        doc.tables[0].cell(6, 1).add_paragraph("保留")
        doc.save(self.path)
        original = self.path.read_bytes()
        self.run_patch(code=1)
        self.assertEqual(self.path.read_bytes(), original)

    def test_concurrent_change_during_prepare(self):
        from wordcli import patch_ooxml

        token = self.run_patch()["preview_token"]
        apply = patch_ooxml.apply_batch

        def competing_save(*args):
            result = apply(*args)
            doc = Document(self.path)
            doc.add_paragraph("外部写入")
            doc.save(self.path)
            return result

        with patch.object(patch_ooxml, "apply_batch", side_effect=competing_save):
            self.run_patch(token, 2)
        self.assertEqual(Document(self.path).paragraphs[-1].text, "外部写入")

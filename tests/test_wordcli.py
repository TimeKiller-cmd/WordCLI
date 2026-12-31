"""Exercise WordCLI with isolated, generated DOCX and PDF inputs."""

import io
import json
import os
import subprocess
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from hashlib import sha256
from pathlib import Path
from unittest.mock import patch

import pymupdf as fitz
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, RGBColor
from docx.text.paragraph import Paragraph

from wordcli import cli, com_engine, ir, patch_ooxml, wordgit_bridge


PARA_ID = qn("w14:paraId")
BODY_ID = "ABCD0002"
RED = RGBColor(255, 0, 0)


def text_hash(text):
    return sha256(text.encode("utf-8")).hexdigest()[:8]


def append_xml(parent, tag, text=None, **attributes):
    element = OxmlElement(tag)
    if text is not None:
        element.text = text
    for key, value in attributes.items():
        element.set(qn(f"w:{key}"), value)
    parent.append(element)
    return element


class WordCLITest(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory(prefix="wordcli-tests-")
        self.addCleanup(directory.cleanup)
        self.tmp_path = Path(directory.name)
        self.docx = self.tmp_path / "fixture.docx"
        self.pdf = self.tmp_path / "fixture.pdf"

    def make_docx(self):
        doc = Document()
        doc.add_heading("Overview", level=1)._p.set(PARA_ID, "ABCD0001")
        doc.add_heading("Details", level=2)
        body = doc.add_paragraph()
        body._p.set(PARA_ID, BODY_ID)
        body.add_run("left Need").bold = True
        body.add_run("le right").font.color.rgb = RED

        zotero = doc.add_paragraph("Citation: ")
        for kind, text in (("begin", None), ("separate", None), ("end", None)):
            append_xml(zotero.add_run()._r, "w:fldChar", fldCharType=kind)
            if kind == "begin":
                append_xml(zotero.add_run()._r, "w:instrText", " ADDIN ZOTERO_ITEM ")
            if kind == "separate":
                zotero.add_run("Cited source")

        math = append_xml(doc.add_paragraph("Equation: ")._p, "m:oMath")
        append_xml(append_xml(math, "m:r"), "m:t", "x+y")
        hyperlink = append_xml(doc.add_paragraph("Link: ")._p, "w:hyperlink", anchor="target")
        append_xml(append_xml(hyperlink, "w:r"), "w:t", "Linked label")
        revision = append_xml(doc.add_paragraph("Revision: ")._p, "w:ins", id="1", author="Fixture")
        append_xml(append_xml(revision, "w:r"), "w:t", "Inserted text")

        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).merge(table.cell(0, 1)).paragraphs[0].add_run("Merged header")
        cell_paragraph = table.cell(1, 1).paragraphs[0]
        run = cell_paragraph.add_run("Cell ")
        run.bold = True
        run.font.color.rgb = RED
        cell_paragraph.add_run("needle").italic = True

        pixmap = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 4, 3), False)
        pixmap.clear_with(255)
        picture = doc.add_paragraph()
        picture.add_run().add_picture(io.BytesIO(pixmap.tobytes("png")), width=Cm(2), height=Cm(1.5))
        doc.add_heading("Other", level=1)
        doc.add_paragraph("Other section body")
        doc.save(self.docx)

    def make_pdf(self):
        with fitz.open() as pdf:
            pdf.new_page(width=200, height=160).insert_text((10, 25), "Synthetic body text")
            pdf.new_page(width=200, height=160)
            pdf.new_page(width=200, height=160).insert_text((10, 25), "Short tail")
            pdf.save(self.pdf)

    def assert_no_save_temps(self):
        self.assertEqual(list(self.tmp_path.glob(".wordcli_tmp_*")), [])

    def test_load_ir_structure_and_protection(self):
        self.make_docx()
        document = ir.load_ir(self.docx)
        overview, details, body, zotero, math, link, revision, picture, other, _ = document.paragraphs
        self.assertEqual(
            [(node.text, node.heading_level, node.section) for node in (overview, details, other)],
            [("Overview", 1, "Overview"), ("Details", 2, "Overview / Details"), ("Other", 1, "Other")],
        )
        self.assertEqual(body.section, "Overview / Details")
        self.assertIsNone(body.heading_level)
        self.assertEqual(body.para_id, BODY_ID)
        self.assertEqual(body.anchor_id, f"p_{BODY_ID}")
        self.assertEqual(body.text, "left Needle right")
        self.assertEqual(body.text_hash, text_hash("left Needle right"))
        self.assertFalse(body.protection.any_protected)
        for node, names in (
            (zotero, {"has_field", "has_zotero"}), (math, {"has_math"}),
            (link, {"has_hyperlink"}), (revision, {"has_tracked_changes"}),
            (picture, {"has_drawing"}),
        ):
            with self.subTest(anchor=node.short_id):
                self.assertEqual({key for key, value in node.protection.to_dict().items() if value}, names)
        table, = document.tables
        self.assertEqual((table.table_id, table.section, table.rows, table.cols), ("T1", body.section, 2, 2))
        self.assertTrue(table.has_merged_cells)
        self.assertEqual(table.preview_rows, [["Merged header", "Merged header"], ["", "Cell needle"]])
        image, = document.images
        self.assertEqual((image.image_id, image.paragraph_anchor, image.section),
                         ("IMG1", picture.anchor_id, body.section))
        self.assertAlmostEqual(image.width_cm, 2)
        self.assertAlmostEqual(image.height_cm, 1.5)

    def test_ir_cache_hit_and_invalidation(self):
        self.make_docx()
        first = ir.load_ir(self.docx)
        self.assertIs(ir.load_ir(self.docx), first)
        doc = Document(self.docx)
        doc.add_paragraph("Changed on disk")
        doc.save(self.docx)
        timestamp = self.docx.stat()
        os.utime(self.docx, ns=(timestamp.st_atime_ns, first.mtime_ns + 2_000_000_000))
        updated = ir.load_ir(self.docx)
        self.assertIsNot(updated, first)
        self.assertEqual(updated.paragraphs[-1].text, "Changed on disk")
        self.assertIs(ir.load_ir(self.docx), updated)

    def test_resolve_anchor_aliases_and_conflicts(self):
        self.make_docx()
        document = ir.load_ir(self.docx)
        body = document.paragraphs[2]
        self.assertEqual(body.short_id, "P3")
        for anchor in (BODY_ID.lower(), f"p_{BODY_ID}", "P3"):
            with self.subTest(anchor=anchor):
                self.assertIs(ir.resolve_anchor(document, anchor, body.text_hash), body)
        with self.assertRaisesRegex(ir.AnchorConflictError, "found 0"):
            ir.resolve_anchor(document, "missing")
        with self.assertRaisesRegex(ir.AnchorConflictError, "expected hash"):
            ir.resolve_anchor(document, BODY_ID, "00000000")

    def test_ir_views(self):
        self.make_docx()
        document = ir.load_ir(self.docx)
        outline = ir.render_outline(document)
        for line in ("# fixture.docx", "- Overview (1 paragraph(s))", "  - Details (7 paragraph(s))",
                     "- T1: 2x2 — Overview / Details", "## Images"):
            self.assertIn(line, outline.splitlines())
        full = ir.render_markdown_view(document)
        section = ir.render_markdown_view(document, section="overview / details")
        anchor = ir.render_markdown_view(document, anchor="P3")
        table = ir.render_markdown_view(document, table_id="t1")
        self.assertEqual(anchor, f"[p_{BODY_ID} | P3 | Normal | hash:{text_hash('left Needle right')}] left Needle right")
        self.assertEqual(table.splitlines(), ["[T1 | 2x2 | merged]", "| Merged header | Merged header |",
                                             "| --- | --- |", "|  | Cell needle |"])
        for view in (full, section):
            self.assertIn(anchor, view)
            self.assertIn(table, view)
            self.assertIn("[PROTECTED:zotero]", view)
        self.assertIn("Other section body", full)
        self.assertNotIn("Other section body", section)

    def test_search_ir_paragraph_and_table_cell(self):
        self.make_docx()
        document = ir.load_ir(self.docx)
        paragraph = dict(kind="paragraph", anchor_id=f"p_{BODY_ID}", short_id="P3", section="Overview / Details",
                         text="left Needle right", text_hash=text_hash("left Needle right"))
        cell = dict(kind="table_cell", anchor_id="T1", table_id="T1", cell="B2", section="Overview / Details",
                    text="Cell needle", text_hash=text_hash("Cell needle"))
        self.assertEqual(ir.search_ir(document, "needle"), [paragraph, cell])
        self.assertEqual(ir.search_ir(document, "needle", case_sensitive=True), [cell])

    def test_cross_run_replace_preserves_formatting(self):
        self.make_docx()
        descriptor = Paragraph.text

        def reject_setter(paragraph, value):
            self.fail("Replacement must not assign Paragraph.text")

        with patch.object(Paragraph, "text", descriptor.setter(reject_setter)):
            result = patch_ooxml.replace_text_in_paragraph(
                self.docx, BODY_ID, "Needle", "thread", expected_hash=text_hash("left Needle right"),
            )
        self.assertEqual({key: value for key, value in result.items() if key != "diff"}, dict(
            ok=True, mode="ooxml", anchor_id=f"p_{BODY_ID}", replacements=1,
            before_text="left Needle right", after_text="left thread right",
            old_hash=text_hash("left Needle right"), new_hash=text_hash("left thread right"),
            new_text_hash=text_hash("left thread right"),
            applied_style={"color": None, "bold": None, "italic": None},
        ))
        self.assertIn("+left thread right", result["diff"])
        first, second = Document(self.docx).paragraphs[2].runs
        self.assertEqual((first.text, second.text), ("left thread", " right"))
        self.assertTrue(first.bold)
        self.assertEqual(second.font.color.rgb, RED)
        self.assert_no_save_temps()

    def test_protected_overlaps_leave_file_unchanged(self):
        self.make_docx()
        original = self.docx.read_bytes()
        for anchor, old in (("P4", "Cited source"), ("P4", "ADDIN ZOTERO"),
                            ("P5", "x+y"), ("P6", "Linked label"), ("P7", "Inserted text")):
            with self.subTest(anchor=anchor, old=old):
                with self.assertRaises(ir.ProtectedContentError):
                    patch_ooxml.replace_text_in_paragraph(self.docx, anchor, old, "blocked")
                self.assertEqual(self.docx.read_bytes(), original)
                self.assert_no_save_temps()

    def test_duplicate_requires_replace_all(self):
        doc = Document()
        doc.add_paragraph("repeat / repeat")._p.set(PARA_ID, BODY_ID)
        doc.save(self.docx)
        original = self.docx.read_bytes()
        with self.assertRaisesRegex(ir.AnchorConflictError, "2 occurrences"):
            patch_ooxml.replace_text_in_paragraph(self.docx, BODY_ID, "repeat", "once")
        self.assertEqual(self.docx.read_bytes(), original)
        result = patch_ooxml.replace_text_in_paragraph(self.docx, BODY_ID, "repeat", "once", replace_all=True)
        self.assertEqual(result["replacements"], 2)
        self.assertEqual(Document(self.docx).paragraphs[0].text, "once / once")
        self.assert_no_save_temps()

    def test_insert_inherits_style_and_keeps_existing_ids(self):
        self.make_docx()
        original = [(node.text, node._p.get(PARA_ID)) for node in Document(self.docx).paragraphs]
        generated_ids = set()
        for position in ("after", "before"):
            with self.subTest(position=position):
                result = patch_ooxml.insert_paragraph(self.docx, text=position, **{position: "ABCD0001"})
                new_id = result["para_id"]
                self.assertRegex(new_id, r"^[0-9A-Fa-f]{8}$")
                self.assertNotIn(new_id, generated_ids | {value for _, value in original})
                generated_ids.add(new_id)
                self.assertEqual(result, dict(ok=True, mode="ooxml", new_anchor_id=f"p_{new_id}",
                                             para_id=new_id, inserted_relative_to="p_ABCD0001",
                                             position=position, text=position,
                                             new_text_hash=text_hash(position)))
                paragraphs = Document(self.docx).paragraphs
                heading_index = next(index for index, node in enumerate(paragraphs) if node.text == "Overview")
                inserted = paragraphs[heading_index + (1 if position == "after" else -1)]
                self.assertEqual((inserted.text, inserted.style.name, inserted._p.get(PARA_ID)),
                                 (position, "Normal", new_id))
                self.assertEqual([(node.text, node._p.get(PARA_ID)) for node in paragraphs
                                  if node._p.get(PARA_ID) not in generated_ids], original)
                self.assert_no_save_temps()

    def test_table_get_set_preserves_run_formatting(self):
        self.make_docx()
        cells = [["Merged header", "Merged header"], ["", "Cell needle"]]
        expected = dict(ok=True, mode="ooxml", table_id="T1", rows=2, cols=2, cells=cells)
        self.assertEqual(patch_ooxml.table_get(self.docx, "T1"), expected)
        for ref, value in (("B2", "First value"), ("R2C2", "Second value")):
            with self.subTest(ref=ref):
                self.assertEqual(patch_ooxml.table_set(self.docx, "T1", ref, value), dict(
                    ok=True, mode="ooxml", table_id="T1", cell=ref,
                    before_value=cells[1][1], after_value=value,
                ))
                cells[1][1] = value
                self.assertEqual(patch_ooxml.table_get(self.docx, "T1"), expected)
                first, second = Document(self.docx).tables[0].cell(1, 1).paragraphs[0].runs
                self.assertEqual(first.text, value)
                self.assertTrue(first.bold)
                self.assertEqual(first.font.color.rgb, RED)
                self.assertTrue(second.italic)
                self.assert_no_save_temps()

    def test_atomic_save_failure_preserves_original_and_cleans_up(self):
        self.make_docx()
        original = self.docx.read_bytes()
        with patch.object(patch_ooxml.os, "replace", side_effect=PermissionError("fixture locked")):
            with self.assertRaisesRegex(PermissionError, "fixture locked"):
                patch_ooxml.replace_text_in_paragraph(self.docx, BODY_ID, "Needle", "thread")
        self.assertEqual(self.docx.read_bytes(), original)
        self.assert_no_save_temps()

    def test_parse_page_spec(self):
        for spec, maximum, expected in (("1,3,5-7", 7, [1, 3, 5, 6, 7]), ("all", 3, [1, 2, 3]),
                                        ("3,0,1-2,2,9", 3, [1, 2, 3])):
            with self.subTest(spec=spec):
                self.assertEqual(com_engine.parse_page_spec(spec, maximum), expected)
        with self.assertRaisesRegex(ValueError, "Reversed page range"):
            com_engine.parse_page_spec("7-5", 7)

    def test_layout_and_render_from_pdf(self):
        self.make_docx()
        self.make_pdf()
        out = self.tmp_path / "rendered"
        with patch.object(com_engine, "export_pdf_via_word", side_effect=AssertionError("No Word export")):
            layout = com_engine.layout_check(self.docx, pdf_path=self.pdf)
            result = com_engine.render_pages(self.docx, "1,3", out, dpi=72, pdf_path=self.pdf)
        self.assertTrue(layout["ok"])
        self.assertEqual(layout["page_count"], 3)
        self.assertEqual(layout["blank_pages"], [2])
        self.assertIs(layout["sparse_tail_page"], True)
        self.assertEqual(layout["warnings"], ["Blank pages: 2", "Sparse last page: 3"])
        self.assertEqual(layout["overflow_images"], [])
        self.assertEqual(layout["pages_summary"], [
            dict(page=index, char_count=count, image_count=0, width_pt=200, height_pt=160)
            for index, count in enumerate((17, 0, 9), start=1)
        ])
        self.assert_rendered(result, out, [1, 3])

    def assert_rendered(self, result, out, pages):
        files = [out / f"page-{number}.png" for number in pages]
        self.assertEqual(result, dict(ok=True, page_count=3, rendered_pages=pages, files=list(map(str, files))))
        self.assertEqual(set(out.iterdir()), set(files))
        for path in files:
            self.assertEqual(path.read_bytes()[:8], b"\x89PNG\r\n\x1a\n")
            pixmap = fitz.Pixmap(str(path))
            self.assertEqual((pixmap.width, pixmap.height), (200, 160))

    def test_wordgit_override_and_mock_commands(self):
        self.make_docx()
        binary = self.tmp_path / "wordgit.exe"
        binary.touch()
        cases = (
            (wordgit_bridge.wordgit_status, (), ["status"], [], 0),
            (wordgit_bridge.wordgit_log, (), ["log"], [], 1),
            (wordgit_bridge.wordgit_commit, ("Fixture message", "Fixture Author"), ["commit"],
             ["-m", "Fixture message", "--author", "Fixture Author"], 0),
        )
        with patch.dict(os.environ, {"WORDGIT_BIN": str(binary)}):
            self.assertEqual(wordgit_bridge.find_wordgit_bin(), binary.resolve())
            for function, args, subcommand, options, code in cases:
                with self.subTest(command=subcommand), patch.object(wordgit_bridge.subprocess, "run") as run:
                    command = [str(binary.resolve()), *subcommand, str(self.docx.resolve()), *options]
                    run.return_value = subprocess.CompletedProcess(command, code, " output\n", " detail\n")
                    res = function(self.docx, *args)
                    for key, value in dict(ok=code == 0, returncode=code, command=command,
                                           stdout="output", stderr="detail").items():
                        self.assertEqual(res[key], value)
                    run.assert_called_once_with(command, capture_output=True, text=True, encoding="utf-8",
                                                errors="replace", env=None, timeout=30)

    def run_cli(self, *args, expected_code=0, json_output=True):
        stdout, stderr = io.StringIO(), io.StringIO()
        argv = [str(arg) for arg in args] + (["--json"] if json_output else [])
        with redirect_stdout(stdout), redirect_stderr(stderr):
            code = cli.main(argv)
        self.assertEqual(code, expected_code, stderr.getvalue())
        if expected_code:
            self.assertEqual(stdout.getvalue(), "")
            return json.loads(stderr.getvalue())
        self.assertEqual(stderr.getvalue(), "")
        return json.loads(stdout.getvalue()) if json_output else stdout.getvalue()

    def test_cli_outline_read_search(self):
        self.make_docx()
        outline_data = self.run_cli("outline", self.docx)
        self.assertTrue(outline_data["ok"])
        self.assertIn("Details", [h["text"] for h in outline_data["headings"]])
        self.assertIn("  - Details", self.run_cli("outline", self.docx, json_output=False))
        section = self.run_cli("read", self.docx, "--section", "Details", json_output=False)
        self.assertIn("left Needle right", section)
        self.assertIn("Cell needle", section)
        self.assertNotIn("Other section body", section)
        section_data = self.run_cli("read", self.docx, "--section", "Details")
        self.assertTrue(section_data["ok"])
        self.assertTrue(any(p["anchor_id"] == f"p_{BODY_ID}" for p in section_data["paragraphs"]))
        hits = self.run_cli("search", self.docx, "needle")
        self.assertEqual([(hit["kind"], hit["anchor_id"]) for hit in hits],
                         [("paragraph", f"p_{BODY_ID}"), ("table_cell", "T1")])
        self.assertEqual(hits[1]["cell"], "B2")

    def test_cli_replace_success_and_refusals(self):
        self.make_docx()
        args = ("replace", self.docx, "--mode", "ooxml")
        original = self.docx.read_bytes()
        for anchor, old, expected_hash, exit_code, error_type in (
            (BODY_ID, "Needle", "00000000", 2, "AnchorConflictError"),
            ("P4", "Cited source", text_hash("Citation: Cited source"), 3, "ProtectedContentError"),
        ):
            with self.subTest(error_type=error_type):
                error = self.run_cli(*args, "--id", anchor, "--old", old, "--new", "changed",
                                     "--hash", expected_hash, expected_code=exit_code)
                self.assertIs(error["ok"], False)
                self.assertEqual(error["error_type"], error_type)
                self.assertEqual(self.docx.read_bytes(), original)
        result = self.run_cli(*args, "--id", BODY_ID, "--old", "Needle", "--new", "thread",
                              "--hash", text_hash("left Needle right"))
        self.assertEqual(result["after_text"], "left thread right")
        self.assertEqual(Document(self.docx).paragraphs[2].text, "left thread right")
        self.assert_no_save_temps()

    def test_cli_insert_and_table_get_set(self):
        self.make_docx()
        inserted = self.run_cli("insert", self.docx, "--after", BODY_ID, "--text", "New paragraph")
        paragraph = Document(self.docx).paragraphs[3]
        self.assertEqual((paragraph.text, paragraph._p.get(PARA_ID)), ("New paragraph", inserted["para_id"]))
        get_args = ("table", "get", self.docx, "--id", "T1")
        self.assertEqual(self.run_cli(*get_args)["cells"][1][1], "Cell needle")
        updated = self.run_cli("table", "set", self.docx, "--id", "T1", "--cell", "B2", "--value", "Updated")
        self.assertEqual((updated["before_value"], updated["after_value"]), ("Cell needle", "Updated"))
        self.assertEqual(self.run_cli(*get_args)["cells"][1][1], "Updated")
        self.assert_no_save_temps()

    def test_cli_layout_and_render_from_pdf(self):
        self.make_docx()
        self.make_pdf()
        out = self.tmp_path / "cli-rendered"
        with patch.object(com_engine, "export_pdf_via_word", side_effect=AssertionError("No Word export")):
            layout = self.run_cli("layout", "check", self.docx, "--pdf", self.pdf)
            rendered = self.run_cli("render", self.docx, "--pdf", self.pdf, "--pages", "2",
                                    "--out", out, "--dpi", "72")
        self.assertEqual(layout["blank_pages"], [2])
        self.assertIs(layout["sparse_tail_page"], True)
        self.assert_rendered(rendered, out, [2])

    def test_replace_with_color_and_bold_splits_run_cleanly(self):
        self.make_docx()
        result = self.run_cli(
            "replace", self.docx, "--mode", "ooxml", "--id", BODY_ID,
            "--old", "Needle", "--new", "ALERT", "--color", "#C00000", "--bold",
        )
        self.assertTrue(result["ok"])
        para = Document(self.docx).paragraphs[2]
        self.assertEqual(para.text, "left ALERT right")
        styled = [r for r in para.runs if r.text == "ALERT"]
        self.assertEqual(len(styled), 1)
        self.assertTrue(styled[0].bold)
        self.assertEqual(str(styled[0].font.color.rgb), "C00000")
        self.assert_no_save_temps()

    def test_image_insert_centers_with_zero_first_line_indent(self):
        self.make_docx()
        from PIL import Image
        img_path = self.tmp_path / "sample.png"
        Image.new("RGB", (200, 100), (10, 80, 160)).save(img_path)
        result = self.run_cli(
            "image", "insert", self.docx, "--mode", "ooxml",
            "--after", BODY_ID, "--file", img_path, "--width-cm", "8.0",
            "--caption", "Fig 1 Test",
        )
        self.assertTrue(result["ok"])
        self.assertIsNotNone(result["image_anchor_id"])
        self.assertIsNotNone(result["caption_anchor_id"])
        loaded = ir.load_ir(self.docx, use_cache=False)
        self.assertGreaterEqual(len(loaded.images), 2)
        doc = Document(self.docx)
        cap_p = next(p for p in doc.paragraphs if p.text == "Fig 1 Test")
        ind = cap_p._p.find(qn("w:pPr") + "/" + qn("w:ind"))
        self.assertIsNotNone(ind)
        self.assertEqual(ind.get(qn("w:firstLine")), "0")
        self.assertEqual(ind.get(qn("w:firstLineChars")), "0")
        self.assert_no_save_temps()

    def test_cli_git_commit_blocks_unsaved_word_doc(self):
        self.make_docx()
        with patch.object(com_engine, "is_doc_saved_in_word", return_value=False):
            err = self.run_cli("git", "commit", self.docx, "-m", "msg", expected_code=1)
        self.assertFalse(err["ok"])
        self.assertIn("unsaved edits", err["error"])

    def test_style_profiles_and_check_detects_empty_heading(self):
        profiles = self.run_cli("style", "profiles")
        self.assertTrue(profiles["ok"])
        names = {p["name"] for p in profiles["profiles"]}
        self.assertTrue({"daily", "thesis"}.issubset(names))

        doc = Document()
        doc.add_heading("", level=3)
        doc.add_paragraph("Body")
        doc.save(self.docx)
        stdout, stderr = io.StringIO(), io.StringIO()
        with redirect_stdout(stdout), redirect_stderr(stderr):
            code = cli.main(["style", "check", str(self.docx), "--profile", "daily", "--json"])
        self.assertEqual(code, 1)
        res = json.loads(stdout.getvalue())
        self.assertFalse(res["ok"])
        self.assertTrue(any(i["category"] == "heading" for i in res["issues"]))
        self.assertTrue(any(i["category"] == "page" for i in res["issues"]))

    def test_chinese_normal_style_caption_detection(self):
        doc = Document()
        doc.add_paragraph("表 2-1 关键参数")
        t = doc.add_table(rows=1, cols=2)
        t.cell(0, 0).text = "A"
        pixmap = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 4, 3), False)
        pixmap.clear_with(255)
        pic = doc.add_paragraph()
        pic.add_run().add_picture(io.BytesIO(pixmap.tobytes("png")), width=Cm(2))
        doc.add_paragraph("图 1\u3000供电、阈值与输出接口")
        doc.save(self.docx)
        loaded = ir.load_ir(self.docx, use_cache=False)
        self.assertEqual(loaded.tables[0].caption, "表 2-1 关键参数")
        self.assertEqual(loaded.images[0].caption, "图 1\u3000供电、阈值与输出接口")

    def test_cli_no_bold_delete_and_atomic_batch(self):
        self.make_docx()
        # Clear bold on a bold run via --no-bold
        res = self.run_cli(
            "replace", self.docx, "--mode", "ooxml", "--id", BODY_ID,
            "--old", "left", "--new", "LEFT", "--no-bold",
        )
        self.assertTrue(res["ok"])
        para = Document(self.docx).paragraphs[2]
        r_left = next(r for r in para.runs if r.text == "LEFT")
        self.assertFalse(r_left.bold)

        # Delete protected Zotero paragraph must fail with exit code 3
        z_node = next(p for p in ir.load_ir(self.docx, use_cache=False).paragraphs if p.protection.has_zotero)
        self.run_cli("delete", self.docx, "--mode", "ooxml", "--id", z_node.anchor_id, expected_code=3)

        # Delete plain paragraph succeeds
        tail = ir.load_ir(self.docx, use_cache=False).paragraphs[-1]
        deleted = self.run_cli("delete", self.docx, "--mode", "ooxml", "--id", tail.anchor_id, "--hash", tail.text_hash)
        self.assertTrue(deleted["ok"])
        self.assertNotIn(tail.text, [p.text for p in Document(self.docx).paragraphs])

        # Atomic batch success
        ops_file = self.tmp_path / "ops.json"
        ops_file.write_text(json.dumps([
            {"op": "replace", "id": BODY_ID, "old": "LEFT", "new": "BATCHED"},
            {"op": "table_set", "id": "T1", "cell": "B2", "value": "BatchCell"},
        ]), encoding="utf-8")
        batch_res = self.run_cli("batch", self.docx, "--mode", "ooxml", "--ops", ops_file)
        self.assertTrue(batch_res["ok"])
        self.assertEqual(batch_res["count"], 2)
        self.assertEqual(patch_ooxml.table_get(self.docx, "T1")["cells"][1][1], "BatchCell")

        # Atomic batch failure leaves file completely untouched
        before_bytes = self.docx.read_bytes()
        bad_ops = self.tmp_path / "bad_ops.json"
        bad_ops.write_text(json.dumps([
            {"op": "table_set", "id": "T1", "cell": "B2", "value": "ShouldRollback"},
            {"op": "replace", "id": "p_NONEXISTENT", "old": "x", "new": "y"},
        ]), encoding="utf-8")
        self.run_cli("batch", self.docx, "--mode", "ooxml", "--ops", bad_ops, expected_code=2)
        self.assertEqual(self.docx.read_bytes(), before_bytes)

    def test_cli_build_daily_and_thesis_pass_style_check(self):
        md = self.tmp_path / "draft.md"
        md.write_text("# 第一章 绪论\n\n这是正文，包含 **加粗** 与 *斜体*。\n\n## 1.1 参数表\n\n| 参数 | 指标 |\n| --- | --- |\n| 波长 | 532 nm |\n", encoding="utf-8")
        for profile in ("daily", "thesis"):
            out = self.tmp_path / f"{profile}.docx"
            built = self.run_cli("build", md, "--out", out, "--profile", profile)
            self.assertTrue(built["ok"])
            self.assertEqual(built["profile"], profile)
            audit = self.run_cli("style", "check", out, "--profile", profile)
            self.assertEqual((audit["ok"], audit["errors"], audit["warnings"]), (True, 0, 0))

    def test_com_fast_layout_check_detects_orphans_splits_and_tables(self):
        class FakeInlineShapes:
            def __init__(self, count): self.Count = count

        class FakeRange:
            def __init__(self, text, page, in_table=False, shapes=0, end_page=None):
                self.Text = text
                self._page = page
                self._end_page = page if end_page is None else end_page
                self._in_table = in_table
                self.InlineShapes = FakeInlineShapes(shapes)

            @property
            def Duplicate(self):
                return FakeRange(self.Text, self._page, self._in_table, self.InlineShapes.Count, self._end_page)

            def Collapse(self, direction):
                if direction == 0:
                    self._page = self._end_page

            def Information(self, code):
                if code == 12: return self._in_table
                if code == 3: return self._page
                return 0

        class FakePara:
            def __init__(self, text, outline, page, shapes=0):
                self.OutlineLevel = outline
                self.Range = FakeRange(text + "\r", page, False, shapes)

        class FakeRow:
            def __init__(self, fmt): self.HeadingFormat = fmt

        class FakeRows:
            def __init__(self, fmt): self._row = FakeRow(fmt)
            def __call__(self, idx): return self._row

        class FakeTable:
            def __init__(self, start_p, end_p, hdr_fmt):
                self.Range = FakeRange("", start_p, True, 0, end_p)
                self.Rows = FakeRows(hdr_fmt)

        class FakeTables:
            def __init__(self, items): self._items = items
            @property
            def Count(self): return len(self._items)
            def __call__(self, idx): return self._items[idx - 1]

        class FakeDoc:
            def __init__(self):
                self.Paragraphs = [
                    FakePara("2.1 孤立标题", 2, page=1),
                    FakePara("紧随其后的正文跑到了下一页。", 10, page=2),
                    FakePara("", 10, page=2, shapes=1),
                    FakePara("图 1 分页跑偏的图题", 10, page=3),
                ]
                self.Tables = FakeTables([FakeTable(3, 4, 0)])
            def Repaginate(self): pass
            def ComputeStatistics(self, code): return 4

        result = com_engine._inspect_com_layout(FakeDoc())
        self.assertTrue(result["ok"])
        self.assertEqual(result["page_count"], 4)
        self.assertEqual(len(result["orphan_headings"]), 1)
        self.assertEqual(len(result["split_captions"]), 1)
        self.assertEqual(len(result["cross_page_tables"]), 1)
        self.assertFalse(result["cross_page_tables"][0]["repeats_header"])
        self.assertEqual(len(result["warnings"]), 3)

    def test_cli_layout_fix_repairs_tables_headings_and_images(self):
        from PIL import Image

        self.make_docx()
        # Insert an image paragraph with bad alignment & first-line indent
        img_path = self.tmp_path / "img.png"
        Image.new("RGB", (40, 20), "red").save(img_path)
        self.run_cli("image", "insert", self.docx, "--mode", "ooxml", "--after", BODY_ID, "--file", img_path)
        doc = Document(self.docx)
        img_para = next(p for p in doc.paragraphs if not p.text.strip() and list(p._p.iter(qn("w:drawing"))))
        img_para.alignment = 0  # left
        ind = img_para._p.get_or_add_pPr().get_or_add_ind()
        ind.set(qn("w:firstLine"), "420")
        doc.save(self.docx)

        res = self.run_cli("layout", "fix", self.docx)
        self.assertTrue(res["ok"])
        self.assertGreaterEqual(res["tables_fixed"], 1)
        self.assertGreaterEqual(res["headings_fixed"], 1)
        self.assertGreaterEqual(res["images_fixed"], 1)

        reloaded = Document(self.docx)
        t0 = reloaded.tables[0]
        self.assertIsNotNone(t0.rows[0]._tr.find(f"{qn('w:trPr')}/{qn('w:tblHeader')}"))
        for row in t0.rows:
            self.assertIsNotNone(row._tr.find(f"{qn('w:trPr')}/{qn('w:cantSplit')}"))
        h1 = reloaded.paragraphs[0]
        self.assertIsNotNone(h1._p.find(f"{qn('w:pPr')}/{qn('w:keepNext')}"))
        img_after = next(p for p in reloaded.paragraphs if not p.text.strip() and list(p._p.iter(qn("w:drawing"))))
        self.assertEqual(img_after.alignment, 1)  # CENTER
        self.assertEqual(img_after._p.find(f"{qn('w:pPr')}/{qn('w:ind')}").get(qn("w:firstLine")), "0")

    def test_cli_table_add_del_and_import_csv(self):
        self.make_docx()
        added = self.run_cli("table", "add-row", self.docx, "--id", "T1", "--values", '["V3","30"]')
        self.assertTrue(added["ok"])
        self.assertEqual(added["rows"], 3)

        added2 = self.run_cli("table", "add-row", self.docx, "--id", "T1", "--values", "V2.5,25", "--index", "2")
        self.assertEqual(added2["rows"], 4)
        self.assertEqual(patch_ooxml.table_get(self.docx, "T1")["cells"][1], ["V2.5", "25"])

        deleted = self.run_cli("table", "del-row", self.docx, "--id", "T1", "--row", "2")
        self.assertTrue(deleted["ok"])
        self.assertEqual(deleted["rows"], 3)

        csv_file = self.tmp_path / "data.csv"
        csv_file.write_text("M1,100\nM2,200\n", encoding="utf-8-sig")
        imp = self.run_cli("table", "import-csv", self.docx, "--id", "T1", "--csv", csv_file, "--replace-body")
        self.assertTrue(imp["ok"])
        self.assertEqual(imp["imported_rows"], 2)
        self.assertEqual(imp["total_rows"], 3)  # header + 2 rows
        self.assertEqual(patch_ooxml.table_get(self.docx, "T1")["cells"][1:], [["M1", "100"], ["M2", "200"]])

        # Numeric JSON values must convert cleanly without TypeError
        num_row = self.run_cli("table", "add-row", self.docx, "--id", "T1", "--values", "[42, 3.14]")
        self.assertTrue(num_row["ok"])
        self.assertEqual(patch_ooxml.table_get(self.docx, "T1")["cells"][-1], ["42", "3.14"])

        # CSV with explicit --skip-header skips row 0
        csv_hdr = self.tmp_path / "data_hdr.csv"
        csv_hdr.write_text("ColA,ColB\nX1,99\n", encoding="utf-8-sig")
        imp2 = self.run_cli(
            "table", "import-csv", self.docx, "--id", "T1", "--csv", csv_hdr, "--replace-body", "--skip-header",
        )
        self.assertTrue(imp2["skipped_header"])
        self.assertEqual(imp2["imported_rows"], 1)
        self.assertEqual(patch_ooxml.table_get(self.docx, "T1")["cells"][1:], [["X1", "99"]])

    def test_cli_comments_roundtrip_and_strip(self):
        self.make_docx()
        empty = self.run_cli("comment", "list", self.docx)
        self.assertEqual(empty["count"], 0)

        node = ir.resolve_anchor(ir.load_ir(self.docx, use_cache=False), BODY_ID)
        added = self.run_cli(
            "comment", "add", self.docx, "--id", BODY_ID, "--hash", node.text_hash,
            "--author", "Reviewer", "--text", "请补充温漂数据",
        )
        self.assertTrue(added["ok"])
        self.assertEqual(added["author"], "Reviewer")

        # Stale hash must fail with exit code 2
        self.run_cli(
            "comment", "add", self.docx, "--id", BODY_ID, "--hash", "000000",
            "--text", "bad hash", expected_code=2,
        )

        listed = self.run_cli("comment", "list", self.docx)
        self.assertEqual(listed["count"], 1)
        self.assertEqual(listed["comments"][0]["text"], "请补充温漂数据")
        self.assertEqual(listed["comments"][0]["author"], "Reviewer")

        stripped = self.run_cli("comment", "strip", self.docx)
        self.assertTrue(stripped["ok"])
        self.assertEqual(stripped["removed_comments"], 1)
        self.assertEqual(self.run_cli("comment", "list", self.docx)["count"], 0)

    def test_cli_style_apply_normalizes_messy_doc_and_preserves_protected(self):
        self.make_docx()
        # Introduce non-standard font and size on plain body run while keeping bold
        doc = Document(self.docx)
        plain = doc.paragraphs[2]
        for r in plain.runs:
            r.font.name = "Comic Sans MS"
        doc.save(self.docx)

        applied = self.run_cli("style", "apply", self.docx, "--profile", "daily")
        self.assertTrue(applied["ok"])
        self.assertEqual(applied["profile"], "daily")

        audit = self.run_cli("style", "check", self.docx, "--profile", "daily")
        self.assertEqual((audit["ok"], audit["errors"], audit["warnings"]), (True, 0, 0))

        # Verify protected Zotero and math paragraphs survived intact
        after_ir = ir.load_ir(self.docx, use_cache=False)
        self.assertTrue(any(p.protection.has_zotero for p in after_ir.paragraphs))
        self.assertTrue(any(p.protection.has_math for p in after_ir.paragraphs))
        # Verify bold run survived
        reloaded = Document(self.docx)
        self.assertTrue(any(r.bold for r in reloaded.paragraphs[2].runs))

    def test_cli_v04_runs_values_file_header_match_style_out_and_version(self):
        self.make_docx()
        # 1. replace with color + bold, then verify via read --id --runs --json
        rep = self.run_cli(
            "replace", self.docx, "--mode", "ooxml", "--id", BODY_ID,
            "--old", "Needle", "--new", "Laser", "--color", "#C00000", "--bold",
        )
        self.assertEqual(rep["applied_style"]["color"], "#C00000")
        self.assertTrue(rep["applied_style"]["bold"])
        runs = self.run_cli("read", self.docx, "--id", BODY_ID, "--runs")
        self.assertTrue(runs["ok"])
        laser_run = next(r for r in runs["runs"] if "Laser" in r["text"])
        self.assertEqual(laser_run["color"], "#C00000")
        self.assertTrue(laser_run["bold"])

        # 2. insert returns new_text_hash -> chain directly into delete --hash without extra search
        ins = self.run_cli("insert", self.docx, "--mode", "ooxml", "--after", BODY_ID, "--text", "临时段落")
        self.assertIn("new_text_hash", ins)
        deleted = self.run_cli(
            "delete", self.docx, "--mode", "ooxml", "--id", ins["new_anchor_id"], "--hash", ins["new_text_hash"],
        )
        self.assertTrue(deleted["ok"])

        # 3. table add-row --values-file
        row_json = self.tmp_path / "row.json"
        row_json.write_text('["Alpha", 123]', encoding="utf-8")
        added = self.run_cli("table", "add-row", self.docx, "--id", "T1", "--values-file", row_json)
        self.assertTrue(added["ok"])
        self.assertEqual(patch_ooxml.table_get(self.docx, "T1")["cells"][-1], ["Alpha", "123"])

        # 4. table import-csv --header match (rejects mismatch, accepts match)
        bad_csv = self.tmp_path / "bad_hdr.csv"
        bad_csv.write_text("Wrong1,Wrong2\n1,2\n", encoding="utf-8")
        before_bytes = self.docx.read_bytes()
        self.run_cli(
            "table", "import-csv", self.docx, "--id", "T1", "--csv", bad_csv,
            "--replace-body", "--header", "match", expected_code=1,
        )
        self.assertEqual(self.docx.read_bytes(), before_bytes)

        good_csv = self.tmp_path / "good_hdr.csv"
        good_csv.write_text("Merged header,Merged header\nOK1,OK2\n", encoding="utf-8")
        imp = self.run_cli(
            "table", "import-csv", self.docx, "--id", "T1", "--csv", good_csv,
            "--replace-body", "--header", "match",
        )
        self.assertTrue(imp["skipped_header"])
        self.assertEqual(imp["header_mode"], "match")
        self.assertEqual(imp["imported_rows"], 1)

        # 5. style apply --out preserves source and refuses overwrite unless --overwrite
        src_bytes = self.docx.read_bytes()
        out_thesis = self.tmp_path / "copy_thesis.docx"
        conv = self.run_cli("style", "apply", self.docx, "--profile", "thesis", "--out", out_thesis)
        self.assertTrue(conv["ok"])
        self.assertEqual(Path(conv["output"]).resolve(), out_thesis.resolve())
        self.assertEqual(self.docx.read_bytes(), src_bytes)
        self.run_cli("style", "apply", self.docx, "--profile", "thesis", "--out", out_thesis, expected_code=1)
        conv2 = self.run_cli("style", "apply", self.docx, "--profile", "thesis", "--out", out_thesis, "--overwrite")
        self.assertTrue(conv2["ok"])

        # 6. wordcli --version
        ver_out = io.StringIO()
        with redirect_stdout(ver_out):
            code = cli.main(["--version"])
        self.assertEqual(code, 0)
        from wordcli import __version__
        self.assertEqual(ver_out.getvalue().strip(), f"wordcli {__version__}")

    def test_wordgit_status_and_log_structured_parsing(self):
        fake_bin = self.tmp_path / "wordgit.exe"
        fake_bin.write_text("", encoding="utf-8")
        status_json = json.dumps({
            "branch": "main",
            "head": "481fdf3e8bf6513e1de7eaaf96bb9fb87ec30023",
            "workingState": "clean",
            "repository": "C:/repo.git",
        })
        log_text = "481fdf3e  2026-12-31T12:57:42+08:00  FPGA 计数板验收样稿  · zz\n"
        with patch.dict(os.environ, {"WORDGIT_BIN": str(fake_bin)}):
            with patch.object(wordgit_bridge.subprocess, "run") as run:
                run.return_value = subprocess.CompletedProcess([], 0, status_json, "")
                st = wordgit_bridge.wordgit_status(self.docx)
                self.assertEqual(st["branch"], "main")
                self.assertEqual(st["working_state"], "clean")
                self.assertEqual(st["head"], "481fdf3e8bf6513e1de7eaaf96bb9fb87ec30023")
            with patch.object(wordgit_bridge.subprocess, "run") as run:
                run.return_value = subprocess.CompletedProcess([], 0, log_text, "")
                lg = wordgit_bridge.wordgit_log(self.docx)
                self.assertEqual(lg["commit_count"], 1)
                self.assertEqual(lg["commits"][0]["hash"], "481fdf3e")
                self.assertEqual(lg["commits"][0]["author"], "zz")
                self.assertEqual(lg["commits"][0]["message"], "FPGA 计数板验收样稿")



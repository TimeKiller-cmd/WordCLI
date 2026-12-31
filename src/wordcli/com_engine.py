"""Live Word editing and PDF-based layout checks."""

from __future__ import annotations

import os
import re
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any

from .ir import _text_hash


def _normalized_path(path: str | Path) -> str:
    return os.path.normcase(os.path.abspath(Path(path).resolve()))


def find_active_word_doc(docx_path: str | Path) -> tuple[Any, Any] | None:
    """Find an open document without launching Word."""
    try:
        import pywintypes
        import win32com.client
    except ImportError:
        return None

    expected = _normalized_path(docx_path)
    try:
        word = win32com.client.GetActiveObject("Word.Application")
    except pywintypes.com_error:
        return None
    for doc in word.Documents:
        full_name = doc.FullName
        if os.path.isabs(full_name) and _normalized_path(full_name) == expected:
            return word, doc
    return None


def is_open_in_word(docx_path: str | Path) -> bool:
    return find_active_word_doc(docx_path) is not None


def is_doc_saved_in_word(docx_path: str | Path) -> bool:
    """Return False if open in Word with unsaved edits, else True."""
    active = find_active_word_doc(docx_path)
    if active is None:
        return True
    return bool(active[1].Saved)


def _hex_to_bgr(color: str) -> int:
    cleaned = color.strip().lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", cleaned):
        raise ValueError(f"Invalid RGB hex color (expected #RRGGBB): {color!r}")
    r = int(cleaned[0:2], 16)
    g = int(cleaned[2:4], 16)
    b = int(cleaned[4:6], 16)
    return (b << 16) | (g << 8) | r


def _resolve_body_paragraph(doc: Any, body_index: int, expected_text: str | None = None) -> Any:
    """Resolve 1-based body paragraph index in Word, skipping table paragraphs."""
    seen = 0
    for para in doc.Paragraphs:
        if para.Range.Information(12):  # wdWithInTable == 12
            continue
        seen += 1
        if seen == body_index:
            actual = para.Range.Text.rstrip("\r\x07")
            if expected_text is not None and actual != expected_text:
                raise RuntimeError(
                    f"Live Word paragraph {body_index} text drifted from on-disk snapshot "
                    f"(unsaved edits in Word?). Save in Word and retry."
                )
            return para
    raise RuntimeError(f"Body paragraph index out of range in Word: {body_index} (found {seen})")


def _reset_to_normal_body(doc: Any, rng: Any, *, centered: bool = False) -> None:
    """Force Normal style and zero indent so inserted blocks never inherit Heading styles."""
    rng.Style = doc.Styles(-1)  # wdStyleNormal == -1
    pf = rng.ParagraphFormat
    pf.OutlineLevel = 10  # wdOutlineLevelBodyText == 10
    pf.FirstLineIndent = 0
    pf.CharacterUnitFirstLineIndent = 0
    if centered:
        pf.Alignment = 1  # wdAlignParagraphCenter


def _require_active_doc(docx_path: str | Path) -> tuple[Any, Any]:
    active = find_active_word_doc(docx_path)
    if active is None:
        raise RuntimeError(f"Document is not open in Word: {docx_path}")
    return active


@contextmanager
def _undo_record(word: Any, label: str) -> Iterator[None]:
    undo = word.UndoRecord
    undo.StartCustomRecord(label)
    try:
        yield
    finally:
        undo.EndCustomRecord()


def _require_unprotected_paragraph(rng: Any, paragraph_index: int) -> None:
    for attribute, label in (
        ("Fields", "fields"),
        ("OMaths", "math equations"),
        ("Hyperlinks", "hyperlinks"),
        ("Revisions", "revisions"),
    ):
        if getattr(rng, attribute).Count:
            raise RuntimeError(f"Paragraph {paragraph_index} contains protected {label}")


def replace_in_active_doc(
    docx_path: str | Path,
    paragraph_index: int,
    old: str,
    new: str,
    *,
    expected_text: str | None = None,
    color: str | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    save: bool = False,
    undo_label: str = "WordCLI Replace",
) -> dict[str, Any]:
    """Replace one unambiguous match in an active Word body paragraph."""
    word, doc = _require_active_doc(docx_path)
    with _undo_record(word, undo_label):
        result = _replace(
            doc, paragraph_index, old, new, expected_text=expected_text, color=color, bold=bold, italic=italic,
        )
    if save:
        doc.Save()
        result["saved"] = True
    return result


def _replace(
    doc: Any,
    paragraph_index: int,
    old: str,
    new: str,
    *,
    expected_text: str | None = None,
    color: str | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
) -> dict[str, Any]:
    if not old or any(char in old or char in new for char in "\r\n\x07"):
        raise ValueError("Use nonempty old text and do not replace paragraph or cell boundaries")
    bgr = _hex_to_bgr(color) if color is not None else None

    paragraph = _resolve_body_paragraph(doc, paragraph_index, expected_text=expected_text)
    scope = paragraph.Range
    _require_unprotected_paragraph(scope, paragraph_index)

    before = scope.Text.rstrip("\r\x07")
    if (first := before.find(old)) < 0:
        raise RuntimeError(f"Text not found in paragraph {paragraph_index}")
    if before.find(old, first + 1) >= 0:
        raise RuntimeError(f"Ambiguous text match in paragraph {paragraph_index}")

    find_text = old.replace("^", "^^")
    found = True
    if len(old) > 200 or len(find_text.encode("utf-16-le")) // 2 > 255:
        match = doc.Range(scope.Start + first, scope.Start + first + len(old))
    else:
        match = scope.Duplicate
        finder = match.Find
        finder.ClearFormatting()
        found = finder.Execute(
            FindText=find_text,
            MatchCase=True,
            MatchWholeWord=False,
            MatchWildcards=False,
            MatchSoundsLike=False,
            MatchAllWordForms=False,
            Forward=True,
            Wrap=0,
            Format=False,
        )
    if not found or match.Text != old or match.Start < scope.Start or match.End > scope.End:
        raise RuntimeError(f"Word could not locate an exact match in paragraph {paragraph_index}")

    if new != old:
        match.Text = new
    if bgr is not None:
        match.Font.Color = bgr
    if bold is not None:
        match.Font.Bold = bool(bold)
    if italic is not None:
        match.Font.Italic = bool(italic)

    after = paragraph.Range.Text.rstrip("\r\x07")
    return {
        "ok": True,
        "mode": "com",
        "paragraph_index": paragraph_index,
        "before_text": before,
        "after_text": after,
        "saved": False,
        "new_text_hash": _text_hash(after),
        "applied_style": {"color": color, "bold": bold, "italic": italic},
    }


def _insert_empty_para(
    doc: Any, paragraph: Any, position: str, *, centered: bool = False, style: str | None = None,
) -> Any:
    """Insert an empty paragraph before or after the anchor and apply its style."""
    if style is not None:
        from pywintypes import com_error

        try:
            doc.Styles(style)
        except com_error as exc:
            raise RuntimeError(f"Word style not found: {style!r}") from exc
    ins = paragraph.Range.Duplicate
    if position == "after":
        ins.Collapse(0)  # wdCollapseEnd -> start of next paragraph (or doc end)
        ins.InsertParagraphBefore()
        new_para = ins.Paragraphs(1)
    else:
        ins.Collapse(1)  # wdCollapseStart -> start of `paragraph`
        ins.InsertParagraphBefore()
        new_para = ins.Paragraphs(1)
    if style is None:
        _reset_to_normal_body(doc, new_para.Range, centered=centered)
    else:
        try:
            new_para.Range.Style = style
        except com_error as exc:
            raise RuntimeError(f"Cannot apply Word style: {style!r}") from exc
    return new_para


def insert_paragraph_in_active_doc(
    docx_path: str | Path,
    paragraph_index: int,
    *,
    position: str,
    text: str,
    style: str | None = None,
    expected_text: str | None = None,
    save: bool = False,
    undo_label: str = "WordCLI Insert Paragraph",
) -> dict[str, Any]:
    """Insert a styled body paragraph before/after a body paragraph in active Word."""
    word, doc = _require_active_doc(docx_path)
    with _undo_record(word, undo_label):
        result = _insert_paragraph(
            doc, paragraph_index, position=position, text=text, style=style, expected_text=expected_text,
        )
    if save:
        doc.Save()
        result["saved"] = True
    return result


def _insert_paragraph(
    doc: Any,
    paragraph_index: int,
    *,
    position: str,
    text: str,
    style: str | None = None,
    expected_text: str | None = None,
) -> dict[str, Any]:
    if position not in ("after", "before"):
        raise ValueError(f"Invalid position: {position!r}")
    paragraph = _resolve_body_paragraph(doc, paragraph_index, expected_text=expected_text)

    new_para = _insert_empty_para(doc, paragraph, position, style=style)
    target_rng = new_para.Range.Duplicate
    target_rng.Collapse(1)  # wdCollapseStart (before trailing \r)
    target_rng.Text = text
    return {
        "ok": True,
        "mode": "com",
        "paragraph_index": paragraph_index,
        "position": position,
        "text": text,
        "saved": False,
        "new_text_hash": _text_hash(text),
    }


def insert_image_in_active_doc(
    docx_path: str | Path,
    paragraph_index: int,
    *,
    position: str,
    image_path: str | Path,
    width_cm: float = 12.0,
    caption: str | None = None,
    expected_text: str | None = None,
    save: bool = False,
    undo_label: str = "WordCLI Insert Image",
) -> dict[str, Any]:
    """Insert a centered Normal-styled image (+ optional caption) in active Word."""
    word, doc = _require_active_doc(docx_path)
    with _undo_record(word, undo_label):
        result = _insert_image(
            doc, paragraph_index, position=position, image_path=image_path, width_cm=width_cm,
            caption=caption, expected_text=expected_text,
        )
    if save:
        doc.Save()
        result["saved"] = True
    return result


def _insert_image(
    doc: Any,
    paragraph_index: int,
    *,
    position: str,
    image_path: str | Path,
    width_cm: float = 12.0,
    caption: str | None = None,
    expected_text: str | None = None,
) -> dict[str, Any]:
    if position not in ("after", "before"):
        raise ValueError(f"Invalid position: {position!r}")
    img = Path(image_path).resolve()
    if not img.is_file():
        raise FileNotFoundError(img)
    paragraph = _resolve_body_paragraph(doc, paragraph_index, expected_text=expected_text)

    img_para = _insert_empty_para(doc, paragraph, position, centered=True)
    img_rng = img_para.Range.Duplicate
    img_rng.Collapse(1)  # wdCollapseStart (before trailing \r)
    shape = img_rng.InlineShapes.AddPicture(
        FileName=str(img), LinkToFile=False, SaveWithDocument=True,
    )
    shape.LockAspectRatio = True
    shape.Width = width_cm * 28.3464567

    if caption:
        cap_para = _insert_empty_para(doc, img_para, "after", centered=True)
        cap_rng = cap_para.Range.Duplicate
        cap_rng.Collapse(1)
        cap_rng.Text = caption
        cap_rng.Font.Bold = False
        cap_rng.Font.Color = 0x000000
    return {
        "ok": True,
        "mode": "com",
        "paragraph_index": paragraph_index,
        "position": position,
        "image_file": str(img),
        "width_cm": width_cm,
        "caption": caption,
        "saved": False,
    }


def table_set_in_active_doc(
    docx_path: str | Path,
    table_index: int,
    row_zero_based: int,
    col_zero_based: int,
    value: str,
    *,
    save: bool = False,
    undo_label: str = "WordCLI Table Set",
) -> dict[str, Any]:
    """Update a table cell in active Word wrapped in a single UndoRecord."""
    word, doc = _require_active_doc(docx_path)
    with _undo_record(word, undo_label):
        result = _table_set(doc, table_index, row_zero_based, col_zero_based, value)
    if save:
        doc.Save()
        result["saved"] = True
    return result


def _table_set(
    doc: Any,
    table_index: int,
    row_zero_based: int,
    col_zero_based: int,
    value: str,
) -> dict[str, Any]:
    if not 1 <= table_index <= doc.Tables.Count:
        raise RuntimeError(f"Table index out of range: T{table_index}")
    from pywintypes import com_error

    row, col = row_zero_based + 1, col_zero_based + 1
    try:
        cell = doc.Tables(table_index).Cell(row, col)
    except com_error as exc:
        raise RuntimeError(
            f"Cannot access cell ({row},{col}) in T{table_index} (possibly merged cell or out of range)"
        ) from exc
    rng = cell.Range
    if any(getattr(rng, attribute).Count for attribute in ("Fields", "OMaths", "Hyperlinks", "Revisions")):
        raise RuntimeError("Table cell contains protected fields/math/hyperlinks/revisions")
    rng.End = rng.End - 1  # exclude cell end-of-cell marker
    before = rng.Text

    rng.Text = value
    return {
        "ok": True,
        "mode": "com",
        "table_id": f"T{table_index}",
        "before_value": before,
        "after_value": value,
        "saved": False,
    }


def delete_paragraph_in_active_doc(
    docx_path: str | Path,
    paragraph_index: int,
    *,
    expected_text: str | None = None,
    allow_protected: bool = False,
    save: bool = False,
    undo_label: str = "WordCLI Delete Paragraph",
) -> dict[str, Any]:
    """Delete a body paragraph in an active Word document."""
    word, doc = _require_active_doc(docx_path)
    with _undo_record(word, undo_label):
        result = _delete_paragraph(
            doc, paragraph_index, expected_text=expected_text, allow_protected=allow_protected,
        )
    if save:
        doc.Save()
        result["saved"] = True
    return result


def _delete_paragraph(
    doc: Any,
    paragraph_index: int,
    *,
    expected_text: str | None = None,
    allow_protected: bool = False,
) -> dict[str, Any]:
    paragraph = _resolve_body_paragraph(doc, paragraph_index, expected_text=expected_text)
    rng = paragraph.Range
    if not allow_protected:
        _require_unprotected_paragraph(rng, paragraph_index)
    deleted_text = rng.Text.rstrip("\r\x07")
    rng.Delete()
    return {
        "ok": True,
        "mode": "com",
        "paragraph_index": paragraph_index,
        "deleted_text": deleted_text,
        "saved": False,
    }


def apply_batch_in_active_doc(
    docx_path: str | Path,
    ops: list[dict[str, Any]],
    *,
    save: bool = False,
    undo_label: str = "WordCLI Batch",
) -> dict[str, Any]:
    """Apply edits in order using current indexes and a single undo record.

    On failure, earlier edits remain in Word and can be undone together.
    """
    word, doc = _require_active_doc(docx_path)
    results = []
    with _undo_record(word, undo_label):
        for op in ops:
            kind = op["op"]
            if kind == "table_set":
                result = _table_set(doc, op["table_index"], op["row"], op["col"], op["value"])
            elif kind in ("replace", "insert", "delete", "image_insert"):
                index = op["paragraph_index"]
                expected_text = op.get("expected_text")
                if kind == "replace":
                    result = _replace(
                        doc, index, op["old"], op["new"], expected_text=expected_text,
                        color=op.get("color"), bold=op.get("bold"), italic=op.get("italic"),
                    )
                elif kind == "insert":
                    result = _insert_paragraph(
                        doc, index, position=op["position"], text=op["text"],
                        style=op.get("style"), expected_text=expected_text,
                    )
                elif kind == "delete":
                    result = _delete_paragraph(
                        doc, index, allow_protected=op.get("allow_protected", False),
                        expected_text=expected_text,
                    )
                else:
                    result = _insert_image(
                        doc, index, position=op["position"], image_path=op["file"],
                        width_cm=op.get("width_cm", 12.0), caption=op.get("caption"),
                        expected_text=expected_text,
                    )
            else:
                raise ValueError(f"Unsupported Word batch operation: {kind!r}")
            results.append(result)
    if save:
        doc.Save()
    return {"ok": True, "mode": "com", "count": len(results), "results": results, "saved": bool(save)}


def _update_doc_toc_and_fields(doc: Any) -> tuple[int, int]:
    tocs = doc.TablesOfContents
    toc_count = tocs.Count
    for toc in tocs:
        toc.Update()
    fields = doc.Fields
    field_count = fields.Count
    fields.Update()
    return toc_count, field_count


def update_toc_and_fields(docx_path: str | Path, *, save: bool = False) -> dict[str, Any]:
    """Update TOCs and fields in Word; always save if opened in an isolated instance."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("Updating Word TOCs and fields requires pywin32 and Microsoft Word") from exc

    source = Path(docx_path).resolve()
    pythoncom.CoInitialize()
    try:
        active = find_active_word_doc(source)
        if active is not None:
            word, doc = active
            with _undo_record(word, "WordCLI Update TOC/Fields"):
                toc_count, field_count = _update_doc_toc_and_fields(doc)
            if save:
                doc.Save()
            saved = bool(save)
        else:
            word = win32com.client.DispatchEx("Word.Application")
            try:
                word.Visible = False
                word.DisplayAlerts = 0
                word.AutomationSecurity = 3
                doc = word.Documents.Open(str(source), ReadOnly=False, AddToRecentFiles=False)
                try:
                    if doc.ReadOnly:
                        raise RuntimeError(f"Word opened the document read-only: {source}")
                    with _undo_record(word, "WordCLI Update TOC/Fields"):
                        toc_count, field_count = _update_doc_toc_and_fields(doc)
                    doc.Save()
                    saved = True
                finally:
                    doc.Close(SaveChanges=0)
            finally:
                word.Quit(SaveChanges=0)
    finally:
        pythoncom.CoUninitialize()
    return {"ok": True, "mode": "com", "toc_count": toc_count, "field_count": field_count, "saved": saved}


def export_pdf_via_word(docx_path: str | Path, pdf_path: str | Path) -> Path:
    """Export live content or open the source read-only in isolated Word."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("Word PDF export requires pywin32 and Microsoft Word") from exc

    source = Path(docx_path).resolve()
    output = Path(pdf_path)
    destination = output.resolve()
    if destination.exists():
        raise FileExistsError(destination)
    pythoncom.CoInitialize()
    try:
        active = find_active_word_doc(source)
        if active is not None:
            active[1].ExportAsFixedFormat(str(destination), 17)
        else:
            word = win32com.client.DispatchEx("Word.Application")
            try:
                word.Visible = False
                word.DisplayAlerts = 0
                word.AutomationSecurity = 3
                doc = word.Documents.Open(str(source), ReadOnly=True, AddToRecentFiles=False)
                try:
                    doc.ExportAsFixedFormat(str(destination), 17)
                finally:
                    doc.Close(SaveChanges=0)
            finally:
                word.Quit(SaveChanges=0)
    finally:
        pythoncom.CoUninitialize()
    return output


@contextmanager
def _pdf_source(docx_path: str | Path, pdf_path: str | Path | None) -> Iterator[Path]:
    if pdf_path is not None:
        yield Path(pdf_path)
    else:
        with TemporaryDirectory(prefix="wordcli-") as directory:
            yield export_pdf_via_word(docx_path, Path(directory) / "document.pdf")


def _inspect_com_layout(doc: Any) -> dict[str, Any]:
    """Fast native Word layout check via Repaginate + Range.Information (no PDF export)."""
    doc.Repaginate()
    page_count = int(doc.ComputeStatistics(2))  # wdStatisticPages == 2

    orphan_headings: list[dict[str, Any]] = []
    split_captions: list[dict[str, Any]] = []
    cross_page_tables: list[dict[str, Any]] = []

    tables = doc.Tables
    table_ranges = []
    table_spans: list[tuple[int, int]] = []
    for table_idx in range(1, int(tables.Count) + 1):
        table = tables(table_idx)
        table_rng = table.Range
        table_ranges.append((table, table_rng))
        start = getattr(table_rng, "Start", None)
        end = getattr(table_rng, "End", None)
        if start is not None and end is not None:
            table_spans.append((start, end))
    missing_table_spans = len(table_spans) != len(table_ranges)

    body_paras: list[tuple[int, Any, str, int, bool]] = []
    idx = 0
    for p in doc.Paragraphs:
        rng = p.Range
        start = getattr(rng, "Start", None)
        if start is not None and any(lo <= start < hi for lo, hi in table_spans):
            continue
        if (start is None or missing_table_spans) and rng.Information(12):  # wdWithInTable == 12
            continue
        idx += 1
        txt = rng.Text.rstrip("\r\x07").strip()
        try:
            outline = int(p.OutlineLevel)  # 1..9 = heading, 10 = body
        except Exception:
            outline = 10
        body_paras.append((idx, rng, txt, outline, rng.InlineShapes.Count > 0))

    pages: dict[int, int] = {}

    def page_at(position: int) -> int:
        if position not in pages:
            pages[position] = int(body_paras[position][1].Information(3))  # wdActiveEndPageNumber == 3
        return pages[position]

    fig_cap_re = re.compile(r"^(图\s*\d+|figure\s*\d+|fig\.?\s*\d+)", re.I)

    for i, (p_idx, _, txt, outline, has_image) in enumerate(body_paras):
        # 1. Orphan heading: heading on page N, next non-empty paragraph on page > N
        if 1 <= outline <= 9 and txt:
            page = page_at(i)
            for next_pos in range(i + 1, len(body_paras)):
                _, _, nxt_txt, nxt_outline, nxt_has_image = body_paras[next_pos]
                if not nxt_txt and not nxt_has_image:
                    continue
                if nxt_outline == 10 and (nxt_page := page_at(next_pos)) > page:
                    orphan_headings.append({
                        "paragraph_index": p_idx,
                        "heading_level": outline,
                        "text": txt[:60],
                        "heading_page": page,
                        "next_body_page": nxt_page,
                    })
                break

        # 2. Split image / caption: image paragraph on page N, following caption on page != N
        if has_image and i + 1 < len(body_paras):
            nxt_idx, _, nxt_txt, _, _ = body_paras[i + 1]
            if fig_cap_re.match(nxt_txt) and (nxt_page := page_at(i + 1)) != (page := page_at(i)):
                split_captions.append({
                    "kind": "figure",
                    "image_paragraph_index": p_idx,
                    "caption_paragraph_index": nxt_idx,
                    "caption": nxt_txt[:60],
                    "image_page": page,
                    "caption_page": nxt_page,
                })

    # 3. Cross-page tables & repeating header check
    for t_idx, (tbl, table_rng) in enumerate(table_ranges, start=1):
        start_rng = table_rng.Duplicate
        start_rng.Collapse(1)  # wdCollapseStart
        end_rng = table_rng.Duplicate
        end_rng.Collapse(0)    # wdCollapseEnd
        start_page = int(start_rng.Information(3))
        end_page = int(end_rng.Information(3))
        if end_page > start_page:
            try:
                repeats = int(tbl.Rows(1).HeadingFormat) == -1
            except Exception:
                repeats = False
            cross_page_tables.append({
                "table_id": f"T{t_idx}",
                "start_page": start_page,
                "end_page": end_page,
                "repeats_header": repeats,
            })

    warnings: list[str] = []
    if orphan_headings:
        warnings.append(f"{len(orphan_headings)} orphan heading(s) stranded at bottom of page")
    if split_captions:
        warnings.append(f"{len(split_captions)} figure/caption pair(s) split across pages")
    missing_hdr = [t["table_id"] for t in cross_page_tables if not t["repeats_header"]]
    if missing_hdr:
        warnings.append(f"Cross-page table(s) without repeating header: {', '.join(missing_hdr)}")

    return {
        "ok": True,
        "mode": "com-fast",
        "page_count": page_count,
        "warnings": warnings,
        "orphan_headings": orphan_headings,
        "split_captions": split_captions,
        "cross_page_tables": cross_page_tables,
    }


def com_layout_check(docx_path: str | Path) -> dict[str, Any]:
    """Run fast Word COM layout audit without exporting PDF (read-only)."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("Fast COM layout check requires pywin32 and Microsoft Word") from exc

    source = Path(docx_path).resolve()
    pythoncom.CoInitialize()
    try:
        active = find_active_word_doc(source)
        if active is not None:
            return _inspect_com_layout(active[1])
        word = win32com.client.DispatchEx("Word.Application")
        try:
            word.Visible = False
            word.DisplayAlerts = 0
            word.AutomationSecurity = 3
            doc = word.Documents.Open(str(source), ReadOnly=True, AddToRecentFiles=False)
            try:
                return _inspect_com_layout(doc)
            finally:
                doc.Close(SaveChanges=0)
        finally:
            word.Quit(SaveChanges=0)
    finally:
        pythoncom.CoUninitialize()


def layout_check(docx_path: str | Path, pdf_path: str | Path | None = None) -> dict[str, Any]:
    """Identify blank pages, sparse tails, and images outside page bounds."""
    import pymupdf as fitz

    blank_pages: list[int] = []
    overflow_images: list[dict[str, Any]] = []
    pages_summary: list[dict[str, Any]] = []
    sparse_tail_page = False
    with _pdf_source(docx_path, pdf_path) as source, fitz.open(source) as pdf:
        page_count = pdf.page_count
        for number, page in enumerate(pdf, start=1):
            char_count = sum(not char.isspace() for char in page.get_text())
            images = page.get_image_info()
            image_count = len(images)
            rect = page.rect
            pages_summary.append({
                "page": number,
                "char_count": char_count,
                "image_count": image_count,
                "width_pt": rect.width,
                "height_pt": rect.height,
            })
            if char_count < 5 and not image_count:
                blank_pages.append(number)
            if number == page_count and page_count > 1:
                sparse_tail_page = char_count < 40 and not image_count
            for image in images:
                bbox = fitz.Rect(image["bbox"]) * page.rotation_matrix
                if (bbox.x0 < rect.x0 - 2 or bbox.y0 < rect.y0 - 2
                        or bbox.x1 > rect.x1 + 2 or bbox.y1 > rect.y1 + 2):
                    overflow_images.append({"page": number, "bbox": tuple(bbox), "page_rect": tuple(rect)})

    warnings: list[str] = []
    if blank_pages:
        warnings.append(f"Blank pages: {', '.join(map(str, blank_pages))}")
    if sparse_tail_page:
        warnings.append(f"Sparse last page: {page_count}")
    if overflow_images:
        warnings.append(f"{len(overflow_images)} image(s) extend beyond page bounds")
    return {
        "ok": True,
        "page_count": page_count,
        "warnings": warnings,
        "blank_pages": blank_pages,
        "sparse_tail_page": sparse_tail_page,
        "overflow_images": overflow_images,
        "pages_summary": pages_summary,
    }


def parse_page_spec(spec: str, max_pages: int) -> list[int]:
    """Parse a page selection, clipping it to available pages."""
    if spec.strip().lower() == "all":
        return list(range(1, max_pages + 1))
    selected: set[int] = set()
    for part in spec.split(","):
        match = re.fullmatch(r"([0-9]+)(?:\s*-\s*([0-9]+))?", part.strip())
        if match is None:
            raise ValueError(f"Invalid page selection: {part!r}")
        start = int(match[1])
        end = int(match[2]) if match[2] is not None else start
        if end < start:
            raise ValueError(f"Reversed page range: {part!r}")
        selected.update(range(max(start, 1), min(end, max_pages) + 1))
    return sorted(selected)


def render_pages(
    docx_path: str | Path,
    pages: str,
    out_dir: str | Path,
    *,
    dpi: int = 150,
    pdf_path: str | Path | None = None,
) -> dict[str, Any]:
    """Render selected 1-based PDF pages to PNG files."""
    import pymupdf as fitz

    if dpi <= 0:
        raise ValueError("dpi must be positive")
    output = Path(out_dir)
    with _pdf_source(docx_path, pdf_path) as source, fitz.open(source) as pdf:
        page_count = pdf.page_count
        selected = parse_page_spec(pages, page_count)
        targets = [output / f"page-{number}.png" for number in selected]
        for target in targets:
            if target.exists():
                raise FileExistsError(target)
        output.mkdir(parents=True, exist_ok=True)
        for number, target in zip(selected, targets, strict=True):
            pdf[number - 1].get_pixmap(dpi=dpi).save(str(target))
    return {
        "ok": True,
        "page_count": page_count,
        "rendered_pages": selected,
        "files": [str(target) for target in targets],
    }

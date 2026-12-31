"""Offline OOXML comment operations."""

from __future__ import annotations

import os
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from posixpath import normpath
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

from wordcli.ir import WordCLIError, load_ir, resolve_anchor

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"

_W = f"{{{W_NS}}}"
_PARA_ID = "{http://schemas.microsoft.com/office/word/2010/wordml}paraId"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_REL = f"{{{_REL_NS}}}Relationship"
_OVERRIDE = "{http://schemas.openxmlformats.org/package/2006/content-types}Override"
_DOCUMENT = "word/document.xml"
_COMMENTS = "word/comments.xml"
_RELS = "word/_rels/document.xml.rels"
_TYPES = "[Content_Types].xml"
_COMMENT_PARTS = {_COMMENTS, "word/commentsExtended.xml", "word/commentsIds.xml"}
_COMMENT_REL_TYPES = {
    COMMENTS_REL_TYPE,
    "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
    "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
}


def _read_xml(package: ZipFile, name: str) -> etree._Element:
    return etree.fromstring(package.read(name), parser=etree.XMLParser(resolve_entities=False))


def _rewrite(path: Path, updates: dict[str, etree._Element | None]) -> None:
    pending = {
        name: None if root is None else etree.tostring(root, encoding="UTF-8", xml_declaration=True)
        for name, root in updates.items()
    }
    with tempfile.NamedTemporaryFile(dir=path.parent, suffix=".docx", delete=False) as temp:
        temp_path = Path(temp.name)
    try:
        with ZipFile(path) as source, ZipFile(temp_path, "w", ZIP_DEFLATED) as target:
            target.comment = source.comment
            for entry in source.infolist():
                data = pending.pop(entry.filename) if entry.filename in pending else source.read(entry)
                if data is not None:
                    target.writestr(entry, data)
            for name, data in pending.items():
                if data is not None:
                    target.writestr(name, data)
        os.replace(temp_path, path)
    finally:
        temp_path.unlink(missing_ok=True)


def _text(element: etree._Element) -> str:
    return "".join(part.text or "" for part in element.iter(_W + "t"))


def comment_list(docx_path: str | Path) -> dict[str, object]:
    """Return comments and their starting paragraph in the main document."""
    with ZipFile(docx_path) as package:
        if _COMMENTS not in package.namelist():
            return {"ok": True, "count": 0, "comments": []}
        comments = _read_xml(package, _COMMENTS)
        document = _read_xml(package, _DOCUMENT)

    indices = {para: index for index, para in enumerate(document.findall(f"{_W}body/{_W}p"), 1)}
    for paragraph in document.iter(_W + "p"):
        indices.setdefault(paragraph, len(indices) + 1)

    locations = {}
    for marker in document.iter(_W + "commentRangeStart"):
        comment_id = marker.get(_W + "id")
        paragraph = next(marker.iterancestors(_W + "p"), None)
        if comment_id is not None and paragraph is not None and comment_id not in locations:
            anchor = paragraph.get(_PARA_ID) or f"P{indices[paragraph]}"
            locations[comment_id] = (anchor, _text(paragraph)[:80])

    items = []
    for comment in comments.iterchildren(_W + "comment"):
        comment_id = comment.get(_W + "id")
        anchor, snippet = locations.get(comment_id, (None, ""))
        items.append({
            "id": comment_id,
            "author": comment.get(_W + "author", ""),
            "date": comment.get(_W + "date", ""),
            "text": "\n".join(_text(para) for para in comment.iter(_W + "p")),
            "paragraph_anchor": anchor,
            "snippet": snippet,
        })
    return {"ok": True, "count": len(items), "comments": items}


def comment_add(
    docx_path: str | Path, anchor: str, text: str, *, author: str = "WordCLI",
    expected_hash: str | None = None,
) -> dict[str, object]:
    """Add a comment that spans one body paragraph."""
    path = Path(docx_path).resolve()
    node = resolve_anchor(load_ir(path, use_cache=False), anchor, expected_hash=expected_hash)
    with ZipFile(path) as package:
        names = set(package.namelist())
        document = _read_xml(package, _DOCUMENT)
        types = _read_xml(package, _TYPES)
        comments = (_read_xml(package, _COMMENTS) if _COMMENTS in names else
                    etree.Element(_W + "comments", nsmap={"w": W_NS}))
        rels = (_read_xml(package, _RELS) if _RELS in names else
                etree.Element(f"{{{_REL_NS}}}Relationships", nsmap={None: _REL_NS}))

    paragraphs = document.findall(f"{_W}body/{_W}p")
    if not 1 <= node.index <= len(paragraphs):
        raise WordCLIError(f"Resolved paragraph {node.index} was not found in {_DOCUMENT}")
    paragraph = paragraphs[node.index - 1]
    try:
        ids = [int(item.get(_W + "id", "")) for item in comments.iterchildren(_W + "comment")]
    except ValueError as exc:
        raise WordCLIError(f"Invalid comment ID in {_COMMENTS}") from exc
    comment_id = str(max(ids, default=-1) + 1)
    date = datetime.now(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")
    comment = etree.SubElement(comments, _W + "comment", {
        _W + "id": comment_id, _W + "author": author, _W + "date": date,
    })
    run = etree.SubElement(etree.SubElement(comment, _W + "p"), _W + "r")
    etree.SubElement(run, _W + "t", {"{http://www.w3.org/XML/1998/namespace}space": "preserve"}).text = text

    properties = paragraph.find(_W + "pPr")
    marker = etree.Element(_W + "commentRangeStart", {_W + "id": comment_id})
    paragraph.insert(0 if properties is None else paragraph.index(properties) + 1, marker)
    etree.SubElement(paragraph, _W + "commentRangeEnd", {_W + "id": comment_id})
    run = etree.SubElement(paragraph, _W + "r")
    etree.SubElement(run, _W + "commentReference", {_W + "id": comment_id})

    relationships = rels.findall(_REL)
    relationship = next((item for item in relationships if item.get("Type") == COMMENTS_REL_TYPE), None)
    if relationship is None:
        used = {item.get("Id") for item in relationships}
        number = next(number for number in range(1, len(used) + 2) if f"rId{number}" not in used)
        relationship = etree.SubElement(rels, _REL, Id=f"rId{number}", Type=COMMENTS_REL_TYPE)
    relationship.set("Target", "comments.xml")
    relationship.attrib.pop("TargetMode", None)

    override = types.find(f"{_OVERRIDE}[@PartName='/{_COMMENTS}']")
    if override is None:
        override = etree.SubElement(types, _OVERRIDE, PartName=f"/{_COMMENTS}")
    override.set("ContentType", COMMENTS_CONTENT_TYPE)

    _rewrite(path, {_DOCUMENT: document, _COMMENTS: comments, _RELS: rels, _TYPES: types})
    return {"ok": True, "mode": "ooxml", "comment_id": comment_id,
            "anchor_id": node.anchor_id, "author": author, "text": text}


def comment_strip(docx_path: str | Path) -> dict[str, object]:
    """Remove comments and their markers from the main document package."""
    path = Path(docx_path).resolve()
    with ZipFile(path) as package:
        names = set(package.namelist())
        document = _read_xml(package, _DOCUMENT)
        count = (len(_read_xml(package, _COMMENTS).findall(_W + "comment"))
                 if _COMMENTS in names else 0)
        rels = _read_xml(package, _RELS) if _RELS in names else None
        types = _read_xml(package, _TYPES)

    markers = {_W + "commentRangeStart", _W + "commentRangeEnd", _W + "commentReference"}
    reference_runs = set()
    for marker in list(document.iter(*markers)):
        parent = marker.getparent()
        if marker.tag == _W + "commentReference" and parent.tag == _W + "r":
            reference_runs.add(parent)
        parent.remove(marker)
    for run in reference_runs:
        if all(child.tag == _W + "rPr" for child in run):
            run.getparent().remove(run)

    updates = {name: None for name in _COMMENT_PARTS}
    updates.update({_DOCUMENT: document, _TYPES: types})
    if rels is not None:
        for item in rels.findall(_REL):
            target = item.get("Target", "")
            part = normpath(target.lstrip("/") if target.startswith("/") else f"word/{target}")
            if item.get("Type") in _COMMENT_REL_TYPES or (
                item.get("TargetMode") != "External" and part in _COMMENT_PARTS
            ):
                rels.remove(item)
        updates[_RELS] = rels
    for item in types.findall(_OVERRIDE):
        if item.get("PartName", "").lstrip("/") in _COMMENT_PARTS:
            types.remove(item)

    _rewrite(path, updates)
    return {"ok": True, "mode": "ooxml", "removed_comments": count}

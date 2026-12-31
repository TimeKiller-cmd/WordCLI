from __future__ import annotations

import asyncio
import os
import sys
from pathlib import Path
from types import ModuleType

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from wordcli import com_engine, mcp_server

pytest.importorskip("mcp")
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from mcp.server.fastmcp.exceptions import ToolError


def _save(path, text="Sample Text", *, protected=False):
    doc = Document()
    doc.add_heading("Overview", 1)
    paragraph = doc.add_paragraph()
    paragraph.add_run(text).bold = True
    paragraph.add_run(" unchanged").italic = True
    if protected:
        paragraph._p.append(OxmlElement("w:hyperlink"))
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "Cell Text"
    doc.save(path)


@pytest.fixture
def sandbox(tmp_path):
    root = tmp_path / "root"
    root.mkdir()
    _save(root / "doc.docx")
    _save(tmp_path / "outside.docx")
    return root


@pytest.fixture
def writable(sandbox, monkeypatch):
    monkeypatch.setattr(com_engine, "is_open_in_word", lambda path: False)
    return mcp_server._build_server(str(sandbox), allow_write=True)


def _call(server, name, **arguments):
    _, structured = asyncio.run(server.call_tool(name, arguments))
    return structured


def _replace_args(server, path="doc.docx", **overrides):
    node = _call(server, "read", path=path, anchor="P2")["paragraphs"][0]
    return dict(path=path, anchor=node["anchor_id"], expected_hash=node["text_hash"],
                old="Sample Text", new="Edited Text") | overrides


def test_stdio_read_only(sandbox):
    source = str(Path(mcp_server.__file__).resolve().parents[1])
    launch = StdioServerParameters(
        command=sys.executable,
        args=["-B", "-c", "import sys; from wordcli.mcp_server import serve; serve(sys.argv[1])",
              str(sandbox)],
        env={"PYTHONPATH": source},
    )

    async def verify():
        async with stdio_client(launch) as (incoming, outgoing):
            async with ClientSession(incoming, outgoing) as client:
                await client.initialize()
                tools = (await client.list_tools()).tools
                assert {tool.name for tool in tools} == {"outline", "read", "search", "diff"}
                assert all(tool.annotations.readOnlyHint for tool in tools)
                outline = await client.call_tool("outline", {"path": "doc.docx"})
                assert not outline.isError
                assert outline.structuredContent["headings"][0]["text"] == "Overview"
                assert outline.structuredContent["path"] == "doc.docx"
                read = await client.call_tool("read", {"path": "doc.docx", "anchor": "P2"})
                assert read.structuredContent["paragraphs"][0]["text"] == "Sample Text unchanged"
                search = await client.call_tool("search", {"path": "doc.docx", "query": "text"})
                assert [hit["kind"] for hit in search.structuredContent["matches"]] == [
                    "paragraph", "table_cell",
                ]
                assert (await client.call_tool("replace", {})).isError

    asyncio.run(asyncio.wait_for(verify(), timeout=20))


def test_diff_delegation(sandbox, monkeypatch):
    server = mcp_server._build_server(str(sandbox))
    before = sandbox / "doc.docx"
    after = sandbox / "after.DOCX"
    _save(after, "Changed")
    module = ModuleType("wordcli.diff")

    def compare(first, second):
        assert Path(first) == before
        assert Path(second) == after
        return {"result": "changed"}

    module.diff_documents = compare
    monkeypatch.setitem(sys.modules, "wordcli.diff", module)
    assert _call(server, "diff", before=before.name, after=str(after)) == {"result": "changed"}
    for args in ({"before": "../outside.docx", "after": after.name},
                 {"before": before.name, "after": str(sandbox.parent / "outside.docx")}):
        with pytest.raises(ToolError, match="(Invalid document path|outside)"):
            _call(server, "diff", **args)


@pytest.mark.parametrize("path", ["../outside.docx", "doc.docx:other.docx", "doc.txt", "~$doc.docx"])
def test_forbidden_paths(sandbox, path):
    server = mcp_server._build_server(str(sandbox))
    with pytest.raises(ToolError, match="(Invalid document path|Expected a .docx)"):
        _call(server, "read", path=path)


def test_symlink_escape(sandbox):
    alias = sandbox / "alias.docx"
    try:
        alias.symlink_to(sandbox.parent / "outside.docx")
    except (NotImplementedError, PermissionError, OSError) as exc:
        pytest.skip(f"Cannot create symlinks: {exc}")
    with pytest.raises(ToolError, match="outside"):
        _call(mcp_server._build_server(str(sandbox)), "read", path=alias.name)


def test_hardlink_rejected(sandbox):
    alias = sandbox / "alias.docx"
    os.link(sandbox.parent / "outside.docx", alias)
    with pytest.raises(ToolError, match="without hard links"):
        _call(mcp_server._build_server(str(sandbox)), "read", path=alias.name)


def test_replace_preserves_runs(sandbox, writable):
    (tool,) = [t for t in asyncio.run(writable.list_tools()) if t.name == "replace"]
    assert "expected_hash" in tool.inputSchema["required"]
    args = _replace_args(writable)
    result = _call(writable, "replace", **args)
    assert result["replacements"] == 1
    assert result["old_hash"] == args["expected_hash"]
    assert result["new_hash"] != args["expected_hash"]
    edited, unchanged = Document(sandbox / "doc.docx").paragraphs[1].runs
    assert (edited.text, edited.bold, unchanged.text, unchanged.italic) == (
        "Edited Text", True, " unchanged", True,
    )


@pytest.mark.parametrize(("case", "message"), [
    ("missing", "expected_hash"), ("short", "full 8-digit"), ("stale", "expected hash"),
    ("ambiguous_text", "more than once"), ("ambiguous_anchor", "found 2"),
    ("protected", "protected Word content"), ("active", "open in Word"),
    ("active_late", "open in Word"), ("owner_file", "owner file exists"),
])
def test_replacement_refusals(sandbox, writable, monkeypatch, case, message):
    target = sandbox / "doc.docx"
    if case == "ambiguous_text":
        _save(target, "aaa")
    if case == "protected":
        _save(target, protected=True)
    args = _replace_args(writable)
    if case == "missing":
        del args["expected_hash"]
    if case == "short":
        args["expected_hash"] = args["expected_hash"][:6]
    if case == "stale":
        _save(target, "Sample Text plus external change")
        args["anchor"] = "P2"
    if case == "ambiguous_text":
        args["old"] = "aa"
    if case == "ambiguous_anchor":
        doc = Document(target)
        for paragraph in doc.paragraphs:
            paragraph._p.set(qn("w14:paraId"), "11111111")
        doc.save(target)
        args["anchor"] = "p_11111111"
    if case == "active":
        monkeypatch.setattr(com_engine, "is_open_in_word", lambda path: True)
    if case == "active_late":
        checks = iter((False, True))
        monkeypatch.setattr(com_engine, "is_open_in_word", lambda path: next(checks))
    if case == "owner_file":
        (sandbox / "~$c.docx").touch()
    before = target.read_bytes()
    with pytest.raises(ToolError, match=message):
        _call(writable, "replace", **args)
    assert target.read_bytes() == before


def test_changed_bytes_with_same_file_metadata(sandbox, writable, monkeypatch):
    from wordcli import patch_ooxml
    from zipfile import ZipFile

    target = sandbox / "doc.docx"
    with ZipFile(target, "a") as archive:
        archive.comment = b"v1"
    external = target.read_bytes()[:-2] + b"v2"
    replace = patch_ooxml.replace_text_in_paragraph

    def concurrent_write(*args, **kwargs):
        result = replace(*args, **kwargs)
        stat = target.stat()
        target.write_bytes(external)
        os.utime(target, ns=(stat.st_atime_ns, stat.st_mtime_ns))
        return result

    monkeypatch.setattr(patch_ooxml, "replace_text_in_paragraph", concurrent_write)
    with pytest.raises(ToolError, match="changed while preparing"):
        _call(writable, "replace", **_replace_args(writable))
    assert target.read_bytes() == external


def test_failed_final_replace_keeps_original(sandbox, writable, monkeypatch):
    target = sandbox / "doc.docx"
    before = target.read_bytes()
    replace = os.replace

    def refuse_final(source, destination):
        if destination == target:
            raise PermissionError("Destination is locked")
        replace(source, destination)

    monkeypatch.setattr(os, "replace", refuse_final)
    with pytest.raises(ToolError, match="Destination is locked"):
        _call(writable, "replace", **_replace_args(writable))
    assert target.read_bytes() == before
    assert not list(sandbox.glob(".wordcli_mcp_*"))

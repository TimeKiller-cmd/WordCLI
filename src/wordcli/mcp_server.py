"""Root-scoped WordCLI tools over MCP stdio."""

from __future__ import annotations

import os
import re
import stat
from pathlib import Path
from tempfile import TemporaryDirectory

from .ir import (
    AnchorConflictError,
    ProtectedContentError,
    WordCLIError,
    load_ir,
    render_outline_data,
    render_read_data,
    resolve_anchor,
    search_ir,
)


def _document(root: Path, path: str) -> Path:
    requested = Path(path)
    if requested.suffix.lower() != ".docx" or requested.name.startswith("~$"):
        raise WordCLIError("Expected a .docx document path.")
    candidate = root / requested
    if not candidate.is_relative_to(root):
        raise WordCLIError("Document is outside the configured root.")
    if any(part == ".." or ":" in part or Path(part).is_reserved()
           for part in candidate.relative_to(root).parts):
        raise WordCLIError("Invalid document path.")
    resolved = candidate.resolve()
    if not resolved.is_relative_to(root):
        raise WordCLIError("Document is outside the configured root.")
    if resolved.suffix.lower() != ".docx" or resolved.name.startswith("~$"):
        raise WordCLIError("Expected a .docx document path.")
    metadata = resolved.stat()
    if not stat.S_ISREG(metadata.st_mode) or metadata.st_nlink != 1:
        raise WordCLIError("Expected a regular .docx file without hard links.")
    return resolved


def _require_closed(path: Path) -> None:
    from .com_engine import is_open_in_word

    for marker in {"~$" + path.name, "~$" + path.name[2:]}:
        try:
            path.with_name(marker).lstat()
        except FileNotFoundError:
            continue
        raise WordCLIError("Word owner file exists; close the document before replacing text.")
    if is_open_in_word(path):
        raise WordCLIError("Document is open in Word; close it before replacing text.")


def _file_version(path: Path) -> tuple[int, ...]:
    metadata = path.stat()
    return (metadata.st_dev, metadata.st_ino, metadata.st_size,
            metadata.st_mtime_ns, metadata.st_ctime_ns)


def _replace(root: Path, path: str, anchor: str, expected_hash: str,
             old: str, new: str) -> dict[str, object]:
    from .patch_ooxml import replace_text_in_paragraph

    if not re.fullmatch(r"[0-9a-fA-F]{8}", expected_hash):
        raise AnchorConflictError("Expected the full 8-digit paragraph text hash from read or search.")
    if not old or any(character in new for character in "\r\n\t"):
        raise WordCLIError("Provide non-empty old text and replacement text without tabs or line breaks.")
    target = _document(root, path)
    _require_closed(target)
    version = _file_version(target)
    with TemporaryDirectory(dir=target.parent, prefix=".wordcli_mcp_") as directory:
        staged = Path(directory) / target.name
        original = target.read_bytes()
        staged.write_bytes(original)
        node = resolve_anchor(load_ir(staged, use_cache=False), anchor, expected_hash)
        if node.protection.any_protected:
            raise ProtectedContentError("Paragraph contains protected Word content.")
        first = node.text.find(old)
        if first >= 0 and node.text.find(old, first + 1) >= 0:
            raise AnchorConflictError("Old text occurs more than once in the paragraph.")
        result = replace_text_in_paragraph(staged, anchor, old, new, expected_hash=expected_hash)
        _require_closed(target)
        if (_document(root, path) != target or _file_version(target) != version
                or target.read_bytes() != original):
            raise AnchorConflictError("Document changed while preparing the replacement; read it again.")
        os.replace(staged, target)
    return result


def _build_server(root: str, allow_write: bool = False):
    from mcp.server.fastmcp import FastMCP
    from mcp.types import ToolAnnotations

    directory = Path(root).resolve(strict=True)
    if not directory.is_dir():
        raise WordCLIError("MCP root must be a directory.")
    server = FastMCP("wordcli")
    read_only = ToolAnnotations(readOnlyHint=True, destructiveHint=False, openWorldHint=False)

    @server.tool(annotations=read_only)
    def outline(path: str) -> dict[str, object]:
        """List headings, tables and images in a DOCX under the server root."""
        result = render_outline_data(load_ir(_document(directory, path), use_cache=False))
        result["path"] = str(Path(str(result["path"])).relative_to(directory))
        return result

    @server.tool(annotations=read_only)
    def read(path: str, section: str | None = None, anchor: str | None = None,
             table_id: str | None = None) -> dict[str, object]:
        """Read DOCX body text and hashes, optionally filtered by section, anchor or table."""
        return render_read_data(load_ir(_document(directory, path), use_cache=False),
                                section=section, anchor=anchor, table_id=table_id)

    @server.tool(annotations=read_only)
    def search(path: str, query: str, case_sensitive: bool = False) -> dict[str, object]:
        """Find literal text in DOCX body paragraphs and table cells."""
        if not query:
            raise WordCLIError("Search query must not be empty.")
        document = load_ir(_document(directory, path), use_cache=False)
        return {"ok": True, "matches": search_ir(document, query, case_sensitive)}

    @server.tool(annotations=read_only)
    def diff(before: str, after: str) -> dict[str, object]:
        """Compare two DOCX documents under the server root."""
        before_path = _document(directory, before)
        after_path = _document(directory, after)
        from .diff import diff_documents

        return diff_documents(before_path, after_path)

    if allow_write:
        @server.tool(annotations=ToolAnnotations(
            readOnlyHint=False, destructiveHint=True, openWorldHint=False,
        ))
        def replace(path: str, anchor: str, expected_hash: str, old: str, new: str) -> dict[str, object]:
            """Replace one unique match in an unprotected paragraph of a closed DOCX."""
            return _replace(directory, path, anchor, expected_hash, old, new)

    return server


def serve(root: str, allow_write: bool = False) -> None:
    """Run the root-scoped WordCLI MCP server on stdin/stdout."""
    _build_server(root, allow_write=allow_write).run(transport="stdio")

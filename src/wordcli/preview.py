"""Preview offline text and cell patches against an immutable input snapshot."""
import hashlib
import json
import os
import re
import tempfile
from pathlib import Path
from zipfile import BadZipFile

from docx.opc.exceptions import PackageNotFoundError
from lxml.etree import XMLSyntaxError

from . import patch_ooxml
from .ir import AnchorConflictError, WordCLIError


_FIELDS = {
    "replace": {"id", "old", "new"},
    "delete": {"id"},
    "insert": {"text"},
    "table_set": {"id", "cell", "value"},
}


def _operations(raw: bytes) -> list[dict]:
    ops = json.loads(raw.decode("utf-8-sig"))
    if not isinstance(ops, list) or not ops:
        raise WordCLIError("Expected a nonempty JSON array of patch operations.")
    for index, op in enumerate(ops, 1):
        if not isinstance(op, dict) or not all(isinstance(v, str) for v in op.values()):
            raise WordCLIError(f"Operation {index}: expected an object of string fields.")
        kind = op.get("op")
        if kind not in _FIELDS:
            raise WordCLIError(f"Operation {index}: unsupported patch operation.")
        required = _FIELDS[kind] | {"op"}
        if kind != "table_set":
            required.add("hash")
        if kind == "insert":
            if ("before" in op) == ("after" in op):
                raise WordCLIError("Insert requires either before or after.")
            required.add("before" if "before" in op else "after")
        if set(op) != required or ("hash" in op and not re.fullmatch(r"[a-fA-F0-9]{8}", op["hash"])):
            raise WordCLIError(f"Operation {index}: required fields: {sorted(required)}")
        if kind == "replace" and not op["old"]:
            raise WordCLIError("An empty search string cannot be replaced.")
        if kind == "replace" and any(ch in op["new"] for ch in "\t\r\n"):
            raise WordCLIError("For paragraph breaks, use a separate insert operation.")
    return ops


def _closed(path: Path) -> None:
    from .com_engine import is_open_in_word

    if any(path.with_name("~$" + name).exists() for name in (path.name, path.name[2:])) or is_open_in_word(path):
        raise WordCLIError("Close Word before offline patching, or use batch --mode com.")


def preview_patch(file: str, ops_path: str, apply: str | None = None) -> dict:
    from .diff import diff_documents

    path = Path(file).absolute()
    if path.is_symlink() or path.suffix.lower() != ".docx" or not path.is_file():
        raise WordCLIError("Expected a regular .docx file.")
    path = path.resolve()
    _closed(path)
    raw = Path(ops_path).read_bytes()
    ops = _operations(raw)
    original = path.read_bytes()
    source = hashlib.sha256(original).hexdigest()
    token = hashlib.sha256(json.dumps(
        [str(path), source, ops], sort_keys=True, ensure_ascii=False
    ).encode()).hexdigest()
    if apply is not None and apply != token:
        raise AnchorConflictError("Preview expired: path, document or operations changed.")

    # Stage on the destination volume for atomic replacement. Preview never
    # places a draft next to the original (e.g. a watched sync folder).
    with tempfile.TemporaryDirectory(dir=path.parent if apply else None) as folder:
        before = Path(folder) / "before.docx"
        after = Path(folder) / "after.docx"
        before.write_bytes(original)
        after.write_bytes(original)
        try:
            result = patch_ooxml.apply_batch(after, ops)
        except (BadZipFile, PackageNotFoundError, XMLSyntaxError, KeyError) as exc:
            raise WordCLIError("Cannot patch an invalid document package.") from exc
        for op, entry in zip(ops, result["results"], strict=True):
            if op["op"] == "table_set" and entry["after_value"] != op["value"]:
                raise WordCLIError("Cannot replace this cell without retaining extra content.")
        diff = diff_documents(str(before), str(after))
        if apply is not None:
            _closed(path)
        if path.is_symlink() or path.read_bytes() != original:
            raise AnchorConflictError("Document changed during patch preparation.")
        if apply is not None:
            if not diff["changed"]:
                raise WordCLIError("No reviewable content change; original left intact.")
            os.replace(after, path)
    return {"ok": True, "applied": apply is not None, "preview_token": token,
            "source_sha256": source, "count": len(ops), "changes": diff["changes"]}

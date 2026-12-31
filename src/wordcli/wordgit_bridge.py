"""Subprocess bridge for the WordGit CLI."""

import json
import os
import re
import shutil
import subprocess
from pathlib import Path
from textwrap import dedent

def find_wordgit_bin() -> Path | None:
    configured = os.environ.get("WORDGIT_BIN")
    if configured:
        candidate = Path(configured)
        if candidate.is_file():
            return candidate.resolve()
    found = shutil.which("wordgit")
    return Path(found).resolve() if found else None


def _run_wordgit(
    args: list[str], *, env_override: dict[str, str] | None = None, timeout: int = 30
) -> dict:
    binary = find_wordgit_bin()
    if binary is None:
        return {
            "ok": False,
            "returncode": 127,
            "command": args,
            "stdout": "",
            "stderr": "wordgit.exe not found",
        }
    command = [str(binary), *args]
    proc = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=None if env_override is None else {**os.environ, **env_override},
        timeout=timeout,
    )
    return {
        "ok": proc.returncode == 0,
        "returncode": proc.returncode,
        "command": command,
        "stdout": proc.stdout.strip(),
        "stderr": proc.stderr.strip(),
    }


def wordgit_version() -> dict:
    return _run_wordgit(["version"])


def wordgit_status(docx_path: str | Path) -> dict:
    result = _run_wordgit(["status", str(Path(docx_path).resolve())])
    try:
        status = json.loads(result["stdout"])
    except json.JSONDecodeError:
        return result
    if isinstance(status, dict):
        result["status"] = status
        result["branch"] = status.get("branch")
        result["head"] = status.get("head")
        result["working_state"] = status.get("working_state") if status.get("working_state") is not None else status.get("workingState")
        result["repository"] = status.get("repository")
    return result


def _parse_commits(stdout: str) -> list[dict]:
    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError:
        return _parse_text_commits(stdout)

    if isinstance(payload, dict):
        payload = payload.get("commits") or payload.get("history") or [payload]
    if not isinstance(payload, list):
        return []
    out = []
    for entry in payload:
        if not isinstance(entry, dict):
            continue
        h = entry.get("hash") or entry.get("id") or entry.get("shortId")
        if h:
            out.append({
                "hash": h,
                "author": entry.get("author"),
                "date": entry.get("date"),
                "message": entry.get("message") or entry.get("subject") or "",
            })
    return out


_WORDGIT_ONELINE_RE = re.compile(
    r"^([0-9a-f]{7,40})\s{2,}(\S+)\s{2,}(.*?)(?:\s+·\s+(.+))?$",
    re.IGNORECASE,
)


def _parse_text_commits(stdout: str) -> list[dict]:
    blocks = re.split(r"(?mi)^commit[ \t]+([0-9a-f]+)\b[^\n]*$", stdout)
    if len(blocks) > 1:
        commits = []
        for commit_hash, body in zip(blocks[1::2], blocks[2::2]):
            commit = dict(hash=commit_hash, author=None, date=None, message="")
            lines = body.splitlines()[1:]
            for index, line in enumerate(lines):
                label, separator, value = line.partition(":")
                field = label.strip().lower()
                if separator and field in ("author", "date", "authordate"):
                    commit["author" if field == "author" else "date"] = value.strip()
                elif not (separator and field in ("merge", "commit", "commitdate")):
                    if separator and field == "message":
                        lines[index] = value.lstrip()
                    commit["message"] = dedent("\n".join(lines[index:])).strip()
                    break
            commits.append(commit)
        return commits

    commits = []
    for raw_line in stdout.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        m = _WORDGIT_ONELINE_RE.match(line)
        if m:
            commits.append({
                "hash": m.group(1),
                "date": m.group(2),
                "message": m.group(3).strip(),
                "author": m.group(4).strip() if m.group(4) else None,
            })
    return commits


def wordgit_log(docx_path: str | Path) -> dict:
    result = _run_wordgit(["log", str(Path(docx_path).resolve())])
    commits = _parse_commits(result["stdout"])
    result.update(commits=commits, commit_count=len(commits))
    return result


def wordgit_commit(
    docx_path: str | Path, message: str, author: str | None = None
) -> dict:
    args = ["commit", str(Path(docx_path).resolve()), "-m", message]
    if author is not None:
        args.extend(["--author", author])
    return _run_wordgit(args)

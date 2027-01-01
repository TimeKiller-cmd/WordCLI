"""Command-line interface for WordCLI."""

import argparse
import json
import re
import sys


class _UsageError(Exception):
    pass


class _Parser(argparse.ArgumentParser):
    def error(self, message):
        raise _UsageError(message)


def _json_option(parser):
    parser.add_argument("--json", action="store_true", default=argparse.SUPPRESS,
                        help="emit JSON output")


def _parser():
    from . import __version__

    parser = _Parser(prog="wordcli", allow_abbrev=False)
    parser.add_argument("--version", action="version", version=f"wordcli {__version__}")
    _json_option(parser)
    commands = parser.add_subparsers(dest="command", required=True)

    def add(group, name, *, file=True, **options):
        command = group.add_parser(name, allow_abbrev=False, **options)
        _json_option(command)
        if file:
            command.add_argument("file")
        return command

    add(commands, "outline")
    diff = add(commands, "diff", file=False)
    diff.add_argument("before")
    diff.add_argument("after")
    patch = add(
        commands, "patch",
        description="Preview or apply edits to a closed .docx file. By default, "
                    "preview changes without writing to the original document.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""ops.json: a nonempty UTF-8 JSON array of operations. Each example shows
the required fields for that operation; all values are strings.
[
  {"op": "replace", "id": "p_1234ABCD", "hash": "0123abcd", "old": "Draft", "new": "Final"},
  {"op": "insert", "after": "p_2345ABCD", "hash": "1234abcd", "text": "New paragraph"},
  {"op": "delete", "id": "p_3456ABCD", "hash": "2345abcd"},
  {"op": "table_set", "id": "T1", "cell": "B2", "value": "Approved"}
]

Use the paragraph IDs and 8-digit hexadecimal hashes from wordcli read.
For insert, use either "before" or "after", not both, and supply the
anchor paragraph's hash. For table_set, use a table ID and an A1-style
cell reference (such as B2); no hash is needed.

Preview: wordcli patch sample.docx --ops ops.json --json
Apply:   wordcli patch sample.docx --ops ops.json --apply PREVIEW_TOKEN
Use the preview_token from the preview with the same document and operations.
""",
    )
    patch.add_argument("--ops", required=True, metavar="OPS_JSON", help="path to the operations file")
    patch.add_argument("--apply", metavar="PREVIEW_TOKEN",
                       help="apply a verified preview; omitted means dry run")
    server = commands.add_parser("mcp", allow_abbrev=False, help="serve MCP over stdio")
    server.add_argument("--root", required=True)
    server.add_argument("--allow-write", action="store_true")
    read = add(commands, "read")
    read.add_argument("--section")
    read.add_argument("--id")
    read.add_argument("--table")
    read.add_argument("--runs", action="store_true", help="return per-run local formatting breakdown (requires --id)")
    search = add(commands, "search")
    search.add_argument("query")
    search.add_argument("--case-sensitive", action="store_true")

    replace = add(commands, "replace")
    for option in ("--id", "--old", "--new"):
        replace.add_argument(option, required=True)
    replace.add_argument("--hash")
    replace.add_argument("--mode", choices=("auto", "ooxml", "com"), default="auto")
    replace.add_argument("--allow-protected", action="store_true")
    replace.add_argument("--all", action="store_true")
    replace.add_argument("--color", help="RGB hex color e.g. #C00000")
    replace.add_argument("--bold", action=argparse.BooleanOptionalAction, default=None)
    replace.add_argument("--italic", action=argparse.BooleanOptionalAction, default=None)
    replace.add_argument("--save", action="store_true", help="save in Word after COM edit")
    replace.add_argument("--commit")

    insert = add(commands, "insert")
    position = insert.add_mutually_exclusive_group(required=True)
    position.add_argument("--after")
    position.add_argument("--before")
    insert.add_argument("--text", required=True)
    insert.add_argument("--style")
    insert.add_argument("--hash")
    insert.add_argument("--mode", choices=("auto", "ooxml", "com"), default="auto")
    insert.add_argument("--save", action="store_true")
    insert.add_argument("--commit")

    delete = add(commands, "delete")
    delete.add_argument("--id", required=True)
    delete.add_argument("--hash")
    delete.add_argument("--allow-protected", action="store_true")

    batch = add(commands, "batch")
    batch.add_argument("--ops", required=True)
    for edit in (delete, batch):
        edit.add_argument("--mode", choices=("auto", "ooxml", "com"), default="auto")
        edit.add_argument("--save", action="store_true")
        edit.add_argument("--commit")

    toc = add(commands, "toc", file=False).add_subparsers(dest="action", required=True)
    toc_update = add(toc, "update")
    toc_update.add_argument("--save", action="store_true")
    toc_update.add_argument("--commit")

    build = add(commands, "build")
    build.add_argument("--out", required=True)
    build.add_argument("--profile", choices=("daily", "thesis"), default="daily")
    build.add_argument("--template")

    image = add(commands, "image", file=False).add_subparsers(dest="action", required=True)
    img_insert = add(image, "insert")
    img_pos = img_insert.add_mutually_exclusive_group(required=True)
    img_pos.add_argument("--after")
    img_pos.add_argument("--before")
    img_insert.add_argument("--file", dest="image_file", required=True)
    img_insert.add_argument("--width-cm", type=float, default=12.0)
    img_insert.add_argument("--caption")
    img_insert.add_argument("--hash")
    img_insert.add_argument("--mode", choices=("auto", "ooxml", "com"), default="auto")
    img_insert.add_argument("--save", action="store_true")
    img_insert.add_argument("--commit")

    table = add(commands, "table", file=False).add_subparsers(dest="action", required=True)
    add(table, "get").add_argument("--id", required=True)
    table_set = add(table, "set")
    for option in ("--id", "--cell", "--value"):
        table_set.add_argument(option, required=True)
    table_set.add_argument("--mode", choices=("auto", "ooxml", "com"), default="auto")
    table_set.add_argument("--save", action="store_true")
    table_set.add_argument("--commit")
    table_add = add(table, "add-row")
    table_add.add_argument("--id", required=True)
    vals_group = table_add.add_mutually_exclusive_group(required=True)
    vals_group.add_argument("--values")
    vals_group.add_argument("--values-file", help="path to JSON array file, or '-' for stdin")
    table_add.add_argument("--index", type=int)
    table_add.add_argument("--commit")
    table_del = add(table, "del-row")
    table_del.add_argument("--id", required=True)
    table_del.add_argument("--row", required=True, type=int)
    table_del.add_argument("--commit")
    table_csv = add(table, "import-csv")
    table_csv.add_argument("--id", required=True)
    table_csv.add_argument("--csv", required=True)
    table_csv.add_argument("--replace-body", action="store_true")
    table_csv.add_argument("--skip-header", action="store_true")
    table_csv.add_argument("--header", choices=("auto", "match", "skip", "keep"), default="auto")
    table_csv.add_argument("--commit")

    layout = add(commands, "layout", file=False).add_subparsers(dest="action", required=True)
    layout_chk = add(layout, "check")
    layout_chk.add_argument("--pdf")
    layout_chk.add_argument("--fast", action="store_true", help="fast Word COM pagination check (no PDF export)")
    layout_fix = add(layout, "fix")
    for option in ("--no-tables", "--no-headings", "--no-images"):
        layout_fix.add_argument(option, action="store_true")
    layout_fix.add_argument("--commit")

    comment = add(commands, "comment", file=False).add_subparsers(dest="action", required=True)
    add(comment, "list")
    comment_add = add(comment, "add")
    comment_add.add_argument("--id", required=True)
    comment_add.add_argument("--text", required=True)
    comment_add.add_argument("--author", default="WordCLI")
    comment_add.add_argument("--hash")
    comment_add.add_argument("--commit")
    add(comment, "strip").add_argument("--commit")
    render = add(commands, "render")
    render.add_argument("--pages", required=True)
    render.add_argument("--out", required=True)
    render.add_argument("--dpi", type=int, default=150)
    render.add_argument("--pdf")

    git = add(commands, "git", file=False).add_subparsers(dest="action", required=True)
    add(git, "status")
    add(git, "log")
    commit = add(git, "commit")
    commit.add_argument("-m", dest="message", required=True)
    commit.add_argument("--author")
    add(git, "version", file=False)

    style = add(commands, "style", file=False).add_subparsers(dest="action", required=True)
    style_check = add(style, "check")
    style_check.add_argument("--profile", default="daily")
    add(style, "profiles", file=False)
    style_apply = add(style, "apply")
    style_apply.add_argument("--profile", choices=("daily", "thesis"), required=True)
    style_apply.add_argument("--out", help="optional output path to save normalized copy without modifying source")
    style_apply.add_argument("--overwrite", action="store_true", help="allow overwriting an existing --out file")
    style_apply.add_argument("--commit")
    return parser


def _use_com(args) -> bool:
    mode = getattr(args, "mode", "ooxml")
    if mode == "com":
        return True
    if mode == "auto":
        from .com_engine import is_open_in_word

        return is_open_in_word(args.file)
    return False


def _replace(args):
    if not _use_com(args):
        from .patch_ooxml import replace_text_in_paragraph

        return replace_text_in_paragraph(
            args.file, args.id, args.old, args.new, expected_hash=args.hash,
            allow_protected=args.allow_protected, replace_all=args.all,
            color=args.color, bold=args.bold, italic=args.italic,
        )

    from . import ir
    from .com_engine import replace_in_active_doc

    if args.all or args.allow_protected:
        raise ir.WordCLIError("COM mode does not support --all or --allow-protected.")
    if args.commit is not None and not args.save:
        raise ir.WordCLIError("COM edits are not saved by default. Pass --save with --commit, or save in Word first.")
    document = ir.load_ir(args.file, use_cache=False)
    paragraph = ir.resolve_anchor(document, args.id, expected_hash=args.hash)
    if paragraph.protection.any_protected:
        raise ir.ProtectedContentError(f"Paragraph {args.id!r} contains protected content.")
    return replace_in_active_doc(
        args.file, paragraph.index, args.old, args.new,
        expected_text=paragraph.text, color=args.color, bold=args.bold,
        italic=args.italic, save=args.save,
    )


def _require_save_for_commit(args):
    if args.commit is not None and not args.save:
        from .ir import WordCLIError

        raise WordCLIError("Pass --save with --commit in COM mode.")


def _table_index(table_id):
    from .ir import WordCLIError

    match = re.fullmatch(r"T([1-9][0-9]*)", table_id.strip().upper()) if isinstance(table_id, str) else None
    if match is None:
        raise WordCLIError(f"Invalid table ID: {table_id!r}")
    return int(match[1])


def _delete(args):
    from . import ir, patch_ooxml

    if not _use_com(args):
        return patch_ooxml.delete_paragraph(
            args.file, args.id, expected_hash=args.hash, allow_protected=args.allow_protected,
        )

    _require_save_for_commit(args)
    from .com_engine import delete_paragraph_in_active_doc

    document = ir.load_ir(args.file, use_cache=False)
    paragraph = ir.resolve_anchor(document, args.id, expected_hash=args.hash)
    if paragraph.protection.any_protected and not args.allow_protected:
        raise ir.ProtectedContentError(f"Paragraph {args.id!r} contains protected content.")
    return delete_paragraph_in_active_doc(
        args.file, paragraph.index, expected_text=paragraph.text,
        allow_protected=args.allow_protected, save=args.save,
    )


def _batch(args):
    from . import ir, patch_ooxml

    with open(args.ops, encoding="utf-8") as source:
        ops = json.load(source)
    if not isinstance(ops, list) or not all(isinstance(op, dict) for op in ops):
        raise ir.WordCLIError("Batch operations must be a JSON list of objects.")
    if not _use_com(args):
        return patch_ooxml.apply_batch(args.file, ops)

    _require_save_for_commit(args)
    from .com_engine import apply_batch_in_active_doc

    document = ir.load_ir(args.file, use_cache=False)
    com_ops = []
    for original in ops:
        op = original.copy()
        kind = op.get("op")
        if kind == "table_set":
            op["table_index"] = _table_index(op.pop("table_id", op.pop("id", None)))
            cell = op.pop("cell", None)
            if not isinstance(cell, str):
                raise ir.WordCLIError(f"Invalid cell reference: {cell!r}")
            op["row"], op["col"] = patch_ooxml.parse_cell_ref(cell)
            required = ("value",)
        elif kind in ("replace", "delete", "insert", "image_insert"):
            if kind in ("insert", "image_insert"):
                positions = [position for position in ("after", "before") if op.get(position) is not None]
                if len(positions) != 1:
                    raise ir.WordCLIError(f"Batch {kind} requires exactly one of after or before.")
                op["position"] = positions[0]
                anchor = op.pop(positions[0])
            else:
                anchor = op.pop("id", None)
            expected_hash = op.pop("hash", op.pop("expected_hash", None))
            if not isinstance(anchor, str) or (expected_hash is not None and not isinstance(expected_hash, str)):
                raise ir.WordCLIError("Batch anchors and hashes must be strings.")
            paragraph = ir.resolve_anchor(document, anchor, expected_hash=expected_hash)
            allow_protected = op.get("allow_protected", False)
            if kind == "delete" and not isinstance(allow_protected, bool):
                raise ir.WordCLIError("allow_protected must be a boolean.")
            if kind == "replace" and (allow_protected or op.get("all")):
                raise ir.WordCLIError("COM replace does not support all or allow_protected.")
            if kind in ("delete", "replace") and paragraph.protection.any_protected and not allow_protected:
                raise ir.ProtectedContentError(f"Paragraph {anchor!r} contains protected content.")
            op["paragraph_index"] = paragraph.index
            op["expected_text"] = paragraph.text
            required = {"replace": ("old", "new"), "delete": (), "insert": ("text",),
                        "image_insert": ("file",)}[kind]
        else:
            raise ir.WordCLIError(f"Unsupported Word batch operation: {kind!r}")
        for field in required:
            if not isinstance(op.get(field), str):
                raise ir.WordCLIError(f"Batch {kind} requires a string field {field!r}.")
        com_ops.append(op)
    return apply_batch_in_active_doc(args.file, com_ops, save=args.save)


def _dispatch(args):
    command = args.command
    if command == "diff":
        from zipfile import BadZipFile
        from docx.opc.exceptions import PackageNotFoundError
        from lxml.etree import XMLSyntaxError
        from .diff import diff_documents, render_diff
        from .ir import WordCLIError
        try:
            result = diff_documents(args.before, args.after)
        except (BadZipFile, PackageNotFoundError, XMLSyntaxError, KeyError) as exc:
            raise WordCLIError(f"Cannot compare DOCX packages: {exc}") from exc
        return result if getattr(args, "json", False) else render_diff(result)
    if command == "patch":
        from .preview import preview_patch
        return preview_patch(args.file, args.ops, args.apply)
    if command in {"outline", "read", "search"}:
        from . import ir

        if command == "read" and args.runs:
            if not args.id:
                raise ir.WordCLIError("read --runs requires --id <anchor>.")
            return ir.read_paragraph_runs(args.file, args.id)
        document = ir.load_ir(args.file)
        if command == "outline":
            return ir.render_outline_data(document) if getattr(args, "json", False) else ir.render_outline(document)
        if command == "read":
            if getattr(args, "json", False):
                return ir.render_read_data(
                    document, section=args.section, anchor=args.id, table_id=args.table,
                )
            return ir.render_markdown_view(
                document, section=args.section, anchor=args.id, table_id=args.table,
            )
        return ir.search_ir(document, args.query, case_sensitive=args.case_sensitive)
    if command == "replace":
        return _replace(args)
    if command == "delete":
        return _delete(args)
    if command == "batch":
        return _batch(args)
    if command == "toc":
        _require_save_for_commit(args)
        from .com_engine import update_toc_and_fields

        return update_toc_and_fields(args.file, save=args.save)
    if command == "build":
        from .builder import build_docx_from_markdown

        return build_docx_from_markdown(
            args.file, args.out, profile=args.profile, template_path=args.template,
        )
    if command == "table" and args.action in {"add-row", "del-row", "import-csv"}:
        from . import table_ops

        if args.action == "add-row":
            values = table_ops.parse_row_values(values=args.values, values_file=args.values_file)
            return table_ops.table_add_row(args.file, args.id, values, index=args.index)
        if args.action == "del-row":
            return table_ops.table_del_row(args.file, args.id, args.row)
        return table_ops.table_import_csv(
            args.file, args.id, args.csv, replace_body=args.replace_body,
            skip_header=args.skip_header, header_mode=args.header,
        )
    if command == "comment":
        from . import comments

        if args.action == "list":
            return comments.comment_list(args.file)
        if args.action == "add":
            return comments.comment_add(
                args.file, args.id, args.text, author=args.author, expected_hash=args.hash,
            )
        return comments.comment_strip(args.file)
    if command in {"insert", "table", "image"}:
        from . import ir, patch_ooxml

        if command == "insert":
            if _use_com(args):
                from .com_engine import insert_paragraph_in_active_doc

                if args.commit is not None and not args.save:
                    raise ir.WordCLIError("Pass --save with --commit in COM mode.")
                anchor = args.after if args.after is not None else args.before
                pos = "after" if args.after is not None else "before"
                para = ir.resolve_anchor(ir.load_ir(args.file, use_cache=False), anchor, expected_hash=args.hash)
                return insert_paragraph_in_active_doc(
                    args.file, para.index, position=pos, text=args.text,
                    expected_text=para.text, save=args.save, style=args.style,
                )
            return patch_ooxml.insert_paragraph(
                args.file, after=args.after, before=args.before, text=args.text,
                style=args.style, expected_hash=args.hash,
            )
        if command == "image":
            if _use_com(args):
                from .com_engine import insert_image_in_active_doc

                if args.commit is not None and not args.save:
                    raise ir.WordCLIError("Pass --save with --commit in COM mode.")
                anchor = args.after if args.after is not None else args.before
                pos = "after" if args.after is not None else "before"
                para = ir.resolve_anchor(ir.load_ir(args.file, use_cache=False), anchor, expected_hash=args.hash)
                return insert_image_in_active_doc(
                    args.file, para.index, position=pos, image_path=args.image_file,
                    width_cm=args.width_cm, caption=args.caption,
                    expected_text=para.text, save=args.save,
                )
            return patch_ooxml.insert_image(
                args.file, after=args.after, before=args.before,
                image_path=args.image_file, width_cm=args.width_cm,
                caption=args.caption, expected_hash=args.hash,
            )
        if args.action == "get":
            return patch_ooxml.table_get(args.file, args.id)
        if _use_com(args):
            from .com_engine import table_set_in_active_doc

            if args.commit is not None and not args.save:
                raise ir.WordCLIError("Pass --save with --commit in COM mode.")
            table_index = _table_index(args.id)
            row, col = patch_ooxml.parse_cell_ref(args.cell)
            return table_set_in_active_doc(
                args.file, table_index, row, col, args.value, save=args.save,
            )
        return patch_ooxml.table_set(args.file, args.id, args.cell, args.value)
    if command == "layout":
        if args.action == "fix":
            from .layout_fix import fix_layout

            return fix_layout(
                args.file, fix_tables=not args.no_tables,
                fix_headings=not args.no_headings, fix_images=not args.no_images,
            )
        if args.fast:
            from .com_engine import com_layout_check

            return com_layout_check(args.file)
        from .com_engine import layout_check

        return layout_check(args.file, pdf_path=args.pdf)
    if command == "render":
        from .com_engine import render_pages

        return render_pages(args.file, args.pages, args.out, dpi=args.dpi, pdf_path=args.pdf)
    if command == "style":
        from . import style_check

        if args.action == "profiles":
            return {"ok": True, "profiles": style_check.list_profiles()}
        if args.action == "apply":
            return style_check.apply_style_profile(
                args.file, profile_name=args.profile, out_path=args.out, overwrite=args.overwrite,
            )
        return style_check.check_style(args.file, profile_name=args.profile)

    from . import wordgit_bridge

    if args.action == "status":
        return wordgit_bridge.wordgit_status(args.file)
    if args.action == "log":
        return wordgit_bridge.wordgit_log(args.file)
    if args.action == "commit":
        from . import ir
        from .com_engine import is_doc_saved_in_word

        if not is_doc_saved_in_word(args.file):
            raise ir.WordCLIError("Document has unsaved edits in Word. Save in Word before running git commit.")
        return wordgit_bridge.wordgit_commit(args.file, args.message, author=args.author)
    return wordgit_bridge.wordgit_version()


def _print_json(value, stream=None, *, indent=None):
    stream = sys.stdout if stream is None else stream
    payload = json.dumps(value, ensure_ascii=False, default=str, indent=indent)
    if hasattr(stream, "buffer"):
        stream.flush()
        stream.buffer.write((payload + "\n").encode("utf-8"))
        stream.buffer.flush()
    else:
        print(payload, file=stream)


def _report_error(error, json_output):
    if json_output:
        _print_json({"ok": False, "error_type": type(error).__name__, "error": str(error)},
                    stream=sys.stderr)
    else:
        print(f"wordcli: {error}", file=sys.stderr)


def main(argv: list[str] | None = None) -> int:
    """Run one command and return its process exit status."""
    arguments = sys.argv[1:] if argv is None else argv
    parser = _parser()
    try:
        args = parser.parse_args(arguments)
    except _UsageError as error:
        option_end = arguments.index("--") if "--" in arguments else len(arguments)
        json_output = "--json" in arguments[:option_end]
        if not json_output:
            parser.print_usage(sys.stderr)
        _report_error(error, json_output)
        return 2
    except SystemExit as exit_request:
        return int(exit_request.code or 0)

    from .ir import AnchorConflictError, ProtectedContentError, WordCLIError

    json_output = getattr(args, "json", False)
    try:
        if args.command == "mcp":
            try:
                from .mcp_server import serve
                serve(args.root, allow_write=args.allow_write)
            except ImportError as exc:
                raise WordCLIError(f"Install wordcli[mcp] to run the server: {exc}") from exc
            return 0
        result = _dispatch(args)
        failed = isinstance(result, dict) and result.get("ok") is False
        message = getattr(args, "commit", None)
        if message is not None and not failed:
            from .wordgit_bridge import wordgit_commit

            commit_target = getattr(args, "out", None) or args.file
            commit = wordgit_commit(commit_target, message)
            failed = isinstance(commit, dict) and commit.get("ok") is False
            result = {**result, "commit": commit} if isinstance(result, dict) else {
                "result": result, "commit": commit,
            }
        if not json_output and isinstance(result, str):
            print(result)
        else:
            _print_json(result, indent=None if json_output else 2)
        return int(failed)
    except AnchorConflictError as error:
        _report_error(error, json_output)
        return 2
    except ProtectedContentError as error:
        _report_error(error, json_output)
        return 3
    except (WordCLIError, OSError, RuntimeError, ValueError) as error:
        _report_error(error, json_output)
        return 1

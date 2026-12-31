---
name: wordcli
description: Use `wordcli` to read, search, edit, style, insert images/paragraphs, update tables, manage comments, check formatting profiles (`daily` / `thesis`), check/fix layout, render pages, and optionally commit WordGit versions on `.docx` files as cleanly as editing Markdown. Automatically switches between offline OOXML and live Microsoft Word COM on Windows when a document is open.
---

# WordCLI — AI-Native Word (`.docx`) Workflow & Formatting Profiles

Check `wordcli --help` first. In 0.5 development builds use `diff old.docx new.docx --json` for body text, table cells and embedded image content. For closed documents, prefer `patch file.docx --ops ops.json --json` (preview), inspect the changes, then repeat with `--apply PREVIEW_TOKEN` only for authorized edits. Read anchors and hashes again on conflict. See docs/preview-and-mcp.md. Never treat an empty content diff as proof that formatting, fields or pagination are unchanged.

Use `wordcli` whenever inspecting, editing, formatting, or verifying `.docx` documents.

## Formatting Standards (Two Built-In Profiles)

When **editing an existing document**, preserve its existing styles, numbering, fonts, and layout unless the user asks to reformat.
When **creating a new document or unifying formatting**, choose the matching profile and verify with `wordcli style check --profile <daily|thesis>`:

### 1. `daily` — 日常工程 / 技术文档规范（`profiles/daily.json`）
- **页面**：A4（`21.0 × 29.7 cm`），页边距上下 `2.54 cm`、左右 `3.17 cm`。
- **正文**：中文 **宋体**、英文与数字 **Times New Roman**，**小四（`12 pt`）**，**1.5 倍行距**，**首行缩进 2 字符**。
- **标题**：黑体 + Times New Roman 加粗，首行不缩进：一级标题三号（`16 pt`）、二级标题四号（`14 pt`）、三级标题小四（`12 pt`）；严禁空标题产生多余自动编号。
- **图片与题注**：图片居中且首行缩进为 0；图题置于图下方，五号（`10.5 pt`）居中且首行缩进为 0。
- **表格**：规整网格线，表内五号（`10.5 pt`），表头加粗，跨页自动重复表头。

### 2. `thesis` — 学术 / 学位论文规范（`profiles/thesis.json`）
- **页面**：A4（`21.0 × 29.7 cm`），上下 `2.54 cm`、左右 `3.0 cm`。
- **正文**：中文 **宋体**、英文与数字 **Times New Roman**，**小四（`12 pt`）**，**1.5 倍行距**，**首行缩进 2 字符**，两端对齐。
- **标题**：黑体 + Times New Roman 加粗：章标题三号（`16 pt`）居中、节标题四号（`14 pt`）左对齐、条标题小四（`12 pt`）左对齐；严禁空标题。
- **表格**：**学术三线表**（顶/底线 `1.5 pt`、栏目线 `0.75 pt`、无竖线），表题置于**表上方**（五号 `10.5 pt` 居中），跨页重复表头。
- **图片与公式**：图居中、图题置于**图下方**（五号 `10.5 pt` 居中）；公式优先 Word 原生 OMML。
- **参考文献**：国标 GB/T 7714；**严禁破坏 Zotero 引用域代码**。

## Golden Workflow (Read → Patch → Verify → Commit)

1. **Inspect structure first (low token cost)**
   ```powershell
   wordcli --version
   wordcli outline <file.docx> [--json]
   wordcli read <file.docx> --section "<heading keyword>" [--json]
   wordcli read <file.docx> --id p_1234ABCD --runs --json
   wordcli read <file.docx> --table T1 [--json]
   wordcli search <file.docx> "<query>" --json
   ```
   Every paragraph carries a composite anchor (`anchor_id`, `para_id`, `short_id`, `text_hash`) and marks protected objects (`zotero`, `math`, `hyperlink`, `tracked_changes`, `drawing`).

2. **Surgical edits (auto-selects OOXML offline or live Word COM if open on Windows)**
   ```powershell
   wordcli replace <file.docx> --id p_1234ABCD --hash <8-hex> --old "旧文本" --new "新文本" [--color "#C00000"] [--bold|--no-bold] [--italic|--no-italic] [--save] [--commit "说明"] --json
   wordcli insert <file.docx> --after p_1234ABCD --text "新增正文" [--style "Heading 2"] [--save] [--commit "说明"] --json
   wordcli delete <file.docx> --id p_1234ABCD --hash <8-hex> [--save] [--commit "说明"] --json
   wordcli batch <file.docx> --ops ops.json [--save] [--commit "说明"] --json
   wordcli image insert <file.docx> --after p_1234ABCD --file diagram.png --width-cm 11.0 --caption "图：说明" [--save] [--commit "说明"] --json
   wordcli table get <file.docx> --id T1 --json
   wordcli table set <file.docx> --id T1 --cell B2 --value "49.9 Ω" [--save] [--commit "说明"] --json
   wordcli table add-row <file.docx> --id T1 --values-file row.json [--index 2] [--commit "说明"] --json
   wordcli table del-row <file.docx> --id T1 --row 3 [--commit "说明"] --json
   wordcli table import-csv <file.docx> --id T1 --csv data.csv [--replace-body] [--header match|auto|skip|keep] [--commit "说明"] --json
   wordcli comment list <file.docx> --json
   wordcli comment add <file.docx> --id p_1234ABCD [--hash <8-hex>] --text "审校意见" [--author "Reviewer"] [--commit "说明"] --json
   wordcli comment strip <file.docx> [--commit "说明"] --json
   wordcli toc update <file.docx> [--save] [--commit "说明"] --json
   ```

3. **Authoring new documents from Markdown**
   ```powershell
   wordcli build <draft.md> --out <out.docx> --profile daily [--template <tpl.docx>] --json
   wordcli build <paper.md> --out <thesis.docx> --profile thesis [--template <tpl.docx>] --json
   ```

4. **Style normalization + Layout check / auto-fix**
   ```powershell
   wordcli style check <file.docx> --profile daily --json
   wordcli style apply <file.docx> --profile daily [--out <copy.docx>] [--overwrite] [--commit "统一规范"] --json
   wordcli layout check <file.docx> --fast --json
   wordcli layout fix <file.docx> [--no-tables] [--no-headings] [--no-images] [--commit "修复排版属性"] --json
   wordcli layout check <file.docx> --json
   wordcli render <file.docx> --pages 5,6 --out ./wordcli-qa --json
   ```

5. **Optional WordGit version control**
   ```powershell
   wordcli git status <file.docx> --json
   wordcli git log <file.docx> --json
   wordcli git commit <file.docx> -m "清晰描述改动" --json
   ```
   - When open in Word, pass `--save` on the COM edit before `git commit` (WordCLI blocks committing unsaved Word edits).

## Safety Rules & Exit Codes
- **Never** rewrite whole paragraphs with `paragraph.text = ...`; always use `wordcli` to preserve Run formatting, Zotero fields, OMML equations, hyperlinks, and tracked changes.
- **Never** close/reopen an active Word document during normal edits.
- **Exit codes**: `0` success, `1` general/IO/unsaved/style error, `2` `AnchorConflictError`, `3` `ProtectedContentError`.

# WordCLI 实测问题排查与修复记录

本文件持续记录 `WordCLI` 在真实 Word（Office 16）、OOXML、PyMuPDF 与 WordGit 联调中暴露出的真实问题、根因、修复方案、验证证据与当前已知边界。

---

## 问题总表

| 编号 | 问题现象 | 所属模块 | 状态 |
|---|---|---|---|
| ISS-001 | `wordgit_version()` 传 `--version` 失败（实际子命令为 `version`） | `wordgit_bridge.py` | 已修复并验证 |
| ISS-002 | PyMuPDF `import fitz` 持续输出弃用告警 | `com_engine.py`, `test_wordcli.py` | 已修复并验证 |
| ISS-003 | 含表格的文档在 Word 打开时无法走 COM 自动模式 | `com_engine.py`, `cli.py` | 已修复并验证 |
| ISS-004 | COM 在三级标题前插入图片/段落时继承标题样式，多出空编号（如空 `2.2.1`） | `com_engine.py`, `patch_ooxml.py` | 已修复并验证 |
| ISS-005 | COM `InsertParagraphBefore()` 后按 `Start - 1` 定位导致图片/题注误插进上一段落 | `com_engine.py` | 已修复并验证 |
| ISS-006 | Word 有未保存修改时执行 `wordcli git commit` 会静默提交磁盘旧稿 | `com_engine.py`, `cli.py` | 已修复并验证 |
| ISS-007 | 离线插入居中图片/题注受中文首行缩进（2 字符）影响而偏右 | `patch_ooxml.py` | 已修复并验证 |
| ISS-008 | 外部 CLI `wordgit commit` 后，Word 内置 WordGit 插件侧栏不自动刷新、重开不重载且句柄失效不自愈 | WordGit v0.16.0 插件侧 | 已源码修复并部署新 DLL |
| ISS-009 | `python-docx` 手工写入的 `w14:paraId` 在 Word 首次保存后会被 Word 重新生成 | Microsoft Word 行为 | 已记录（使用约定） |
| ISS-010 | COM `Find.Execute` 替换超过 255 字符的长文本会抛 COM 异常 | `com_engine.py` | 已修复并验证 |
| ISS-011 | `replace` 只能 `--bold`/`--italic` 开启，无法取消加粗或斜体 | `cli.py` | 已修复并验证 |
| ISS-012 | 中文 `Normal` 样式的图题/表题（如 `图 1 ...`）在 `outline` 中未识别 | `ir.py` | 已修复并验证 |
| ISS-013 | COM 改表未做域/公式保护检查，合并单元格报错不明确 | `com_engine.py` | 已修复并验证 |
| ISS-014 | COM `insert` 忽略显式传入的 `--style` 参数 | `com_engine.py`, `cli.py` | 已修复并验证 |
| ISS-015 | `table import-csv --replace-body` 遇到合并表头时先删正文行导致误克隆 1 列表头 | `table_ops.py` | 已修复并验证 |
| ISS-016 | `layout check --fast` 在多表格文档上频繁跨进程查询 `Information(12)` 耗时 41s | `com_engine.py` | 已优化至 13.7s 并验证 |
| ISS-017 | `table add-row --values` 传入 JSON 数字时抛未捕获 `TypeError` 堆栈 | `cli.py`, `table_ops.py` | 已修复并验证 |
| ISS-018 | `table import-csv --replace-body` 默认把 CSV 首行表头直接当数据行导入 | `cli.py`, `table_ops.py` | 已修复（自动匹配跳过 + `--skip-header`） |
| ISS-019 | `git status --json` 未兼容 WordGit 驼峰字段 `workingState` 导致 `working_state: null` | `wordgit_bridge.py` | 已修复并验证 |
| ISS-020 | `git log --json` 未匹配 WordGit 单行提交格式导致 `commits: []` | `wordgit_bridge.py` | 已修复并验证 |

---

## 详细记录

### ISS-001：`wordgit version` 子命令参数不匹配
- **现象**：调用 `wordgit.exe --version` 报错，实际帮助显示子命令为 `wordgit version`。
- **修复**：在 `src/wordcli/wordgit_bridge.py` 中改为 `_run_wordgit(["version"])`。
- **验证**：`wordcli.cmd git version --json` 返回 `wordgit 0.16.0`（退出码 `0`）。

### ISS-002：PyMuPDF `import fitz` 弃用告警
- **现象**：每次运行 `layout check`、`render` 或单元测试都会打印 `warning: The fitz API is deprecated`。
- **修复**：在 `src/wordcli/com_engine.py` 与 `tests/test_wordcli.py` 中统一改为 `import pymupdf as fitz`。
- **验证**：21 项 `unittest` 全量运行 0 告警。

### ISS-003：含表格文档无法走 COM 自动模式
- **现象**：Word COM 的 `doc.Paragraphs` 会把表格单元格内的段落一并计数，而 `ir.py` 只计正文段落；此前 `cli.py` 直接拒绝含表格文档走 COM，导致带表格的真实工程文档无法在打开状态下直接编辑。
- **修复**：在 `com_engine.py` 中实现 `_resolve_body_paragraph(doc, body_index, expected_text)`，遍历 `doc.Paragraphs` 时通过 `para.Range.Information(12)`（`wdWithInTable`）跳过表格段落，并比对正文文本防漂移；在 `cli.py` 中为 `replace` / `insert` / `image insert` / `table set` 全部打通 `--mode auto`（含表格文档自动走 COM）。
- **验证**：在含 `T1` 表格的合成文档 `stress2.docx` 打开状态下，`replace` / `table set` / `image insert` / `insert` 全部自动走 `mode: "com"` 精准命中目标段落与单元格。

### ISS-004：在标题前后插入段落/图片继承 `Heading` 样式导致空编号
- **现象**：在真实 21 页文档 `2.2` 与 `2.2.1` 之间通过 COM 插入图片和题注时，导航栏多出一个空 `2.2.1`，把原有 `2.2.1 复查静态工作点` 挤成 `2.2.2`。同样，离线 `patch_ooxml.insert_paragraph` 原本无条件复制目标段落的 `w:pStyle`，在标题后插正文也会生成标题。
- **修复**：
  - `com_engine.py`：新增 `_reset_to_normal_body(doc, rng, centered=...)`，显式重置 `Style = doc.Styles(-1)`（`wdStyleNormal`）、`OutlineLevel = 10`（正文级别）、`FirstLineIndent = 0`、`CharacterUnitFirstLineIndent = 0`。
  - `patch_ooxml.py`：`insert_paragraph` 仅在目标段落非标题（`node.heading_level is None`）时继承样式；目标为标题且未传 `--style` 时默认使用正文样式。
- **验证**：`stress2.docx` 在 `Heading 3 (1.1.1 静态工作点)` 前连续 COM 插入正文、图片、题注后，`outline` 仍只保留原本 3 个标题，0 个空标题；单元测试 `test_insert_inherits_style_and_keeps_existing_ids` 通过。

### ISS-005：COM `InsertParagraphBefore()` 后退格越界把图片插进上一段
- **现象**：对 `paragraph.Range.Duplicate; ins.Collapse(0); ins.InsertParagraphBefore()` 后使用 `doc.Range(ins.Start - 1, ins.Start - 1)` 定位新段落，结果 `Start - 1` 退回到了上一段末尾，导致图片和题注被合并进 `P3`，同时 `P4` 残留一个空 `Heading 3`。
- **修复**：封装 `_insert_empty_normal_para(doc, paragraph, position, centered)`，直接使用 `ins.InsertParagraphBefore()` 返回并包含新段的 `ins.Paragraphs(1)`，先重置为正文样式，再在 `new_para.Range.Duplicate` 的 `Collapse(1)`（段落起始处、`\r` 之前）写入文本或图片。
- **验证**：`stress2.docx` 实测 `P3`（正文）、`P4`（新插正文）、`P5`（图片）、`P6`（题注）、`P7`（`1.1.1 静态工作点`）完全分离且样式全部正确。

### ISS-006：Word 未保存修改时执行 `git commit` 存在提交旧稿风险
- **现象**：COM 编辑默认不强制保存磁盘文件，若直接调用 `wordgit commit` 会把磁盘上的旧内容入库。
- **修复**：
  - `com_engine.py` 新增 `is_doc_saved_in_word(docx_path)` 检查 `doc.Saved`；
  - `cli.py` 为 COM 写命令增加 `--save` 参数，若同时传 `--commit` 且未传 `--save` 则直接拒绝；单独执行 `wordcli git commit` 时若检测到 Word 中有未保存修改也会拦截并提示先保存。
- **验证**：单元测试 `test_cli_git_commit_blocks_unsaved_word_doc` 与真实 Word 压测（未保存返回退出码 `1` 并拒绝提交）均通过。

### ISS-007：离线插图与题注受中文首行缩进影响偏右
- **现象**：若文档正文样式设置了首行缩进 2 字符（`firstLineChars="200"`），居中图片和题注仍会带上缩进而视觉偏右。
- **修复**：`patch_ooxml.py` 新增 `_zero_first_line_indent`，显式写入 `<w:ind w:firstLine="0" w:firstLineChars="0"/>`。
- **验证**：单元测试 `test_image_insert_centers_with_zero_first_line_indent` 通过。

---

## 已知外部边界与后续规划

### ISS-008：WordGit v0.16.0 插件侧栏卡在旧提交（已知外部插件问题与修复思路）
- **现象**：外部 CLI `wordgit commit` 成功后，Word 中已打开的 WordGit「提交图」侧栏点「刷新」甚至关掉重开后，仍停在旧提交，且底部持续显示 `批注与修订 · 稍后重试`。
- **根因**：
  1. `TaskPanes.cs` 在 `!pane.NeedsRefresh && pane.Control.CanReuse(documentPath)` 时直接短路返回，关掉重开侧栏不触发重载；
  2. 插件侧栏未监听 Git 仓库 `HEAD` / `refs/heads/<branch>` 变化，外部 CLI 提交后界面无感知；
  3. 外部关闭重开文档后 `HistoryPane` 仍握着失效 COM `Document` 句柄，持续抛出 `COMException (0x800A01A8)` 且不自愈。
- **修复思路**：
  1. 重开侧栏时始终重新 `BindAsync` 并 `QueueReload()`；
  2. 在既有轮询定时器中直接读取仓库 `HEAD` / `refs/heads/<branch>`（零子进程开销），发现外部新提交自动触发 `Reload()`；
  3. 捕获 `0x800A01A8` / `InvalidComObjectException` 时自动调用 `Reload()` 重绑当前 `ActiveDocument`（限重试 2 次防死循环）。

### ISS-009：Word 首次保存 `python-docx` 生成文档时会重写 `w14:paraId`
- **现象**：程序用 `python-docx` 新建并手工赋值的 `w14:paraId`（未配套 `w14:textId`）在被 Microsoft Word 打开并保存一次后，会被 Word 重新分配新的 8 位十六进制 `paraId`；此后再次保存时 Word 会保持该 ID 稳定。
- **建议**：在 COM 模式执行带 `--save` 的写入后，若继续做链式编辑，应重新 `read`/`search` 获取最新 `paraId` 或使用稳定的 `short_id` + `--hash`。

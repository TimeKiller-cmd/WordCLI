# WordCLI

开发版支持 [补丁预览、文档差异和本地 MCP](docs/preview-and-mcp.md)。执行 `wordcli patch` 默认只预览，应用前需核对返回的改动。

AI 原生 Word（`.docx`）命令行工具，让 AI Agent 可以像编辑 Markdown / 代码一样精准、安全地读写与排版 Microsoft Word 文档。

核心能力：
- **虚拟 Markdown 视图 + 结构化 JSON**：低 Token 读取大纲、章节、表格与逐 Run 局部格式，返回复合锚点（`w14:paraId` + 段落序号 + 8 位文本哈希）。
- **Run 级安全补丁与域保护**：局部替换保留原有粗体/斜体/颜色与跨 Run 格式，自动保护 Zotero 引用域、OMML 数学公式、超链接与修订记录，拒绝误覆盖。
- **双引擎自动切换**：文档离线时走原子 OOXML 读写（跨平台可用）；在 Windows 上若文档正由 Microsoft Word 打开，自动走 Word COM 原生接口实时编辑（支持单步撤销与防未保存提交）。
- **双规范预设（`daily` / `thesis`）**：内置日常工程文档（网格表）与学术论文（三线表）规范，支持 Markdown 一键建稿（`build`）、旧稿一键规范化（`style apply --out`）与合规体检（`style check`）。
- **表格批量操作、批注与排版自动修复**：支持表格增删行、`--values-file`、CSV 表头严格校验导入（`--header match`）、批注增查清、`layout check --fast`、一键修复跨页表头/孤立标题/图片缩进（`layout fix`）及按页渲染。
- **可选 WordGit 桥接**：支持 `git status / log / commit` 结构化输出，并拦截未保存 Word 编辑的误提交。

---

## 安装

需要 Python 3.11+。

```bash
git clone https://github.com/TimeKiller-cmd/WordCLI.git
cd WordCLI

# 基础安装（跨平台离线 OOXML 全部功能）
pip install -e .

# Windows 如需实时联动已打开的 Microsoft Word（COM 模式）
pip install -e ".[com]"
```

### Windows 快捷方式与环境变量（可选）

- 如果系统有多个 Python，可通过环境变量 `WORDCLI_PYTHON` 指定 `wordcli.cmd` 使用的解释器。
- 如安装了 [WordGit](https://github.com/nicolashery/wordgit) 或兼容 `wordgit` CLI，确保其在 `PATH` 中，或通过环境变量 `WORDGIT_BIN` 指定可执行文件路径。

---

## 快速上手

```powershell
# 查看版本与文档大纲（支持 --json 输出结构化对象）
wordcli --version
wordcli outline sample.docx --json

# 按章节、锚点、表格读取；或按 Run 读回局部字体/颜色/加粗
wordcli read sample.docx --section "2.1" --json
wordcli read sample.docx --id p_4ADF3BE4 --runs --json
wordcli read sample.docx --table T1 --json
wordcli search sample.docx "532 nm" --json

# Run 级安全替换（默认保护公式、Zotero 域、超链接与修订；直返 new_text_hash）
wordcli replace sample.docx --id p_4ADF3BE4 --hash 8cf201 --old "532 nm" --new "1064 nm" --color "#C00000" --bold --json

# 插入/安全删除段落（自动防标题样式继承，返回 new_anchor_id 与 new_text_hash 可直接串联）
wordcli insert sample.docx --after p_4ADF3BE4 --text "补充说明内容。" --json
wordcli delete sample.docx --id p_4ADF3BE4 --hash 8cf201 --json

# 批量原子补丁（任一步失败自动回滚）
wordcli batch sample.docx --ops ops.json --json

# 插入居中图片与题注（自动清零中文首行缩进）
wordcli image insert sample.docx --after p_4ADF3BE4 --file wave.png --width-cm 11.0 --caption "图 1 测试波形" --json

# 表格读写、增删行（支持 --values-file 防引号转义）与 CSV 表头严格校验导入
wordcli table get sample.docx --id T1 --json
wordcli table set sample.docx --id T1 --cell B2 --value "49.9 Ω" --json
wordcli table add-row sample.docx --id T1 --values-file row.json --json
wordcli table del-row sample.docx --id T1 --row 3 --json
wordcli table import-csv sample.docx --id T1 --csv data.csv --replace-body --header match --json

# 审校批注工作流（查看、定点批注、交付前一键清空）
wordcli comment list sample.docx --json
wordcli comment add sample.docx --id p_4ADF3BE4 --text "请核对实测温度" --author "Reviewer" --json
wordcli comment strip sample.docx --json

# 从 Markdown 按规范生成新 Word（daily 日常工程 / thesis 学术论文）
wordcli build draft.md --out report.docx --profile daily --json
wordcli build paper.md --out thesis.docx --profile thesis --json

# 格式体检、一键规范化（支持 --out 另存保护源稿）与排版修复
wordcli style check sample.docx --profile daily --json
wordcli style apply sample.docx --profile thesis --out thesis_copy.docx --json
wordcli layout fix sample.docx --json
wordcli layout check sample.docx --fast --json
wordcli render sample.docx --pages 1,2 --out ./qa-pages --json

# 目录/交叉引用域更新（Windows Word COM）
wordcli toc update sample.docx --save --json

# 可选 WordGit 版本管理（检测到 Word 有未保存修改会自动拦截）
wordcli git status sample.docx --json
wordcli git commit sample.docx -m "更新参数" --json
wordcli git log sample.docx --json
```

---

## 退出码约定

- `0`：成功
- `1`：一般错误 / IO 错误 / 格式或校验失败 / Word 未保存
- `2`：`AnchorConflictError`（锚点不存在、歧义或 `--hash` 不匹配）
- `3`：`ProtectedContentError`（命中 Zotero 域、OMML 公式、超链接或修订记录，已拒绝写入）

---

## 配合 AI Agent 使用（Skill）

仓库内置了开箱即用的 Agent Skill：[skills/wordcli/SKILL.md](skills/wordcli/SKILL.md)。
将其复制到你的 Codex / Claude Code / Antigravity / Cursor 技能目录即可让 AI 自动遵循「先读大纲 → 锚点+哈希精准修改 → 体检/排版修复 → 版本提交」的标准流程。

---

## 测试

完整开发测试（含锚点冲突及真实 MCP stdio 客户端）使用 `python -m pip install -e ".[test]"` 后执行 `python -B -m pytest -q tests`。下方命令运行 unittest 用例。

```bash
python -B -W error -m unittest discover -s tests -v
```

所有测试均使用临时目录动态生成的合成 `.docx` 夹具，不依赖外部文档。更多排障与设计记录见 [docs/issues-and-fixes.md](docs/issues-and-fixes.md)。

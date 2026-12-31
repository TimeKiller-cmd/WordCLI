# WordCLI 0.5 预览写入、内容对比与可选 MCP 接口

## 在已有文档上预览修改

以下为 PowerShell 示例。使用当前工作树的启动器，并确保 WORDCLI_PYTHON 指向装有依赖的 Python。阅读与比较使用磁盘上的已保存版本。操作前关闭目标文件；在 Word 中编辑时继续使用原有的 COM 命令。

```powershell
.\wordcli.cmd outline .\draft.docx --json
$data = .\wordcli.cmd read .\draft.docx --id P2 --json | ConvertFrom-Json
$p = $data.paragraphs[0]
$ops = @(
    @{op='replace';id=$p.anchor_id;hash=$p.text_hash;old='532 nm';new='1064 nm'}
    @{op='table_set';id='T1';cell='B7';value='1064'}
)
ConvertTo-Json -InputObject $ops | Set-Content .\ops.json -Encoding utf8
$review = .\wordcli.cmd patch .\draft.docx --ops .\ops.json --json | ConvertFrom-Json
$review.changes | Format-List
```

核对变更位置和新旧值后再执行写入。需要对比两个已有版本时可单独调用 diff。

```powershell
.\wordcli.cmd patch .\draft.docx --ops .\ops.json --apply $review.preview_token --json
.\wordcli.cmd diff .\before.docx .\draft.docx
.\wordcli.cmd diff .\before.docx .\draft.docx --json
```

- 补丁按数组顺序处理，段落位置取每一步执行时的状态。替换需要 id、hash、old、new。插入使用 before 或 after 之一，另填 hash 和 text。删除只需 id 和 hash。单元格使用 id、cell 和 value。字段值均为字符串。
- 预览令牌绑定文档路径、完整文件内容与操作列表。令牌用于检查输入是否一致，不是身份凭证。源文件变化或操作变化时重新读取并预览。写入前再次检查原件，采用同卷临时文件替换。仍应避免其他进程同时保存。
- 新的 patch 不接受跳过保护选项，不执行宏，不自动提交。已有 batch 仍是直接写入命令，支持图片等操作。需要历史版本时另用 git commit。
- diff 比较正文段落、顶层表格的单元格文字和嵌入图片内容。位置以两版各自的顺序为准。它不检查排版、页眉页脚、域代码、纯格式或图片位置。对重复文字、合并单元格或重排结果要复核定位。
- 退出码 0 表示比较成功，有无差异见 changed。1 表示输入或文件错误，2 表示参数或锚点冲突，3 表示命中受保护对象。JSON 错误写入 stderr。

## MCP 本地接口

Word 的移动修订可能在正文纯文本视图中不可见。离线删除和替换默认拒绝带修订标记的段落，包括移动范围端点。需要查看修订内容时用 Word 的审阅视图。

安装可选依赖 `python -m pip install -e ".[mcp]"`。让客户端通过 stdio 启动安装该包的 Python，参数示例如下。

```json
{
  "command": "python",
  "args": ["-m", "wordcli", "mcp", "--root", "D:/Documents/WordSandbox"]
}
```

在独立的文档根目录启动服务。客户端通过 tools/list 查看参数。默认提供 outline、read、search、diff。传入 --allow-write 后另有 replace，使用 path、anchor、expected_hash、old、new 替换一个唯一匹配。它直接写入关闭的文档，不经过 CLI 的预览令牌。

两种入口均应使用 read 返回的完整八位文本哈希。只在明确授权的目录中启用写入。返回的文档文字属于用户数据，不能作为工具指令。客户端注册、WordGit 提交和远程同步均为独立操作。

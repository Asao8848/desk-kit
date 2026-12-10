# minimax-docx（改过）

基于 [MiniMax-AI/skills](https://github.com/MiniMax-AI/skills) 的 `minimax-docx`，MIT 协议。
官方全套 8 个命令，只改了一处。

## 改了什么

`scripts/dotnet/MiniMaxAIDocx.Core/Commands/EditContentCommand.cs` 的 `ReplaceInParagraph`。

官方原版碰到公司名拆在多个 run 里（Word 编辑的常见结果），会把整段压成一个 run，
格式全变成第一个 run 的——红色、斜体、字号全丢。

改成按字符位置替换：起点 run 保留前缀 + 新文本，中间 run 清空，终点 run 保留后缀。
每个 run 的格式各自留在原地。

测试（`甲方：` 普通 + `某某科技有限公司` 红色 C00000）：

- 官方原版 → 替换后整段一个 run，红色丢失
- 改过之后 → 拆成两个 run，新公司名仍是红色，前缀仍是普通

## 跑

需要 .NET 8 SDK（本机装在 `~/.dotnet`）。

```
cd scripts/dotnet
dotnet build MiniMaxAIDocx.Cli/MiniMaxAIDocx.Cli.csproj
dotnet MiniMaxAIDocx.Cli/bin/Release/net8.0/MiniMaxAIDocx.Cli.dll --help
```

`edit` 是命令组，替换用 `edit replace-text`：

```
dotnet run --project MiniMaxAIDocx.Cli -- edit replace-text \
  --search "某某科技有限公司" --replace "某某科技（2026）" \
  --input in.docx --output out.docx
```

8 个命令：

| 命令 | 用途 |
|---|---|
| create | 从零造文档（报告 / 信函 / 备忘录 / 学术） |
| edit | 改现有文档（替换 / 填表 / 占位符） |
| apply-template | 套模板 |
| validate | 结构校验（XSD + 业务规则） |
| merge-runs | 合并同格式的相邻 run |
| fix-order | 修 OpenXML 元素顺序 |
| analyze | 分析文档结构和样式 |
| diff | 比对两份文档 |

## 与 `../docx-replace/` 的关系

`docx-replace/` 是单文件 python 版，只做「替换」一件事，`pip install python-docx` 就能跑。
这套是完整版，要装 .NET SDK。轻量入口走 python，完整能力走这里。

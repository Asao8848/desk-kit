# office-skills

办公文档的生成、编辑、批处理。

## 里面有什么

| 件 | 管什么 | 来源 | 状态 |
|---|---|---|---|
| [docx-replace](./docx-replace) | 批量替换 Word 文字，保格式 | 自写 | ✅ 能跑 |
| [minimax-xlsx](./minimax-xlsx) | Excel 生成 / 批格式 / 公式校验（官方改） | MiniMaxAI | ✅ 能跑，2 处修 |
| [minimax-docx](./minimax-docx) | Word 生成 / 编辑 / 模板套用（官方改） | MiniMaxAI | ✅ 能跑，8 个命令 |
| [pptx-anim](./pptx-anim) | PPT 打字机 / 淡入 / 擦除 / 逐条 / 出现，纯 XML 写入 | 自写 | ✅ 能跑，selftest 通过 |

## 依赖

| 件 | 需要 |
|---|---|
| `docx-replace` | Python 3.13 + `pip install python-docx` |
| `minimax-xlsx` | Python 3.13 + `pip install pandas openpyxl` |
| `minimax-docx` | .NET 8 SDK（Windows 上要设 `DOTNET_ROOT`） |
| `pptx-anim` | Python 3.13 + `pip install python-pptx`（中文环境加 `PYTHONUTF8=1`） |

## 用法

见各目录下的 `README.md` 或 `SKILL.md`。

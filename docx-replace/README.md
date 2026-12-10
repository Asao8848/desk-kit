# docx-replace

批量替换 .docx 里的文字，**保格式**。

## 为什么需要

Word 会把一句话拆成好几个 run（改过一次格式就多一段）。直接 `run.text.replace()` 只能替换单个 run 里的文字，跨 run 的会漏——公司改名这种活，10 个文件能漏 3 个。

这个脚本按字符位置定位，只改涉及的 run，其余 run 的格式（粗体、颜色、字号）原样不动。

## 用法

```bash
# 单文件
python replace.py --file 原文件.docx --find "旧公司名" --replace "新公司名"

# 批量（目录下所有 .docx）
python replace.py --dir ./docs --find "旧" --replace "新"

# 先看几处，不写文件
python replace.py --dir ./docs --find "旧" --replace "新" --dry-run
```

## 覆盖范围

- 正文段落
- 表格单元格
- 页眉页脚

## 依赖

```bash
pip install python-docx
```

## 测试

```bash
python test_replace.py
```

会造一份带格式的文档（公司名故意拆成多个 run + 红色 + 粗体 + 表格），跑替换后逐项验证格式是否保留。

## 来源

文档结构参考 MiniMax 的 `docx-forge`（同目录 `../minimax-docx/`），实现是自己写的——那份只有说明书，没有机器。

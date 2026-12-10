# minimax-xlsx（改过）

基于 [MiniMax-AI/skills](https://github.com/MiniMax-AI/skills) 的 `minimax-xlsx`，MIT 协议。
改了两处，都是「官方按 Excel 存的文件写，遇到别的来源会断」。

## 改了什么

1. `scripts/xlsx_add_column.py` 的 `find_ws_path`：`workbook.xml.rels` 里 Target 写成
   `/xl/worksheets/sheet1.xml`（带前导斜杠）时，`os.path.join` 会把前面的工作目录丢掉，
   变成去当前盘根找 `D:/xl/...`。改成识别绝对路径。
2. 同一文件的 `add_shared_string`：没有 `sharedStrings.xml` 直接抛 FileNotFoundError。
   openpyxl 造的表就是这样（Excel 存的都有这个文件）。改成没有时返回 None，
   表头改用内联字符串（`t="inlineStr"`）。
3. `xlsx_unpack.py` / `xlsx_pack.py` 输出里的 `✓`（U+2713），Windows 的 GBK 终端编码不了会崩。
   改成 `[None]` / `[OK]`。

## 测过的路径

造一份无 sharedStrings 的 Excel（openpyxl 写 3 行 3 列）→ `xlsx_unpack.py` →
`xlsx_add_column.py --col D --header 占比 --formula '=B{row}/SUM(B$2:B$3)' --numfmt 0.0%` →
`xlsx_pack.py` → `xlsx_reader.py` 读回：4 列，新列「占比」在。

## 跑

```
pip install pandas openpyxl
python scripts/xlsx_reader.py 文件.xlsx
python scripts/xlsx_unpack.py 文件.xlsx 工作目录/
python scripts/xlsx_add_column.py 工作目录/ --col D --header 占比
python scripts/xlsx_pack.py 工作目录/ 输出.xlsx
```

其余见 `SKILL.md`（含 READ / CREATE / EDIT / FIX / VALIDATE 五条路由和 7 篇 references）。

## 已知限制

官方模板 `templates/minimal_xlsx/` 打包出来的文件：zip 结构有效，但 openpyxl 3.1.5
解析 `styles.xml` 时报 `TypeError: Fill() takes no arguments`。Excel 端未验证（本机没有）。

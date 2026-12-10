# -*- coding: utf-8 -*-
"""造一份带格式的测试文档 → 跑替换 → 验证格式保留。"""
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.shared import RGBColor

HERE = Path(__file__).parent
SRC = HERE / "test_in.docx"
OUT = HERE / "test_in_out.docx"

# 1. 造文档：故意把公司名拆成多个 run
doc = Document()
doc.add_heading("项目验收报告", 0)

p1 = doc.add_paragraph()
r = p1.add_run("甲方：")
r.bold = True
r = p1.add_run("某某科技有限公司")
r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)

p2 = doc.add_paragraph()
p2.add_run("本次合作由")
r = p2.add_run("某某科技")
r.bold = True
p2.add_run("有限公司提供技术支持。")

table = doc.add_table(rows=2, cols=2)
table.cell(0, 0).text = "联系人"
table.cell(0, 1).text = "某某科技有限公司"
table.cell(1, 0).text = "电话"
table.cell(1, 1).text = "138-0000-0000"

doc.save(str(SRC))
print(f"[1] 造好 {SRC.name}，段落 {len(doc.paragraphs)} 个，表格 1 个")

# 2. 跑替换
cmd = [sys.executable, str(HERE / "replace.py"),
       "--file", str(SRC),
       "--find", "某某科技有限公司",
       "--replace", "新光科技有限公司"]
print(f"[2] 跑: {' '.join(cmd[1:])}")
r = subprocess.run(cmd, capture_output=True, text=True)
print("    stdout:", r.stdout.strip())
if r.stderr.strip():
    print("    stderr:", r.stderr.strip())
print("    rc:", r.returncode)

# 3. 验证
if not OUT.exists():
    print("[!] 输出没生成")
    sys.exit(1)

out = Document(str(OUT))
print("\n[3] 输出正文:")
for i, p in enumerate(out.paragraphs):
    print(f"    [{i}] {p.text!r}")

print("\n[4] 格式检查:")
for i, p in enumerate(out.paragraphs):
    for run in p.runs:
        color = run.font.color.rgb if run.font.color and run.font.color.rgb else None
        print(f"    [{i}] {run.text!r} bold={run.bold} color={color}")

cell = out.tables[0].cell(0, 1).text
print(f"\n[5] 表格单元格: {cell!r}")

ok = (
    "新光科技有限公司" in out.paragraphs[1].text
    and "新光科技有限公司" in out.paragraphs[2].text
    and cell == "新光科技有限公司"
    and "某某科技" not in "".join(p.text for p in out.paragraphs)
)
print(f"\n[6] 判定: {'PASS ✅' if ok else 'FAIL ❌'}")

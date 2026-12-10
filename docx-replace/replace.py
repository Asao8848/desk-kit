# -*- coding: utf-8 -*-
"""批量替换 .docx 文本，保留原格式。

用法:
  # 单文件
  python replace.py --file 原文件.docx --find "旧公司名" --replace "新公司名"

  # 批量（目录下所有 .docx）
  python replace.py --dir ./docs --find "旧" --replace "新"

  # 先看有几处，不写文件
  python replace.py --dir ./docs --find "旧" --replace "新" --dry-run

依赖: python-docx（pip install python-docx）
"""
import argparse
import sys
from pathlib import Path

from docx import Document


def _replace_in_paragraph(paragraph, find, replace):
    """在段落里替换，处理文字被拆成多个 run 的情况。

    Word 会把一句话拆成若干 run（改过一次格式就多一段），
    直接 run.text.replace 会漏掉跨 run 的匹配。这里按字符位置定位，
    只改涉及的 run，其余 run 的格式原样不动。
    """
    runs = paragraph.runs
    if not runs:
        return 0

    count = 0
    while True:
        texts = [r.text for r in runs]
        full = "".join(texts)
        idx = full.find(find)
        if idx == -1:
            break
        end = idx + len(find)

        starts, pos = [], 0
        for t in texts:
            starts.append(pos)
            pos += len(t)

        first = last = None
        for k in range(len(texts)):
            s, e = starts[k], starts[k] + len(texts[k])
            if first is None and e > idx:
                first = k
            if s < end <= e:
                last = k
                break
        if first is None or last is None:
            break

        off_first = idx - starts[first]
        if first == last:
            t = texts[first]
            texts[first] = t[:off_first] + replace + t[off_first + len(find):]
        else:
            texts[first] = texts[first][:off_first] + replace
            for k in range(first + 1, last):
                texts[k] = ""
            off_last = end - starts[last]
            texts[last] = texts[last][off_last:]

        for r, t in zip(runs, texts):
            if r.text != t:
                r.text = t
        count += 1

    return count


def _iter_paragraphs(doc):
    """正文 + 表格 + 页眉页脚，全走一遍。"""
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
    for section in doc.sections:
        for part in (section.header, section.footer):
            for p in part.paragraphs:
                yield p


def replace_in_docx(src, dst, find, replace, dry_run=False):
    doc = Document(str(src))
    n = 0
    for p in _iter_paragraphs(doc):
        n += _replace_in_paragraph(p, find, replace)
    if not dry_run and n:
        doc.save(str(dst))
    return n


def main():
    ap = argparse.ArgumentParser(description="批量替换 .docx 文本，保留原格式")
    ap.add_argument("--file", help="单个输入 .docx")
    ap.add_argument("--dir", help="输入目录（批量处理其中所有 .docx）")
    ap.add_argument("--find", required=True, help="要被替换的文本")
    ap.add_argument("--replace", required=True, help="替换成什么")
    ap.add_argument("--output", help="单文件模式下的输出路径")
    ap.add_argument("--dry-run", action="store_true", help="只统计，不写文件")
    args = ap.parse_args()

    if args.file:
        src = Path(args.file)
        dst = Path(args.output) if args.output else src.with_name(src.stem + "_out" + src.suffix)
        n = replace_in_docx(src, dst, args.find, args.replace, args.dry_run)
        print(f"{src.name}: {n} 处" + ("" if args.dry_run else f" -> {dst.name}"))
        return 0

    if args.dir:
        d = Path(args.dir)
        files = sorted(d.glob("*.docx"))
        if not files:
            print(f"{d} 下没有 .docx", file=sys.stderr)
            return 1
        total = 0
        for src in files:
            dst = src.with_name(src.stem + "_out" + src.suffix)
            n = replace_in_docx(src, dst, args.find, args.replace, args.dry_run)
            total += n
            print(f"{src.name}: {n} 处" + ("" if args.dry_run else f" -> {dst.name}"))
        print(f"共 {len(files)} 个文件，{total} 处")
        return 0

    print("要么给 --file，要么给 --dir", file=sys.stderr)
    return 1


if __name__ == "__main__":
    sys.exit(main())

# -*- coding: utf-8 -*-
"""selftest.py —— 造一份两页的小 deck，跑一遍 apply + check，验证技能链是通的。

用法: python selftest.py [工作目录]
- 不需要 PowerPoint（只验 XML 结构）；要验 PowerPoint 是否认，再跑 verify.ps1。
"""
import os
import subprocess
import sys
import zipfile

from pptx import Presentation
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable


def make_deck(path):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])          # 空白版式
    box = s.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(2))
    tf = box.text_frame
    tf.text = '急救之路'
    p = tf.add_paragraph()
    p.text = '基层急救能力建设的现实困境与突破口'
    body = s.shapes.add_textbox(Inches(1), Inches(3.5), Inches(8), Inches(3))
    bt = body.text_frame
    bt.text = '第一段正文，用来验证段落级打字机效果是否逐段生成。'
    bt.add_paragraph().text = '第二段正文。'
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    t2 = s2.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
    t2.text_frame.text = '第二页标题'

    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    t3 = s3.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(1))
    t3.text_frame.text = '第三页标题'
    b3 = s3.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(2))
    bb = b3.text_frame
    bb.text = '第一条'
    bb.add_paragraph().text = '第二条'
    bb.add_paragraph().text = '第三条'
    s3.shapes.add_textbox(Inches(1), Inches(4.2), Inches(3), Inches(1))   # 占位，配 wipe
    prs.save(path)


def main():
    work = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.getcwd(), 'pptx-tw-selftest')
    os.makedirs(work, exist_ok=True)
    deck = os.path.join(work, 'in.pptx')
    plan = os.path.join(work, 'plan.json')
    out = os.path.join(work, 'out.pptx')
    make_deck(deck)
    with open(plan, 'w', encoding='utf-8') as f:
        f.write('{"slides":[{"slide":1,"start":"auto","items":['
                '{"shape":2,"type":"typewriter","per_para_ms":[90,45]},'
                '{"shape":3,"type":"typewriter","per_char_ms":18}]},'
                '{"slide":2,"start":"click","items":['
                '{"shape":2,"type":"typewriter","per_char_ms":80}]},'
                '{"slide":3,"start":"auto","items":['
                '{"shape":2,"type":"fade","ms":600},'
                '{"shape":4,"type":"wipe","ms":500,"direction":"up"},'
                '{"shape":3,"type":"bullet","ms":300}]}]}')

    for cmd in ([PY, os.path.join(HERE, 'peek.py'), deck],
                [PY, os.path.join(HERE, 'apply.py'), deck, plan, out],
                [PY, os.path.join(HERE, 'check.py'), out]):
        print('$', ' '.join(os.path.basename(c) if c == PY else c for c in cmd))
        r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
        print((r.stdout or '') + (r.stderr or ''))
        if r.returncode != 0:
            print('!! 失败，退出码', r.returncode)
            raise SystemExit(1)

    z = zipfile.ZipFile(out)
    ok = True
    for n, want in (('ppt/slides/slide1.xml', 4), ('ppt/slides/slide2.xml', 1),
                    ('ppt/slides/slide3.xml', 5)):
        x = z.read(n).decode('utf-8')
        got = x.count('presetClass="entr"')
        print('%s 效果数 %d（期望 %d）' % (n, got, want))
        ok = ok and got == want
    print('SELFTEST', 'PASS' if ok else 'FAIL')
    raise SystemExit(0 if ok else 1)


main()

# -*- coding: utf-8 -*-
"""peek.py — 看一页 PPT 的形状与文字结构，给打字机动画排节奏用。

用法:  python peek.py deck.pptx [页码...]
输出:  每页形状 id / 名字 / 位置尺寸 / 每段字数与字号；已有动画则列出效果顺序与逐字毫秒。
"""
import sys, zipfile, re
from pptx import Presentation
from pptx.util import Emu

def cm(v):
    return round(Emu(v).cm, 2) if v is not None else None

def timing_summary(path, idx):
    try:
        z = zipfile.ZipFile(path)
        x = z.read('ppt/slides/slide%d.xml' % idx).decode('utf-8')
    except KeyError:
        return None
    if '<p:timing' not in x:
        return None
    n_eff = len(re.findall(r'presetClass="entr"', x))
    speeds = re.findall(r'<p:iterate type="lt"><p:tmAbs val="(\d+)"', x)
    nodes = re.findall(r'nodeType="(\w+)"', x)
    return {'effects': n_eff, 'ms_per_char': speeds, 'nodes': nodes}

def main():
    path = sys.argv[1]
    want = [int(a) for a in sys.argv[2:]]
    pres = Presentation(path)
    print('slides:', len(pres.slides), 'size: %.2f x %.2f cm' % (Emu(pres.slide_width).cm, Emu(pres.slide_height).cm))
    for i, slide in enumerate(pres.slides, 1):
        if want and i not in want:
            continue
        t = timing_summary(path, i)
        print('\n=== slide %d  shapes=%d  timing=%s' % (i, len(slide.shapes), t))
        for sh in slide.shapes:
            has_tf = sh.has_text_frame
            print('  id=%-3d %-12s type=%-6s pos=(%s,%s) size=(%s,%s)' % (
                sh.shape_id, sh.name[:12], str(sh.shape_type).split()[0],
                cm(sh.left), cm(sh.top), cm(sh.width), cm(sh.height)))
            if has_tf and sh.text_frame.text.strip():
                for p in sh.text_frame.paragraphs:
                    txt = ''.join(r.text for r in p.runs)
                    if not txt.strip():
                        print('        [空行]')
                        continue
                    sz = None
                    for r in p.runs:
                        if r.font.size is not None:
                            sz = r.font.size.pt
                            break
                    print('        %3d 字 %5s pt  对齐=%s  %s' % (
                        len(txt), sz, p.alignment,
                        txt[:24].replace('\n', ' ')))

main()

# -*- coding: utf-8 -*-
"""check.py —— 不开 PowerPoint，直接读 pptx 里的动画 XML，核对页数/效果数/顺序/节奏。

用法:
    python check.py deck.pptx [页码...]

输出每页：效果条数、每条（形状/类型/逐字毫秒/起始毫秒/触发方式），以及该页总时长。
这是结构自检，不等于视觉验收 —— 观感最终要人眼看放映。
"""
import re
import sys
import zipfile


def timing_of(z, idx):
    try:
        return z.read('ppt/slides/slide%d.xml' % idx).decode('utf-8')
    except KeyError:
        return None


def analyse(xml):
    if not xml or '<p:timing' not in xml:
        return None
    i = xml.index('<p:timing')
    t = xml[i:xml.index('</p:timing>', i)]

    auto = 'evt="onBegin"' in t
    # 效果组：顶层 <p:par><p:cTn id=.. fill="hold"><p:stCondLst><p:cond delay="N"/>
    out = []
    group_re = re.compile(
        r'<p:par><p:cTn id="\d+" fill="hold"><p:stCondLst><p:cond delay="(\d+|indefinite)"/>'
        r'(.*?)</p:par></p:childTnLst></p:cTn></p:par>', re.S)
    for m in group_re.finditer(t):
        delay, body = m.group(1), m.group(2)
        spid = re.search(r'<p:spTgt spid="(\d+)"', body)
        node = re.search(r'nodeType="(\w+)"', body)
        ms = re.search(r'<p:iterate type="lt"><p:tmAbs val="(\d+)"', body)
        prg = re.search(r'<p:pRg st="(\d+)" end="(\d+)"', body)
        fade = re.search(r'filter="fade"><p:cBhvr><p:cTn id="\d+" dur="(\d+)"', body)
        wipe = re.search(r'filter="wipe[^"]*"', body)
        kind = 'tw' if ms else ('fade' if fade else ('wipe' if wipe else ('bullet' if prg else 'appear')))
        out.append({
            'spid': spid.group(1) if spid else '?',
            'kind': kind,
            'ms': int(ms.group(1)) if ms else (int(fade.group(1)) if fade else 0),
            'start': 0 if delay == 'indefinite' else int(delay),
            'node': node.group(1) if node else '?',
            'para': ('段%s' % prg.group(1)) if prg else '',
        })
    return {'auto': auto, 'effects': out}


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('-')]
    deck = args[0]
    want = [int(a) for a in args[1:]]
    z = zipfile.ZipFile(deck)
    total_pages = len([n for n in z.namelist() if re.fullmatch(r'ppt/slides/slide\d+\.xml', n)])
    print('deck:', deck, ' 页数:', total_pages)
    ok = True
    for idx in range(1, total_pages + 1):
        if want and idx not in want:
            continue
        info = analyse(timing_of(z, idx))
        if info is None:
            print('slide %-3d 无动画' % idx)
            continue
        end = max((e['start'] for e in info['effects']), default=0)
        print('slide %-3d %d 条效果  %s' % (idx, len(info['effects']),
                                            '进入即播' if info['auto'] else '点击启动'))
        for k, e in enumerate(info['effects'], 1):
            line = '   %2d. %-6s spid=%-3s %-4s ' % (k, e['kind'], e['spid'], e['para'])
            if e['kind'] == 'tw':
                line += '每字%3dms ' % e['ms']
            elif e['kind'] == 'bullet':
                line += '逐条      '
            elif e['kind'] == 'wipe':
                line += '擦除      '
            else:
                line += '时长%4dms ' % e['ms']
            line += '@%-6d %s' % (e['start'], e['node'])
            print(line)
        if info['effects'][0]['node'] != ('afterEffect' if info['auto'] else 'clickEffect'):
            print('   !! 首效果触发方式与 start 不一致')
            ok = False
    print('结构自检:', '通过' if ok else '有问题')


main()

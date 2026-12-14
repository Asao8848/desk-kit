# -*- coding: utf-8 -*-
"""apply.py —— 直接写出 PowerPoint 原生动画 XML（打字机 / 淡入 / 出现 / 擦除 / 逐条），不需要 PowerPoint 参与。

用法:
    python apply.py deck.pptx plan.json out.pptx [--drop-existing]

plan.json:
{
  "slides": [
    {"slide": 6, "start": "auto", "items": [
        {"shape": 4, "type": "fade",       "ms": 600},
        {"shape": 3, "type": "typewriter", "per_para_ms": [90, 45]},
        {"shape": 5, "type": "typewriter", "per_char_ms": 17}
    ]}
  ]
}

- typewriter 按该形状的每个一级段落各生成一个效果（和 PowerPoint 手工做法一致），逐字母出现。
  per_char_ms 全段统一；per_para_ms 按段落分别给（数组长度必须等于段数）。
- wipe 擦除，direction = up / down / left / right（默认 up），ms 是全程时长。
- bullet 逐条列出，每个一级段落单独出现，ms 是相邻两条之间的间隔。
- start: "auto" = 翻到该页自动播；"click" = 等第一次点击。
- 只改目标页的 <p:timing>，其余字节不动。目标页已有动画时默认报错，--drop-existing 覆盖。

结构必须严格照 PowerPoint 自己写出的形态，否则 PowerPoint 直接判「文件损坏」：
  gate(par) 的 childTnLst 里**平铺**每个效果的包装 par，不再套一层组 par；
  每个包装 par 带绝对毫秒 delay，里面才是 presetID/nodeType 的那个效果 par。

退出码: 0 成功 / 2 参数或数据问题
"""
import json
import sys
import zipfile

from pptx import Presentation

P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'


class IdGen:
    """1=tmRoot 2=mainSeq 3=gate，效果从 4 起；id 重复会让 PowerPoint 判包损坏。"""

    def __init__(self):
        self.n = 3

    def next(self):
        self.n += 1
        return self.n


def tw_body(ids, spid, para_idx, ms, node_type):
    return (
        '<p:par><p:cTn id="%d" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" '
        'grpId="0" nodeType="%s"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
        '<p:iterate type="lt"><p:tmAbs val="%d"/></p:iterate><p:childTnLst>'
        '<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold">'
        '<p:stCondLst><p:cond delay="%d"/></p:stCondLst></p:cTn>'
        '<p:tgtEl><p:spTgt spid="%d"><p:txEl><p:pRg st="%d" end="%d"/></p:txEl></p:spTgt></p:tgtEl>'
        '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
        '<p:to><p:strVal val="visible"/></p:to></p:set>'
        '</p:childTnLst></p:cTn></p:par>'
        % (ids.next(), node_type, ms, ids.next(), max(ms - 1, 0), spid, para_idx, para_idx)
    )


def fade_body(ids, spid, ms, node_type):
    return (
        '<p:par><p:cTn id="%d" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" '
        'nodeType="%s"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        '<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl>'
        '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
        '<p:to><p:strVal val="visible"/></p:to></p:set>'
        '<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="%d" dur="%d"/>'
        '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl></p:cBhvr></p:animEffect>'
        '</p:childTnLst></p:cTn></p:par>'
        % (ids.next(), node_type, ids.next(), spid, ids.next(), ms, spid)
    )


def appear_body(ids, spid, node_type):
    return (
        '<p:par><p:cTn id="%d" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" '
        'nodeType="%s"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        '<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl>'
        '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
        '<p:to><p:strVal val="visible"/></p:to></p:set>'
        '</p:childTnLst></p:cTn></p:par>'
        % (ids.next(), node_type, ids.next(), spid)
    )


def wipe_body(ids, spid, ms, node_type, direction='up'):
    """擦除（wipe）。presetSubtype 是 PowerPoint 原生取值：1=left 2=right 4=up 8=down。"""
    subtype = {'left': 1, 'right': 2, 'up': 4, 'down': 8}[direction]
    return (
        '<p:par><p:cTn id="%d" presetID="22" presetClass="entr" presetSubtype="%d" fill="hold" '
        'grpId="0" nodeType="%s"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        '<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl>'
        '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
        '<p:to><p:strVal val="visible"/></p:to></p:set>'
        '<p:animEffect transition="in" filter="wipe(%s)"><p:cBhvr><p:cTn id="%d" dur="%d"/>'
        '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl></p:cBhvr></p:animEffect>'
        '</p:childTnLst></p:cTn></p:par>'
        % (ids.next(), subtype, node_type, ids.next(), spid, direction, ids.next(), ms, spid)
    )


def bullet_body(ids, spid, para_idx, node_type):
    """逐条列出：每个一级段落单独出现（appear + 段落范围），一条一条上。"""
    return (
        '<p:par><p:cTn id="%d" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" '
        'grpId="0" nodeType="%s"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        '<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        '<p:tgtEl><p:spTgt spid="%d"><p:txEl><p:pRg st="%d" end="%d"/></p:txEl></p:spTgt></p:tgtEl>'
        '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
        '<p:to><p:strVal val="visible"/></p:to></p:set>'
        '</p:childTnLst></p:cTn></p:par>'
        % (ids.next(), node_type, ids.next(), spid, para_idx, para_idx)
    )


def wrap_effect(ids, delay, make_body):
    """每个效果外面套一层 par：这一层负责「什么时候开始」，里面那层负责「用什么效果」。"""
    wid = ids.next()
    return ('<p:par><p:cTn id="%d" fill="hold"><p:stCondLst><p:cond delay="%s"/></p:stCondLst>'
            '<p:childTnLst>%s</p:childTnLst></p:cTn></p:par>' % (wid, delay, make_body()))


def para_chars(shape):
    return [len(''.join(r.text for r in p.runs)) for p in shape.text_frame.paragraphs]


def build_timing(slide, entry):
    auto = str(entry.get('start', 'auto')).lower() == 'auto'
    by_id = {sh.shape_id: sh for sh in slide.shapes}
    ids = IdGen()
    pending = []     # [(offset, lambda)]
    builds = []      # [(spid, is_text_build)]
    log = []
    offset = 0
    first = True

    for it in entry['items']:
        spid = int(it['shape'])
        if spid not in by_id:
            raise SystemExit('slide %s 没有 shape id=%s（先跑 peek.py 看实际 id）' % (entry['slide'], spid))
        shape = by_id[spid]
        kind = it['type']
        node = 'afterEffect' if (auto or not first) else 'clickEffect'

        if kind == 'typewriter':
            if not shape.has_text_frame:
                raise SystemExit('shape %s 没有文本框，做不了打字机' % spid)
            chars = para_chars(shape)
            per_para = it.get('per_para_ms')
            if per_para is not None and len(per_para) != len(chars):
                raise SystemExit('slide %s shape %s: per_para_ms 有 %d 个值，实际 %d 段'
                                 % (entry['slide'], spid, len(per_para), len(chars)))
            ms_default = int(it.get('per_char_ms', 0))
            for idx, n in enumerate(chars):
                if n == 0:
                    continue
                step = int(per_para[idx]) if per_para is not None else ms_default
                if step <= 0:
                    raise SystemExit('slide %s shape %s 段%d：每字毫秒必须 > 0' % (entry['slide'], spid, idx))
                nt = node
                pending.append((offset, lambda s=spid, i=idx, st=step, t=nt: tw_body(ids, s, i, st, t)))
                log.append('   tw   spid=%-3d 段%d %3d字 ×%3dms = %5dms  @%d'
                           % (spid, idx, n, step, n * step, offset))
                offset += n * step
                node, first = 'afterEffect', False
            builds.append((spid, True))
        elif kind == 'fade':
            ms = int(it['ms'])
            nt = node
            pending.append((offset, lambda s=spid, m=ms, t=nt: fade_body(ids, s, m, t)))
            log.append('   fade spid=%-3d %5dms  @%d' % (spid, ms, offset))
            offset += ms
            node, first = 'afterEffect', False
            builds.append((spid, False))
        elif kind == 'appear':
            nt = node
            pending.append((offset, lambda s=spid, t=nt: appear_body(ids, s, t)))
            log.append('   appear spid=%-3d @%d' % (spid, offset))
            node, first = 'afterEffect', False
            builds.append((spid, False))
        elif kind == 'wipe':
            ms = int(it.get('ms', 500))
            direction = str(it.get('direction', 'up')).lower()
            if direction not in ('up', 'down', 'left', 'right'):
                raise SystemExit('slide %s shape %s: direction 只能是 up/down/left/right'
                                 % (entry['slide'], spid))
            nt = node
            pending.append((offset, lambda s=spid, m=ms, d=direction, t=nt: wipe_body(ids, s, m, t, d)))
            log.append('   wipe spid=%-3d %5dms %-5s @%d' % (spid, ms, direction, offset))
            offset += ms
            node, first = 'afterEffect', False
            builds.append((spid, False))
        elif kind == 'bullet':
            if not shape.has_text_frame:
                raise SystemExit('shape %s 没有文本框，做不了逐条列出' % spid)
            chars = para_chars(shape)
            step = int(it.get('ms', 300))
            if step <= 0:
                raise SystemExit('slide %s shape %s: 逐条间隔必须 > 0' % (entry['slide'], spid))
            for idx, n in enumerate(chars):
                if n == 0:
                    continue
                nt = node
                pending.append((offset, lambda s=spid, i=idx, t=nt: bullet_body(ids, s, i, t)))
                log.append('   bull spid=%-3d 段%d @%d' % (spid, idx, offset))
                offset += step
                node, first = 'afterEffect', False
            builds.append((spid, True))
        else:
            raise SystemExit('未知 type: %s' % kind)

    if not pending:
        raise SystemExit('slide %s 没有可播放的效果' % entry['slide'])

    effects = []
    for k, (off, make) in enumerate(pending):
        if k == 0:
            delay = '0' if auto else 'indefinite'
        else:
            delay = str(off)
        effects.append(wrap_effect(ids, delay, make))

    gate = ('<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>'
            if auto else '<p:cond delay="indefinite"/>')

    bld_xml = ''
    done = set()
    for spid, is_text in builds:
        if spid in done:
            continue
        done.add(spid)
        bld_xml += ('<p:bldP spid="%d" grpId="0" build="p" autoUpdateAnimBg="0"/>' % spid if is_text
                    else '<p:bldP spid="%d" grpId="0"/>' % spid)

    xml = (
        '<p:timing xmlns:p="%s" xmlns:a="%s"><p:tnLst><p:par>'
        '<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
        '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
        '<p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst>%s</p:stCondLst>'
        '<p:childTnLst>%s</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
        '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
        '</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>'
        '<p:bldLst>%s</p:bldLst></p:timing>'
        % (P, A, gate, ''.join(effects), bld_xml)
    )
    return xml, log, offset, auto


def splice(slide_xml, timing_xml, drop_existing):
    if '<p:timing' in slide_xml:
        if not drop_existing:
            raise SystemExit('该页已有动画，加 --drop-existing 覆盖（先清空原有动画再写）')
        s = slide_xml.index('<p:timing')
        e = slide_xml.index('</p:timing>') + len('</p:timing>')
        return slide_xml[:s] + timing_xml + slide_xml[e:]
    if '<p:extLst>' in slide_xml:      # p:sld 里 extLst 必须最后
        at = slide_xml.index('<p:extLst>')
        return slide_xml[:at] + timing_xml + slide_xml[at:]
    at = slide_xml.rindex('</p:sld>')
    return slide_xml[:at] + timing_xml + slide_xml[at:]


def main():
    if len(sys.argv) < 4:
        print(__doc__)
        raise SystemExit(2)
    deck, plan_path, out = sys.argv[1], sys.argv[2], sys.argv[3]
    drop = '--drop-existing' in sys.argv
    plan = json.load(open(plan_path, encoding='utf-8'))

    pres = Presentation(deck)
    zin = zipfile.ZipFile(deck)
    names = zin.namelist()
    data = {n: zin.read(n) for n in names}
    zin.close()

    for entry in plan['slides']:
        idx = int(entry['slide'])
        if idx < 1 or idx > len(pres.slides):
            raise SystemExit('slide %d 超出范围（共 %d 页）' % (idx, len(pres.slides)))
        timing, log, total, auto = build_timing(pres.slides[idx - 1], entry)
        target = 'ppt/slides/slide%d.xml' % idx
        data[target] = splice(data[target].decode('utf-8'), timing, drop).encode('utf-8')
        print('=== slide %d  总 %dms（%.1fs）  %s'
              % (idx, total, total / 1000.0, '进入即播' if auto else '点击启动'))
        print('\n'.join(log))

    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, data[n])
    print('written', out)
    print('结构自检: python check.py %s' % out)


main()

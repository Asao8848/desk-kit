---
name: pptx-typewriter
description: >
  给 PowerPoint 文字加「打字机」逐字出现动画（翻到该页自动播 / 等点击），纯 XML 写入，不需要 PowerPoint 参与生成。
  也能给图片加淡入/擦除、给形状加出现/逐条。触发条件：PPT 打字机动画、逐字出现、打字效果、擦除、逐条、给某页加动画、PPT 动画节奏。
  支持按段落分别设速度、整页进入即播、PowerPoint 回读验收。
version: 1.0.0
author: 老板
license: MIT
platforms: [windows, macos, linux]
prerequisites:
  python: ["python-pptx"]
metadata:
  dsh:
    tags: [pptx, powerpoint, animation, typewriter, ooxml, timing]
    related_skills: [office-pptx]
---

# PPT 打字机动画

给 `.pptx` 的文本框加逐字母出现的打字机效果。**直接写 OOXML 的 `<p:timing>`，不用 PowerPoint COM 生成**——
所以没有「文件正在使用中」「只读文件」「放映窗口不可见」那一串坑，脚本可以在任何一台机器上跑。

## 什么时候用它

- 「这一页的字要一个字一个字打出来」「加个打字机效果」「翻到这页就自动播」
- 已有动画的文件要改节奏（改每字毫秒、改顺序、从点击改自动）
- 要给图片配个淡入或擦除、给段落配逐条列出，和打字机串成一条链

不适用的：飞入/擦除/缩放这类复杂动作路径、图表逐系列动画、SmartArt 内部动画。那些老实开 PowerPoint 手做。

## 一条命令就能到的程度

```
python scripts/peek.py deck.pptx 2      # 看第 2 页有哪些形状、每段多少字
# 写 plan.json（下面有格式）
python scripts/apply.py deck.pptx plan.json out.pptx [--drop-existing]
python scripts/check.py out.pptx 2      # 不开 PowerPoint，读动画 XML 自检
```

PowerPoint 端验收（要装 PowerPoint）：

```
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify.ps1 -Deck out.pptx -Slides "2,6" -OutDir D:\tmp\png
```

它让 PowerPoint 自己读效果数/顺序/触发方式/时长——**PowerPoint 打不开就说明 XML 结构错了**，这是最硬的判据。导出 PNG 只是证明内容没被改坏。

## plan.json

```json
{
  "slides": [
    { "slide": 6, "start": "auto", "items": [
        { "shape": 4, "type": "fade",       "ms": 600 },
        { "shape": 3, "type": "typewriter", "per_para_ms": [90, 45] },
        { "shape": 5, "type": "typewriter", "per_char_ms": 17 }
    ]}
  ]
}
```

| 字段 | 说明 |
|---|---|
| `slide` | 页码，从 1 开始 |
| `start` | `"auto"` 翻到该页自动播；`"click"` 等第一次点击（默认 auto） |
| `items[].shape` | **shape_id**，不是序号。`peek.py` 里的 `id=` 就是它 |
| `type` | `typewriter` / `fade` / `appear` / `wipe` / `bullet` |
| `direction` | wipe 的方向：`up` / `down` / `left` / `right`（默认 `up`） |
| `per_char_ms` | 打字机：每字毫秒，全形状统一 |
| `per_para_ms` | 打字机：按段落分别给，数组长度必须等于段数（标题 90 + 副标 45 就靠这个） |
| `ms` | fade：淡入时长毫秒 |

- `typewriter` **一个一级段落 = 一个效果**（PowerPoint 手工做也是这样），一个形状有 4 段就生成 4 条。
- 效果顺序 = items 顺序；同一形状的多段按段落顺序。
- 目标页已有动画时默认报错，要覆盖加 `--drop-existing`（会清空该页原有动画）。

## 节奏（"尽量美观"的默认值）

| 元素 | 每字 | 备注 |
|---|---|---|
| 大标题 | 80–90ms | 慢，看着有分量 |
| 副标题 | 40–50ms | 标题的 1/2，别抢戏 |
| 正文 | 15–20ms | 快，等不起 |
| 落款 / 页脚 | 25–35ms | 单段短句，稍慢 |
| 图片 | 淡入 600ms | 放在文字前面 |

- 整页总时长控制在 **5–7 秒**。超过 8 秒台下开始看手机；低于 3 秒看不出打字机。
- 文字页建议 `start: "auto"`；讲稿要卡点的页用 `"click"`。
- 图片配 `fade` 而不是 `appear`，硬切太突兀。

## 结构（改代码前先看这一段）

PowerPoint 自己的写法，**层级不能自作聪明加深**：

```
timing > tnLst > par > cTn(id=1 tmRoot) > childTnLst > seq > cTn(id=2 mainSeq)
        > childTnLst > par > cTn(id=3 gate) > childTnLst
             ├─ par > cTn(id=4)  ← 第 1 个效果的包装层，cond delay = 0(auto) / indefinite(click)
             │      └─ par > cTn(presetID presetClass=entr nodeType=...) ← 效果本体
             ├─ par > cTn(id=N)  ← 第 2 个效果，cond delay = 绝对毫秒偏移
             │      └─ par > cTn(presetID ... )
             └─ ...
```

- 打字机本体：`presetID="1" presetClass="entr" nodeType="afterEffect|clickEffect"` +
  `<p:iterate type="lt"><p:tmAbs val="每字毫秒"/>` + 子 `<p:set>`（`style.visibility=visible`，
  `p:cond delay = tmAbs-1`，`p:spTgt spid` 下 `p:txEl/p:pRg st=i end=i`）。
- 淡入本体：`presetID="10"` + `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn dur="毫秒">`。
- 整页还要 `<p:bldLst>`：打字机形状写 `<p:bldP spid="N" grpId="0" build="p" autoUpdateAnimBg="0"/>`，
  其他形状写 `<p:bldP spid="N" grpId="0"/>`。
- `start: auto` 靠 gate 的 stCondLst 加一条 `<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>`，
  且第一个效果的包装层 delay 改 0、nodeType 改 `afterEffect`。click 则是 gate/包装层 delay=`indefinite`、nodeType=`clickEffect`。

## 踩过的坑（都是实测，别重犯）

1. **id 必须唯一**：1=tmRoot、2=mainSeq、3=gate，效果从 4 起。撞了 id，PowerPoint 报「文件或目录损坏」(0x80070570)。
2. **每个效果外面那层包装 par 要平铺**在 gate 的 childTnLst 里，**不要再套一层组 par**。套了 → 同样报包损坏。
   包装层只负责「什么时候开始」（绝对毫秒 delay），里层负责「用什么效果」（delay=0）。
3. **绝对毫秒偏移**：第 k 个效果的包装层 delay = 前面所有效果的总时长。改任何一个速度，后面全要重算。
4. `<p:timing>` 在 `p:sld` 里必须排在 `<p:extLst>` **之前**（顺序是 cSld, clrMapOvr, transition, timing, extLst）。
5. 只替换目标页的 timing 子树，**其余 zip 条目原样回写**：`z.writestr(name, data[name])` 保持 namelist 顺序。
6. `--drop-existing` 之前先确认那是要覆盖的页；不传就走「已有动画就报错」的保守路径。
7. **COM 那条老路（可选，已不在脚本里）**：`$ppt.Visible = -1`（写 `$true` 会报 MsoTriState 错误）；
   `Presentations.Open(p,$false,$false,-1)` 要带窗口才看得见放映；带窗口打开时 `Save()` 可能报「正在使用中」，
   `SaveAs` 到新名再改名可绕；`$e.Timing.Duration` 不会改 `tmAbs`。
8. PowerShell 脚本存 **UTF-8 with BOM**，否则 `powershell.exe -File` 用 GBK 读，中文注释把解析搞崩。
   参数名和变量名**不能只差大小写**：`param([string]$Plan)` 会让 `$plan = ... | ConvertFrom-Json` 被强行转成字符串
   （用 `$cfg` 之类的名字）。
9. `ConvertFrom-Json` 在 `-File` 模式下标量管道有时不转换，用 `ConvertFrom-Json -InputObject $raw`。
10. `Slide.Export($path,...)` 的目标目录必须**先存在**，否则报「无法将 ^0 保存到 ^1」。
11. 别指望脚本自己看效果好坏——**截图验收不可靠**（放映窗口、DPI、暗色桌面都会骗人）。观感交给人眼看放映。

## 边界

- 不动原始文件：输出永远写到新文件名。
- 不替人决定节奏：给默认值，但把每页总时长打出来，让他知道现在是几秒。
- 支持 `typewriter / fade / appear / wipe / bullet` 五种；飞入 / 缩放 / 动作路径这类不做，做不了就明说。
- 兼容性：PowerPoint 2016+ 实测通过。WPS 演示能打开这类 timing，但动画面板的显示可能与 PowerPoint 不一致——交付时说明一句。

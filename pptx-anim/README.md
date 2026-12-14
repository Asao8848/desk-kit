# pptx-anim · PPT 动画

给 PowerPoint 加**逐字打字机 / 淡入 / 擦除 / 逐条 / 出现**五种动画，纯 OOXML 写入 ——
不需要 PowerPoint 参与生成，不碰 COM，没有「文件正在使用中」那串坑。

> 四十页的稿子，每页标题副标正文都手动加一遍动画，是四十分钟起的活。
> 这里是一条命令的事。

---

## 它能做什么

| 类型 | 效果 | 典型用法 |
|---|---|---|
| `typewriter` | 逐字母出现 | 标题、副标题、正文 |
| `fade` | 淡入 | 配图、落款 |
| `wipe` | 擦除（上/下/左/右） | 配图，比 fade 更有"扫过"感 |
| `bullet` | 逐条列出 | 列表、要点，一条一条出现 |
| `appear` | 直接出现 | 不需要过渡的元素 |

支持按**段落**分别给速度（标题 90ms/字、副标 45ms/字，一句话搞定），
支持整页「翻到就自动播」或「等点击」。

---

## 三步

```bash
# 1. 看这一页有哪些形状、每段多少字
python scripts/peek.py deck.pptx 2

# 2. 写 plan.json（见下），应用
python scripts/apply.py deck.pptx plan.json out.pptx

# 3. 不开 PowerPoint，读动画 XML 自检
python scripts/check.py out.pptx 2
```

`examples/auto-typewriter.json` 是一份现成的 plan。

## 实测

40 页、每页「标题打字机 + 3 条逐条」= 160 条效果：

```
$ time python apply.py demo40-in.pptx demo40-plan.json demo40-out.pptx
结构自检: python check.py demo40-out.pptx
real    0m0.190s
```

`check.py` 回读：40 页各 4 条效果，偏移 0 → 840 → 1090 → 1340ms，结构自检通过。

手动做同样的事：40 页逐页点「添加动画」再调时长，约 40 分钟。

---

## plan.json

```json
{
  "slides": [
    { "slide": 2, "start": "auto", "items": [
        { "shape": 3, "type": "typewriter", "per_para_ms": [90, 45] },
        { "shape": 4, "type": "typewriter", "per_char_ms": 18 },
        { "shape": 5, "type": "fade", "ms": 500 }
    ]}
  ]
}
```

| 字段 | 说明 |
|---|---|
| `slide` | 页码，从 1 开始 |
| `start` | `auto` 翻到该页自动播 / `click` 等点击 |
| `shape` | **shape_id**，不是序号；`peek.py` 显示的 `id=` 就是它 |
| `type` | `typewriter` / `fade` / `appear` / `wipe` / `bullet` |
| `direction` | wipe 的方向：`up` / `down` / `left` / `right`（默认 `up`） |
| `per_char_ms` | 打字机：每字毫秒，整个形状统一 |
| `per_para_ms` | 打字机：按段落给，数组长度 = 段数 |
| `ms` | fade / wipe 的时长；bullet 的逐条间隔 |

---

## 节奏默认值

| 元素 | 每字 | 备注 |
|---|---|---|
| 大标题 | 80–90ms | 慢，有分量 |
| 副标题 | 40–50ms | 标题的一半，别抢戏 |
| 正文 | 15–20ms | 快，等不起 |
| 落款 / 页脚 | 25–35ms | 单段短句 |
| 图片 | 淡入 600ms | 放在文字前面 |

整页总时长控制在 **5–7 秒**。超过 8 秒台下开始看手机。

---

## 脚本

| 文件 | 用途 |
|---|---|
| `scripts/peek.py` | 列出某页的形状与段落 |
| `scripts/apply.py` | 按 plan.json 写动画 |
| `scripts/check.py` | 读回动画 XML 自检（效果数 / 顺序 / 触发方式 / 时长） |
| `scripts/verify.ps1` | 用 PowerPoint 本体验收（需装 PowerPoint） |
| `scripts/selftest.py` | 端到端自检，输出 `SELFTEST PASS` |

---

## 依赖与环境

```bash
pip install python-pptx
```

Windows 中文环境跑脚本要带 `PYTHONUTF8=1`，否则输出里的中文符号会撞 GBK 编码：

```bash
PYTHONUTF8=1 python scripts/selftest.py
```

---

## 边界

- **不做**：飞入 / 缩放 / 动作路径、图表逐系列动画、SmartArt 内部动画。那些开 PowerPoint 手做。
  原因：`p:animMotion` / `p:animScale` 这类路径/缩放 XML 依赖播放器解释，写错一处 PowerPoint 直接判损坏，交叉验证成本远高于收益；打字机 / 淡入 / 擦除 / 逐条已经覆盖 90% 汇报场景。
- 不动原始文件，输出永远写新名字。
- 不替人决定节奏，但会把每页总时长打出来。
- 兼容性：PowerPoint 2016+ 实测通过；WPS 能打开这类 timing，但动画面板显示可能和 PowerPoint 不一致。
- 观感交给人眼看放映 —— 别指望脚本截图验收。

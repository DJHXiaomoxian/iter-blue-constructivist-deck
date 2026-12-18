---
name: "iter-blue-constructivist-deck"
description: 生成中核二三 ITER 项目部风格的动态汇报，每次同时交付 PPTX 和网页版：墨纸冷冽工业风（纸白底、墨黑、单一信号蓝，党建页红），HUD 外框随平滑切换延续，移植网页版动效语言（扫描开场、快门、涂黑揭示、故障、解码、数字滚动、画线、闪烁光标）。
---

# 中核二三 · 墨纸冷冽汇报 PPT（inklab 引擎）

用于：用户要做单位（中核二三 / CNI23 / ITER 项目部）的汇报、年度总结、进展汇报 PPT，或要求“按单位风格 / 带动效 / 像上半年那份网页版”的 .pptx。
产出（**每次两份，缺一不可**）：① 一个可编辑 .pptx（python-pptx + 原生 OOXML 动画）；② 同内容的网页版演示稿，做成 HTML 页面交付（见第 7 节）。PPTX 部分：封面和章节页是 10 s 无缝循环的托卡马克线框视频背景，内容页是纸纹静帧；全程 Morph 平滑切换；元素按“网页版动效语言”依次入场。需要 PowerPoint 2019 / Microsoft 365。

风格来源：2026 上半年进展网页版（ITER 项目部进展汇报，冷冽工业风）。它的“手作精致感”来自：一套固定的文字锁版、等宽小字的密度、只有一种响亮颜色、元素出场有明确的动作语法。本 skill 把这些逐项落到 PPT。

## 0. 准备（每次会话一次）

1. 建 `deck/`，把本 skill 目录下的 `scripts/`（inklab.py、render_k.py）和 `web/`（deck_template.html、build_web.py）整个复制进去：`cp -r <skill 目录>/scripts <skill 目录>/web deck/`，再建 `deck/assets/`、`deck/fonts/`。
2. 依赖：`pip install --break-system-packages pycairo python-pptx fonttools`（numpy、pillow、ffmpeg 通常已有）。
3. 展示字体（只用于渲染成图片的超大字，PPT 里的可编辑文字仍用 Windows 自带字体）：
   ```bash
   cd deck/fonts && npm pack @fontsource/montserrat && tar xzf fontsource-montserrat-*.tgz
   python3 -c "from fontTools.ttLib import TTFont; f=TTFont('package/files/montserrat-latin-800-normal.woff'); f.flavor=None; f.save('Montserrat-800.ttf')"
   ```
   失败就不设 `K.FONT_DISPLAY`，引擎自动退回 Noto Sans CJK Black。
4. Logo：从单位模板 pptx 取 `ppt/media/image2.png`（蓝色“中核二三 / 中核集团”）存为 `deck/assets/logo.png`。没有就请用户提供；不要自己画 logo。
5. 背景（可后台并行，torus 约 1–2 分钟）：
   `python3 -I deck/scripts/render_k.py paper deck/assets` → `k_paper.png`（纸纹 + 暗角 + 颗粒，静帧）
   `python3 -I deck/scripts/render_k.py torus deck/assets` → `k_torus.mp4/png`（封面：D 形截面托卡马克线框 + 信号蓝磁力线与等离子体光点）
   `python3 -I deck/scripts/render_k.py torus_sec deck/assets` → 章节页 / 结束页用的巨大淡线框
   党建页：`render_k.py torus deck/assets C8102E` 另存一份即可（磁力线变红）；纸纹通用。

## 1. 设计语言（必须遵守）

**颜色**：纸 `PAPER #F6F5F2`（暗角到 `#E8E6E1`），墨 `INK #111111`，次墨 `INK2 #55534F`，注释 `MUTE #9C9992`，细线 `LINE #D3D0C9`。唯一响亮色 `SIG` = 品牌蓝 `#004EA1`（进度、当前项、峰值、关键数字的一处）。`VOLT #C9E836` 是“火花”，每页最多一个小点。党建页 `K.set_signal(K.RED)`。除此之外不加任何颜色。
**字体**：中文 `微软雅黑`（标题一律加粗 + 字距 0.04–0.18em）；英文展示 `Bahnschrift`（粗）/ `Bahnschrift Light`；所有小标签、编号、英文副行用 `Consolas` 大写 + 宽字距（spc 2–4）。超大展示词（封面年份、章节代码）用 `giant()` 以 Montserrat 800 渲染成图。
**尺度**：按 1920×1080 设计稿思考，1 px = 0.5 pt = 1/144 in（`px()`）。标题 36pt，段落 9.5–11pt，大数字 54–150pt，展示词 330–400px。
**HUD 外框（`page()` 自动生成，全部带 `!!` 名，Morph 时平滑过渡）**：
- 顶边一排细刻度，一页一格：已过 = 墨，当前 = 信号蓝。
- 左上：单位 logo │ “ITER · CNI23 / TOKAMAK ASSEMBLY · 2025 / ANNUAL **REVIEW**” 锁版（`K.MARK` 可改）。
- 右上：章节进度点（已过实心、当前带环、未到半透明）+ 等宽章节名。
- 左下：章节代码黑签 + `04 / 12` + INDEX；右下：COMPILED BY **CNI23** ▬。
- 底部居中：中英双行字幕 + 信号蓝闪烁光标（`cap=("中文", "english")`，一句话说清这页的结论）。
**原子件**：`tag`（墨签 / `o` 描边签 / `s` 信号签 / `v` 火花签）、`kicker`（等宽宽字距小字，可带粗体前导）、`hair`/`vhair`/`rule`（细线 / 2px 墨线）、`num`、`plate`（墨方块 + 图形 + 名字压粗线）、`codebox`（黑色代码面板）、`callout`（引线 + 两行注释，引线会画出来）、`photo`（灰度照片 + 角标 + 等宽标签，落定后“显影”成彩色）、`hatch`（原生斜线填充，表示预估 / 其他）、`glyph`（环 + D 块的图形）。
**禁止**：方框卡片包内容、圆角、阴影、渐变色块、圆环/饼图、扫描线滤镜、电影或品牌 logo 临摹、超过一种响亮色。分区只用细线、粗墨线、留白和等宽编号。

## 2. 动效语法（`A(an, shape, kind, delay_ms, dur_ms)` + 复合动效）

| 网页版 | PPT 实现 | 用在 |
|---|---|---|
| scan 转场 | `page(..., enter="scan")`：整页墨色封住 + 居中等宽代码，再从中线向上下裂开（split 退出） | 章节页、结束页 |
| shutter / whip 转场 | `page(..., enter="shutter")`（默认）：4 条柔边墨带沿动作路径横扫 | 普通内容页 |
| redact 涂黑揭示 | `fit_redact(s, an, tb, d, chars=, sz=)`：墨条擦入→文字出现→墨条向右抽走 | 每页标题、关键结论 |
| glitch 故障 | `glitch(s, an, make, d)`：三个偏移残影（含一个信号蓝）各闪 70 ms 后落定；`slice_bars` 加闪切条 | 展示大字、章节代码 |
| scramble 解码 | `scramble(s, an, x,y,w,h, "CONTENTS · 04", size, d=)` | 合同代码、小标题、等宽说明 |
| count 数字滚动 | `countup(s, an, make, value, d=, dec=, sep=, suf=)`：ease-out 帧原位闪换 | 所有大数字 |
| draw 画线 | 引线 / 轴线用 `wipeL` / `wipeT` | callout、时间轴、表格线 |
| 光标闪烁 | `blink_cursor` / `A(...,"blink:1000")` 循环 | 字幕 |
| 慢转 / 呼吸 | `"spin:60000"`、`"pulse:1600"` 循环强调 | 章节环、火花点、进行中节点 |
| 墨盘反白 | `section()` 内 `ink_disc`：墨色圆盘从圆心张开，盘内字母反白 | 章节页 |
| 照片显影 | `photo(...)`：灰度先落，1.5 s 后彩色淡入 | 现场照片 |

入场基本词：`rise`（上浮 + 淡入，默认）、`left`、`fade`、`scale`（微缩放淡入）、`wipeL/R/T/B`、`zoomS`（从 0 长出）、`circle`、`barn`、`appear`、`flyB`；退出：`xhide xfade xwipe xbarn`。
节奏：标题 100–250 ms 开始，同组元素间隔 60–120 ms 交错，整页主体 ≤ 2.2 s 落定，之后只剩循环（光标、慢转、呼吸、背景视频）。所有动画随切换自动播放。

## 3. 页面配方（照网页版的构图）

- **封面**（`page(1,"torus",0,cap,enter=None)`）：黑签 `Annual Review · 日期` → `giant("2025", align="l")` 故障入场 + 右上一个信号蓝小方块 → 中文标题 39pt 字距 0.18em 涂黑揭示 → kicker → `plate` → 两条 `callout` 指向线框（VACUUM VESSEL / PLASMA LINE，第二条用信号色点）。
- **目录**：左“目录”85pt 涂黑揭示 + 解码 kicker；右侧 4–6 行：细线、墨签代码、Light 编号、中文 18pt + 等宽英文、→。
- **章节页**：`section(n, sec, "中文", "PRG", "Project progress", cap=)` 一行搞定（scan 开场、环、故障巨字、墨盘反白、火花、codebox、plate）。章节代码用三个字母（OVR/PRG/ACH/GAP/NXT/SUP/CRD…）。
- **数据页**：`title(s, an, "01.1", "MILESTONE PERFORMANCE · 2025", "中文标题")`；左侧超大 countup 数字 + kicker + 粗墨线 + 3 个小统计；右侧等宽“数据单” 5 行（编号 / 名称 / 右对齐值，末行信号色）。
- **多栏并列**（合同、能力）：每栏顶部 2px 墨线、解码代码 + 状态签、中英名称、countup 大数、段落、底部细线 + 等宽注脚。
- **时间轴**：右上信号色大数 + 单位；2px 墨轴 + 月刻度；节点：代码大字 → 竖线 `wipeT` 落下 → 空心圆钉 `zoomS` → 日期 + 中文；最新节点实心信号色 + 呼吸。
- **条形构成**：墨色实段 + `hatch` 斜线段（其他 / 预估）+ 轴刻度；旁边一个描边方框放损失 / 净值，数字用信号色。
- **事件 / 质量**：超大日期 countup + 侧面年份 Light；信号签 + 描边签；三张 `photo` 显影条；右侧数据单，后两行用涂黑揭示，定性用信号色。
- **措施 / 短板**：行式：等宽编号、20pt 中文名、两个关键词（第一个可加 `strike` 删除线 + LIMIT 小字）、段落；行间细线，首行粗墨线。
- **结束页**：`page(n,"torus_sec",sec,cap,enter="scan")` + `glyph` + “谢 谢” + 解码等宽 + 四个信号点小词。
- **党建页**：构图同数据页，`set_signal(RED)`（用完 `set_signal(BLUE)`），可用红色磁力线视频。

## 4. 构建脚本骨架

```python
import sys; sys.path.insert(0, "deck/scripts")
import inklab as K
K.FONT_DISPLAY = "deck/fonts/Montserrat-800.ttf"
SECS = [("INTRO","00","OPENING"), ("PRG","01","PROJECT PROGRESS"), ("ACH","02","HIGHLIGHTS"), ("GAP","03","ISSUES & ACTIONS"), ("END","04","CLOSING")]
K.init("deck/assets", total=10, sections=SECS)
from inklab import *

s, an = page(1, "torus", 0, ("2025 年度总结 · 工程部", "annual review 2025"), enter=None)
b, t = tag(s, 0.67, 1.74, "Annual Review · 2026.01.05"); A(an, b, "wipeL", 100, 400); A(an, t, "fade", 300)
gx, gy, gw, gh = giant(s, an, "2025", 0.55, 2.05, 330, d=250, align="l", name="cov")
h = text(s, 0.62, 4.28, 8, 0.75, [[R("工程部年度总结", 39, INK, True, CN, spc=7)]], anchor="m")
fit_redact(s, an, h, 700, chars=7 * 1.18, sz=39)
plate(s, an, 0.67, 5.62, "DEPARTMENT / 汇报部门", "工程部", d=1250)
callout(s, an, [(8.44, 2.5), (8.0, 1.74), (7.02, 1.74)], "Vacuum Vessel", "Tokamak · 9 sectors", 7.02, 1.38, d=1400)

section(3, 1, "工程进展", "PRG", "Project progress", cap=("工程进展：四个工作包与关键节点。", "section 01"))

s, an = page(4, "paper", 1, ("关键节点：计划 12 个，实际 13 个。", "milestones — 12 planned, 13 delivered"))
title(s, an, "01.1", "MILESTONE PERFORMANCE · 2025", "关键节点完成情况")
countup(s, an, lambda v: text(s, 0.6, 2.35, 6.5, 2.2, [[R(v, 150, INK, True, DISP, spc=-4), R("%", 60, SIG, True, DISP)]], anchor="b"), 108, d=400)
finalize("deck/out.pptx")
final_state("deck/qa.pptx")     # 只用于预览检查：去掉会退场的元素，显示每页最终状态
```

## 5. 检查

1. `python3 <pptx skill>/scripts/office/validate.py deck/out.pptx` 必须通过。
2. 预览一律看 `final_state` 生成的 qa.pptx（out.pptx 静态渲染时，涂黑条、故障残影、滚动帧会全部叠在一起）。LibreOffice 转 PDF → 图片，逐页查：重叠、出边、标题与右侧内容撞车、数字过宽。
3. 不要用 `nowrap` 文本框放标题和大数字（LibreOffice 会把它居中漂移，宽度也不可控）；给足宽度、保持换行开启。
4. 交付时说明：需 Microsoft 365 / 2019；动画随切换自动播放；**编辑视图里滚动帧、残影、涂黑条会叠在一起，属正常**，改数字时改最后一个（最上层）文本框，或改脚本重生成；哪些数字是计算得到的、原文哪些数据不一致。

## 6. 经验与坑

- 一页只讲一个结论，字幕就是这句结论；数字优先做成 countup 大字，而不是表格。
- 只有一种响亮色：信号蓝一页里最多出现在 2–3 处（当前进度、最关键的数、最后一个节点）。
- 文字原原本本来自用户材料；原文没有的数字（占比、合计）可以算，但页内注明“由表中数据计算”。原文前后不一致的数据不要改，列给用户核对。
- 背景视频 10 s 无缝：托卡马克每圈转 120°，磁力线 q = 3 闭合，等离子体光点刚好走一圈。不要做扫描线滤镜。
- 视频在 z 序最底层（`finalize` 处理）；`finalize` 前不要手动加 `p:timing`。
- 超大展示词是图片（为了 Montserrat 和墨盘反白），要改字就改脚本重新生成。
- 动态背景一律 MP4（H.264、30 fps、yuv420p、faststart），不要 GIF（放映卡顿）。
- 不临摹电影 / 品牌 logo；不要编造百分比，原图表没有底层数据时（如 S 曲线截图）用 `photo` 放原图，不编数据重画。

## 7. 网页版（每次必做）

网页版与 PPTX 用同一份内容、同一套设计语言，但动效是浏览器原生的，更顺滑：逐字解码、平滑数字滚动、可交互的目录与悬停效果，还有随页面移动、跟随鼠标微动的实时托卡马克线框（canvas）。

1. 以 `deck/web/deck_template.html` 为起点（它本身就是一份完整的 10 页范本，页内数据均为虚构示例：封面 / 目录 / 章节 / 数据单 / 四栏 / 时间轴 / 条形 / 事件照片 / 措施 / 致谢）。只改两处：
   - `<!-- ===== SLIDES START ===== -->` 与 `<!-- ===== SLIDES END ===== -->` 之间的 `<section class="slide">`，按 PPTX 的页序一一对应；
   - `<script id="sections">` 里的章节表（与 PPTX 的 `SECS` 一致）。
   `<head>` 里的引擎 CSS 与末尾的引擎脚本不要改；本次新页型需要的 CSS 加在 `/* ---- this deck ---- */` 之后。
2. 每页属性：`data-sec`（章节序号）、`data-title`（目录名）、`data-cap` / `data-capen`（底部字幕）、`data-torus="x,y,scale,alpha,tilt"` 或 `off`（封面 `1330,560,345,1,1.05`；章节 / 结束页 `960,600,640,.16,1.4`）、`data-tr="scan"`（章节页、结束页用扫描开场，其余默认快门）、党建页加 `data-signal="#C8102E"`（整页信号色和磁力线变红）。
3. 元素动效：`data-a="rise|fade|left|scale|glitch|redact|draw"` + `style="--d:.4s"`；数字 `data-count="200000" data-sep data-dec="1" data-suf="%"`；解码 `data-scramble`；删除线 `<span class="strike" style="--d:1s">词<span class="bar"><em>FIX</em></span></span>`；章节巨字 + 墨盘反白照搬范本的 `.giant` 结构；照片用 `.ph` 结构（灰度落定约 1.5 s 后自动显影，悬停也显影）。
4. 图片一律内联：在 HTML 里写 `{{logo}}`、`{{p1}}`…，然后 `python3 -I deck/web/build_web.py deck/web/deck.html deck/web/index.html logo=deck/assets/logo.png p1=照片1.jpg …`（照片会被压到 640 px）。
5. 检查：用无头浏览器逐页截图（Playwright + `/usr/bin/google-chrome`，1920×1080，`Deck.go(i)` 后等 4 s），确认无重叠、无脚本错误；然后发布成网页并把链接给用户。页面需带 `<meta name="claude:search">`（范本已有，改成本次内容）。
6. 操作：← → / 空格 / 滚轮 / 点击翻页，G 打开全部页面目录，F 全屏；网址 `#s5` 直达第 5 页。交付时一句话告诉用户这些操作。

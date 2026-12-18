# iter-blue-constructivist-deck

一个 Claude skill：按「墨纸冷冽工业风」生成动态汇报，每次同时交付一份可编辑的 PPTX 和一份网页版演示稿。

![预览](docs/preview.jpg)

## 它做什么

- **PPTX**：用 python-pptx 加原生 OOXML 动画生成，文字可编辑。封面和章节页是 10 秒无缝循环的托卡马克线框视频背景，内容页是纸纹静帧，全程 Morph 平滑切换。
- **网页版**：同一份内容的单文件 HTML，动效由浏览器原生实现，带可交互目录和实时旋转的线框。
- **设计语言**：纸白底、墨黑、单一信号蓝（党建页换成红色），HUD 外框贯穿全篇；分区只用细线、粗墨线和留白，不用卡片、圆角、阴影和渐变。
- **动效语法**：扫描开场、快门转场、涂黑揭示、故障残影、逐字解码、数字滚动、画线、闪烁光标、照片显影。

完整的设计规则和页面配方见 [`iter-blue-constructivist-deck/SKILL.md`](iter-blue-constructivist-deck/SKILL.md)。

## 目录结构

```
iter-blue-constructivist-deck/      skill 本体，安装时只需要这个文件夹
├── SKILL.md                        设计语言、动效语法、页面配方、构建步骤
├── scripts/
│   ├── inklab.py                   PPTX 引擎
│   └── render_k.py                 背景渲染（纸纹、托卡马克线框视频）
└── web/
    ├── deck_template.html          网页版范本（10 页）
    └── build_web.py                把图片内联进 HTML
docs/preview.jpg                    README 预览图
```

## 安装

- **Claude Code**：把内层的 `iter-blue-constructivist-deck/` 文件夹复制到 `~/.claude/skills/` 下。
- **Claude 应用**：把内层的 `iter-blue-constructivist-deck/` 文件夹压缩成 zip，在设置的技能页面上传。

## 使用

安装后直接对 Claude 说，例如：

> 用这份材料做一份年度总结汇报，按墨纸冷冽风格，带动效。

Claude 会按 SKILL.md 的步骤渲染背景、生成 PPTX、构建网页版并逐页检查。

## 依赖

- Python 3，以及 `pycairo`、`python-pptx`、`fonttools`、`numpy`、`pillow`
- `ffmpeg`（渲染背景视频）
- Node.js（用 `npm pack` 取 Montserrat 字体；取不到时引擎会退回 Noto Sans CJK）
- 放映 PPTX 需要 PowerPoint 2019 或 Microsoft 365（Morph 切换和视频背景）

## 说明

- **范本数据均为虚构**。`deck_template.html` 和 SKILL.md 示例里的数字、日期、工作包名称和事件都是示例，不对应任何真实项目。
- **不含 logo**。仓库里没有任何单位标识，使用时请放入你自己有权使用的 logo（见 SKILL.md 第 0 节）。
- 这是个人作品，与中核二三、ITER 组织没有隶属或授权关系；HUD 里的 `ITER · CNI23` 字样可通过 `K.MARK` 改成你自己的单位。

## 许可证

[CC BY-NC 4.0](LICENSE)：可以自由使用、修改和分享，但须署名，且不得用于商业目的。

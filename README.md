# yangmuye's ppt

蓝白学术汇报风、全原生可编辑 PowerPoint（`.pptx`）的固定制作方法、视觉 Taste 与可复用组件库。  
面向课程论文汇报、科研进展报告、政策与案例调研汇报；设计目标是**严谨、耐看、无破绽、可直接跨 Agent 复用**。

## 核心特点

- **100% 原生可编辑**：通过 `python-pptx` 直接生成文本框、卡片、表格、横向条形图与箭头，不用 AI 整页生图，也不用贴表格/图表截图。
- **固定视觉 Taste**：16:9 宽屏、白底深蓝学术风、全稿强制**华文楷体**（XML 三字族锁定）、零渐变零投影、右下角仅留纯页码（无底部灰色“资料来源”小字）。
- **零幻觉与可溯源纪律**：禁止 AI 生图，实景照片仅采自政府官网/权威媒体且保留原文与原图双链；参考文献必须联网核实真伪与观点对齐；统计口径严守横截面与尺度边界。
- **真机渲染闭环验收**：生成后导出 PDF 再转逐页 PNG，肉眼核查溢出、遮挡、水印与行首孤立标点。

## 视觉效果样例

由 `examples/minimal_demo.py` 直接生成并经 `scripts/render_qa.py` 渲染：

| 封面版式 | 原生表格与原生条形图 | 交付标准三栏页 |
|---|---|---|
| ![slide 01](showcase/slide_01.png) | ![slide 02](showcase/slide_02.png) | ![slide 03](showcase/slide_03.png) |

## 目录结构

| 路径 | 用途 |
|---|---|
| `SKILL.md` | Agent 技能入口（触发条件、6 步流程、完成判据、硬约束） |
| `references/taste-spec.md` | 固定视觉规范：色板、版心几何、字号、表格/图表/图片规则、去 AI 味清单 |
| `scripts/ppt_kit.py` | 可复用 `python-pptx` 组件库（顶栏、导语条、卡片、原生表、原生条形图、无变形图框） |
| `scripts/fetch_official_photos.py` | 官方可溯源无水印照片检索工具（自动记录 `purl` + `murl`） |
| `scripts/render_qa.py` | 逐页渲染 QA 脚本（PowerPoint COM / LibreOffice → PDF → PNG） |
| `examples/minimal_demo.py` | 3 页最小可运行样例（封面 + 原生表格/条形图 + 实景案例页） |
| `AGENTS.md` / `CLAUDE.md` | 各 Agent 自动发现入口，直接指向 `SKILL.md` |

## 快速开始

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

> 字体要求：本机需安装 **华文楷体**（Windows / macOS 通常自带；Linux 需手动安装 `STKaiti` 字体文件并刷新 `fc-cache`）。

### 2. 运行最小样例与渲染验收

```bash
python examples/minimal_demo.py
python scripts/render_qa.py examples/out/minimal_demo.pptx examples/out/qa_png
```

### 3. 在其他 Agent 中复用

克隆仓库后，直接让 Agent 读取本仓 `SKILL.md` 与 `references/taste-spec.md`，或将其软链/复制到对应 Agent 的 skills 目录：

```bash
git clone https://github.com/yangmuye103/yangmuyes-ppt.git
```

向 Agent 下达任务时的推荐话术：

> 按 `yangmuyes-ppt` 仓库里的 `SKILL.md` 和 `scripts/ppt_kit.py` 规范，根据 `<你的论文/文档路径>` 制作一份 `<页数>` 页的汇报 PPT。严格遵守蓝白学术风、全稿华文楷体、真实可溯源配图、原生可编辑表格和逐页渲染验收。

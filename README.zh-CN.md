# pptx-native-skill

> **纯 OOXML DrawingML 视觉组件、原生 Morph/动效编排，以及 Windows 桌面 PowerPoint 实机渲染与回读验收——面向 AI Coding Agent 的 PPTX 工程技能库。**

[English](README.md) | 简体中文

多数幻灯片工具止步于 HTML 截图或静态模板填充，**`pptx-native-skill`** 直接下探到 **ISO/IEC 29500 OOXML** 工程层：用代码原生构建 DrawingML 光影、毛玻璃、多边形蒙版、三次贝塞尔曲线、原生 Morph 与点击触发时间轴，配合 `fontTools` 中英文字形度量与 **Windows 桌面版 Microsoft PowerPoint COM 真机验收**（1080p 精确字体渲染、原生形状布尔镂空、放映动画时间轴回读）。所有元素在 PowerPoint 中保持原生可编辑。

---

## 效果展示

以下所有案例均由脚本直接生成原生可编辑 `.pptx`，并经 Windows 桌面 PowerPoint 1080p 渲染导出：

| 暗黑科技发布会风（`AURA-1`） | 高管汇报与原生联动图表（`Q4 AI QA`） |
| :---: | :---: |
| ![暗黑科技发布会风](docs/showcase/demo_keynote_aura1.jpg) | ![高管汇报案例](docs/showcase/demo_executive_q4.jpg) |

| 新中式文化杂志风（`姑苏四季`） | 品牌画册编辑风（`NOON Roastery`） |
| :---: | :---: |
| ![文化杂志风](docs/showcase/demo_culture_gusu.jpg) | ![品牌画册风](docs/showcase/demo_editorial_noon.jpg) |

---

## 直接下载可编辑 `.pptx` 试改

建议直接下载并在 PowerPoint 中打开，修改文字、双击图表改数据，或按 F5 播放 Morph 与动画效果：

- **商业汇报与数据图表样例（6 页，原生可编辑）**：[`examples/showcases/q4_ai_qa_expansion.pptx`](examples/showcases/q4_ai_qa_expansion.pptx)
- **原生 Morph 形状变形与故事场景**：[`components/animation_samples/05_morph_shape_and_story_scene.pptx`](components/animation_samples/05_morph_shape_and_story_scene.pptx)
- **自动编排商务动效**：[`components/animation_samples/06_auto_choreographed_business.pptx`](components/animation_samples/06_auto_choreographed_business.pptx)
- **点击触发互动答题课件**：[`components/animation_samples/03_click_trigger_answer_reveal.pptx`](components/animation_samples/03_click_trigger_answer_reveal.pptx)

---

## 核心特性

- **纯 OOXML 原生 DrawingML 视觉引擎**（`scripts/ooxml_visual_kit.py`）：柔边径向光晕、环境光与窗格投影、毛玻璃卡片、渐变遮罩文字镂空、多边形图片裁切、满屏三次贝塞尔波浪/时间轴，拒绝把页面压扁成死图。
- **原生动效与 Morph 引擎**（`scripts/ooxml_motion_kit.py`、`components/morph_patterns.py`）：支持 `!!` 命名 Morph 配对校验、路径动画、点击触发显隐及智能动效编排（`animation_choreographer.py`）。
- **中文 CJK 真实字形排版度量**（`scripts/office/fonts.py`）：基于 `fontTools` 读取字形宽度，准确测算中英混排换行高度，减少文字溢出与遮挡。
- **Windows 桌面 PowerPoint COM 真机验收**（`scripts/office/powerpoint.py`、`scripts/verify_deck.py`）：真机 1080p 渲染（无 LibreOffice 中文字体跑版问题）、原生形状布尔运算镂空、放映动画时间轴回读，以及退出后零残留进程清理。
- **完整编辑与自动品控工具链**：OOXML XSD 包校验、`qa_check.py --strict` 自动化审计（可编辑文本与纯图页检测、原生图表/表格/超链接统计、悬空动画目标、Morph 配对兼容性、内嵌图片分辨率与媒体完整性、`fontTools` 缺字检查）、`unpack.py` / `repack.py` 解包改稿、`split_merge.py` 长文分合与 `doctor.py` 环境体检。

---

## 平台兼容说明

| 功能 | Windows + Microsoft PowerPoint（已实测） | macOS / Linux（LibreOffice + Poppler 降级） |
| :--- | :---: | :---: |
| 纯 OOXML `.pptx` 生成（视觉组件、图表、Morph、动画） | 已实测通过 | 支持（纯 Python） |
| OOXML XSD 校验与 `qa_check.py --strict` | 已实测通过 | 支持（纯 Python；CJK 缺字检查需安装对应字体） |
| 解包 / 重打包 / 文本提取 / 拆分合并 | 已实测通过 | 支持（纯 Python） |
| 幻灯片 PNG 渲染与总览拼图 | PowerPoint 原生渲染（1080p，字体精确） | 自动降级至 LibreOffice（macOS 尚未实机测试） |
| 形状布尔运算镂空（`com_boolean_ops.py`） | 原生 PowerPoint COM | 需 Windows 桌面版 PowerPoint |
| 放映动画时间轴回读（`--com`） | 原生 PowerPoint COM | 需 Windows 桌面版 PowerPoint |

---

## 快速上手

```bash
# 1. 作为 Agent Skill 安装
npx skills add Polaris-muyang/pptx-native-skill

# 2. 安装 Python 依赖
pip install -r requirements.txt

# 3. 环境体检（只读，不改动系统）
python scripts/doctor.py

# 4. 运行严格 QA 校验与渲染验收
python components/qa_check.py examples/showcases/q4_ai_qa_expansion.pptx --strict
python scripts/verify_deck.py examples/showcases/q4_ai_qa_expansion.pptx --render-dir previews
```

Windows 已安装 PowerPoint 时，可在 `verify_deck.py` 后追加 `--backend powerpoint --com` 开启真机 COM 回读验证。

---

## 上游来源与开源协议

本项目采用 **Apache License 2.0** 协议开源，详见 [LICENSE.txt](LICENSE.txt) 与 [NOTICE](NOTICE)。

底层 OOXML 校验脚手架（`scripts/office/validate.py`、`soffice.py`、XSD 规范表及基础页面工具）源自 [`anthropics/skills` 在 commit `6e83444`（2026-12-01）的 Apache 2.0 `skills/pptx` 目录](https://github.com/anthropics/skills/tree/6e83444ffacecd38b93d1be8381967de84a427f6/skills/pptx)；随附 `.xsd` 仅用于离线包校验，不构成对 ISO/ECMA/Microsoft 规范的独立再分发。原生 DrawingML 视觉/动效引擎、组件库、CJK 字体度量、Windows PowerPoint COM 实机验收及测试集均在此基础上扩展构建。

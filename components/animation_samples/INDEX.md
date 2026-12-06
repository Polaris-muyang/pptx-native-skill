# Native PowerPoint Animation Sample Library — Index

All 6 standalone `.pptx` samples below are **100% PowerPoint-native, zero-macro, zero-video**, editable directly in PowerPoint's Animation Pane, and **verified by opening and inspecting the live `TimeLine` object model in Microsoft PowerPoint 16.0** ([`com_verification_report.json`](com_verification_report.json)).

| # | Playable Sample File | Covered Techniques | Best-Fit Scenarios | Real PowerPoint 16.0 COM Verification |
|---|---|---|---|---|
| 01 | [`01_basic_entrance_exit_emphasis.pptx`](01_basic_entrance_exit_emphasis.pptx) | Fade / Fly / Float / Wipe / Zoom 入场、Pulse 强调、Fade-Out 退出、`<p:pRg>` 按段落逐项出现 | 通用演讲、要点拆解、基础动画速查 | `main_effects=10` · PASS |
| 02 | [`02_motion_path_and_multi_sync.pptx`](02_motion_path_and_multi_sync.pptx) | 三次贝塞尔 `<p:animMotion>` 路径动画 + 3 个里程碑卡精准延迟同步弹出 | 科技流程、数据流转、创意视觉引导 | `main_effects=4` · PASS |
| 03 | [`03_click_trigger_answer_reveal.pptx`](03_click_trigger_answer_reveal.pptx) | 原生 `<p:interactiveSeq>` 点击触发器：4 选项互动判题（错项抖动+红标，对项绿标+答案解析浮入）+ 独立「揭晓答案」按钮 | 教学课件、课堂随堂测验、互动问答 | `interactive_seqs=5, trigger_effects=12` · PASS |
| 04 | [`04_hanzi_stroke_order.pptx`](04_hanzi_stroke_order.pptx) | 汉字笔顺矢量动画（实验性/已降级） | **不推荐用于正式交付**：实测放映中存在两大原生限制——① 仅绑触发器时点击画布其他区域会直接翻页；② PPT 原生单向 `wipe_in` 无法沿折/钩/撇曲线走笔，观感偏“平面覆盖” | **Experimental / Not Recommended**（实测交互体验未达标，已标记弃用） |
| 05 | [`05_morph_shape_and_story_scene.pptx`](05_morph_shape_and_story_scene.pptx) | 3 页连续 `!!StoryOrb` / `!!StoryWave` Morph 图形变形（圆日→聚焦舞台→圆角终章卡）+ 贝塞尔流星轨迹 | 品牌故事、发布会主视觉转场、绘本/情景教学 | `main_effects=5, transitions=[0, 3954(Morph), 3954(Morph)]` · PASS |
| 06 | [`06_auto_choreographed_business.pptx`](06_auto_choreographed_business.pptx) | `auto_choreograph_slide()` 全自动语义动画编排（自动跳过背景/装饰线，单页上限 ≤7 元素，含原生图表与 Bento 网格） | 日常客户订单批量交付、零手工设动画 | `main_effects=13, transitions=[3849(Fade), 3853(Push)]` · PASS |

---

## Compatibility & Known Limitations
- **Interactive Triggers (`interactiveSeq`)**: Supported natively in Microsoft PowerPoint 2013/2016/2019/2021/365 and WPS Presentation. Note: clicking trigger buttons works in **Slide Show (`F5`)** mode (not Edit mode).
- **Morph (`!!name`)**: Requires PowerPoint 2019/365 or WPS (newer builds); older PowerPoint 2013 falls back gracefully to a clean Fade transition via `<mc:AlternateContent>`.
- **Hanzi Stroke Order**: Online `hanzi-writer-data` covers 9,000+ standard characters; offline fallback currently bundles `山`、`水`、`中` (easily extensible via `_BUILTIN_HANZI_STROKES`). Complex hooked strokes (`折`/`钩`) use primary axis `wipe_in` — for multi-direction calligraphic bends, splitting at the corner produces even smoother reveals.
- **Unverified / Deferred**: PowerPoint **Summary Zoom / Section Zoom** (`<p16:sectionPr>`) and **Custom Slide Shows** (`<p:custShowLst>`) remain marked as unverified (use `interaction_nav.py` hyperlinks + Morph as the 100% compatible alternative).

# pptx-native-skill

> **Pure-OOXML DrawingML visuals, native Morph/motion choreography, and real desktop PowerPoint verification—packaged as an AI coding agent skill.**

English | [简体中文](README.zh-CN.md)

Most presentation generators stop at HTML screenshots or static template fills. **`pptx-native-skill`** goes deeper into the **ISO/IEC 29500 OOXML** engineering layer: programmatic DrawingML lighting, glassmorphism, custom masks, cubic Bezier curves, native Morph & click-triggered timelines, `fontTools` CJK glyph/box metrics, and **real Windows Microsoft PowerPoint COM verification** (1080p exact-font rendering, native shape booleans, and Slide Show animation readback). Every element stays natively editable inside PowerPoint.

---

## Visual Showcase

Every slide below was generated programmatically as a native editable `.pptx` and rendered directly from Microsoft PowerPoint at 1080p:

| Dark Tech Keynote (`AURA-1`) | Executive Report & Native Charts (`Q4 AI QA`) |
| :---: | :---: |
| ![Dark Tech Keynote Showcase](docs/showcase/demo_keynote_aura1.jpg) | ![Executive Report Showcase](docs/showcase/demo_executive_q4.jpg) |

| Cultural Editorial (`Gusu Four Seasons`) | Brand Editorial (`NOON Roastery`) |
| :---: | :---: |
| ![Cultural Editorial Showcase](docs/showcase/demo_culture_gusu.jpg) | ![Brand Editorial Showcase](docs/showcase/demo_editorial_noon.jpg) |

### Component & Motion Highlights

| Data-Linked Before/After Takeaway | Morph Zoom Sequence | Cubic Bezier Timeline | Glassmorphism & Ambient Lighting |
| :---: | :---: | :---: | :---: |
| ![Before/After Chart](components/previews/before_after_chart_takeaway.jpg) | ![Morph Zoom Sequence](components/previews/image_morph_zoom_pair_sequence.jpg) | ![Milestone Timeline](components/previews/milestone_timeline.jpg) | ![Glassmorphism Showcase](components/previews/glassmorphism_showcase.jpg) |

---

## Try an Editable `.pptx` Right Now

Download and open these directly in PowerPoint to inspect editable text, live data charts, Morph transitions, and click-triggered animations:

- **Executive Data & Visual Deck (6 slides, editable charts & tables)**: [`examples/showcases/q4_ai_qa_expansion.pptx`](examples/showcases/q4_ai_qa_expansion.pptx)
- **Native Morph Shape & Story Scene**: [`components/animation_samples/05_morph_shape_and_story_scene.pptx`](components/animation_samples/05_morph_shape_and_story_scene.pptx)
- **Auto-Choreographed Business Motion**: [`components/animation_samples/06_auto_choreographed_business.pptx`](components/animation_samples/06_auto_choreographed_business.pptx)
- **Click-Triggered Quiz / Answer Reveal**: [`components/animation_samples/03_click_trigger_answer_reveal.pptx`](components/animation_samples/03_click_trigger_answer_reveal.pptx)

---

## Key Capabilities

- **Pure-OOXML Native DrawingML Visuals (`scripts/ooxml_visual_kit.py`)**: Soft-edge radial glows, ambient & window-gobo environment lighting, frosted glassmorphism cards, gradient-mask text knockouts, custom polygon masks, and full-bleed cubic Bezier waves/timelines—zero rasterized slide flattening.
- **Native PowerPoint Motion & Morph (`scripts/ooxml_motion_kit.py`, `components/morph_patterns.py`)**: `!!`-named Morph transitions with pair compatibility validation, motion paths, click-triggered reveals, and automatic slide choreography (`animation_choreographer.py`).
- **CJK-Aware Typography Measurement (`scripts/office/fonts.py`)**: TrueType glyph-width metrics via `fontTools` to accurately measure Chinese/English mixed text boxes and prevent silent overflow.
- **Real Desktop PowerPoint Verification (`scripts/office/powerpoint.py`, `scripts/verify_deck.py`)**: Windows PowerPoint COM integration for true-font 1080p PNG rendering, native shape boolean operations (`com_boolean_ops.py`), Slide Show animation timeline readback (`verify_animations_com.py`), and zero-orphan process cleanup.
- **Full Editing & Automated QA Pipeline**: Strict OOXML XSD package validation, `qa_check.py --strict` auditing (native editability & image-only slide detection, native charts/tables/hyperlinks counts, stranded animation targets, Morph pair compatibility, embedded image resolution/media integrity, and `fontTools` missing-glyph checks), `unpack.py` / `repack.py`, `split_merge.py` for 30+ slide decks, and `doctor.py` environment diagnostics.

---

## Platform Support Matrix

| Capability | Windows + Microsoft PowerPoint *(verified)* | macOS / Linux *(LibreOffice + Poppler fallback)* |
| :--- | :---: | :---: |
| Pure-OOXML `.pptx` generation (visuals, charts, Morph, animations) | Verified | Supported *(pure Python)* |
| OOXML XSD schema validation & `qa_check.py --strict` | Verified | Supported *(pure Python; CJK glyph checks require matching fonts installed)* |
| Unpack / repack / text extraction / split & merge | Verified | Supported *(pure Python)* |
| Slide PNG rendering & contact-sheet overview | Native PowerPoint (1080p, exact fonts) | LibreOffice fallback (`soffice` + `pdftoppm`, *untested on macOS*) |
| Shape boolean knockouts (`com_boolean_ops.py`) | Native PowerPoint COM | Requires Windows PowerPoint |
| Slide Show animation timeline readback (`--com`) | Native PowerPoint COM | Requires Windows PowerPoint |

---

## Quick Start

### 1. Install as an Agent Skill

```bash
npx skills add Polaris-muyang/pptx-native-skill
```

Or clone directly into your agent's skills directory (e.g., `.agents/skills/pptx-native` or `.claude/skills/pptx-native`).

### 2. Install Python Dependencies

```bash
pip install -r requirements.txt
```

### 3. Check Your Environment

```bash
python scripts/doctor.py
```

`doctor.py` inspects Python packages, system fonts, Windows PowerPoint COM availability, and LibreOffice fallback without mutating your environment.

### 4. Build & Verify a Runnable Example

```bash
# Generate the 6-deck animation & Morph sample library
python examples/build_animation_sample_library.py

# Run strict OOXML + layout QA on the executive showcase
python components/qa_check.py examples/showcases/q4_ai_qa_expansion.pptx --strict

# Full verification (OOXML + QA + rendered slide overview)
python scripts/verify_deck.py examples/showcases/q4_ai_qa_expansion.pptx --render-dir previews
```

On Windows with Microsoft PowerPoint installed, add `--backend powerpoint --com` to `scripts/verify_deck.py` to also execute live PowerPoint COM open/readback checks.

### 5. Run the Verification Test Suite

```bash
python tests/verify_p0_features.py
python tests/verify_deck_theme.py
python tests/verify_doctor_and_choreographer.py
python tests/verify_environment_lighting.py
```

---

## Repository Structure

```text
pptx-native-skill/
├── SKILL.md                    # Agent skill entrypoint & workflow specification
├── components/                 # Reusable layouts, themes, Morph patterns, QA & COM ops
│   ├── INDEX.md                # Compact component catalog with visual previews
│   ├── SIGNATURES.md           # AST-extracted public API signatures (saves agent context)
│   ├── deck_theme.py           # 4 curated themes + native slide-master sync
│   ├── qa_check.py             # Editability, media, glyph, animation & Morph auditor
│   └── animation_samples/      # Verified editable animation & Morph .pptx samples
├── scripts/
│   ├── ooxml_visual_kit.py     # Native DrawingML lighting, glass, masks, Bezier waves
│   ├── ooxml_motion_kit.py     # Native OOXML animations, triggers & Morph helpers
│   ├── doctor.py               # Read-only environment diagnostics
│   ├── verify_deck.py          # Unified validation, QA, rendering & COM verifier
│   ├── render_slides.py        # 1080p PowerPoint / LibreOffice renderer & overview grid
│   ├── split_merge.py          # Multi-part deck splitting and merging
│   └── office/                 # OOXML validators, XSD schemas, CJK font metrics & COM bridge
├── references/                 # Visual design engine, typography/motion & editing guides
├── examples/                   # Reproducible showcase builders & editable sample .pptx
├── tests/                      # Automated regression and visual-diff verification scripts
├── LICENSE.txt                 # Apache License 2.0
└── NOTICE                      # Upstream attribution & third-party schema notices
```

---

## Upstream Attribution & License

Licensed under the **Apache License, Version 2.0** — see [LICENSE.txt](LICENSE.txt) and [NOTICE](NOTICE).

The underlying OOXML validation scaffolding (`scripts/office/validate.py`, `scripts/office/soffice.py`, XSD schemas, and basic slide utilities) is derived from the Apache-2.0-licensed `skills/pptx` tree in [`anthropics/skills` (`6e83444`, 2026-12-01)](https://github.com/anthropics/skills/tree/6e83444ffacecd38b93d1be8381967de84a427f6/skills/pptx). Bundled ISO/ECMA/Microsoft `.xsd` files are included strictly for offline package validation and do not constitute an independent specification redistribution. All native DrawingML visual primitives, motion/Morph engines, component library, CJK metrics, Windows PowerPoint COM automation, QA checks, and verification suites were built on top of that Apache-2.0 baseline.

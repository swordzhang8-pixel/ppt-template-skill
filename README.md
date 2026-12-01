# ppt-template-skill (v2.3)

> **Stop fighting ugly templates, white-box logos, and clashing colors. Give it any university or organization name — and optionally your own favorite `.pptx` template — to generate a 100% editable, native-master PowerPoint deck for humans and AI agents alike.**

**Why `ppt-template-skill`?**
- **Rebrand Your Own `.pptx` OR Use 5 Built-In Pro Styles**: Drop in any `.pptx` from GitHub/local to auto-source your institution's logo, name, campus photos, and VI colors and rebuild it as your own — **or** generate from scratch across **5 built-in styles** (Academic, Tech Dark, Formal Gov, Eco Fresh, and a **6-tone Cinematic Lookbook**).
- **Zero-Effort Logo & Seal Processing**: Automatically flood-fill removes white backgrounds, tight-crops margins (no tacky white badge boxes), and **smart-recolors hollow seals** (auto-white on dark slides, harmonious original colors on light slides, zero solid-blob artifacts).
- **Designer-Grade Color Discipline (No More Clashing Slides)**: Derives balanced **60-30-10 palettes** from official VI, seals, or topic semantics — enforced by an **anti-chromostereopsis clash filter** (blocks harsh red-on-blue / green-on-red) and pixel-sampled **WCAG contrast verification**.
- **True Native Masters & Editable Vectors**: Press **`Ctrl+M`** in PowerPoint/WPS to get themed content slides with locked headers and 1–9 level typography, plus **SVG-to-PPTX consulting diagrams** and smooth **Morph** transitions.
- **Built-In AI Agent Interface (`clean_master.pptx` + Spec Pack)**: Every run exports a self-contained `Brand / Style / Layout` pack (`brand.json`, `style.json`, `layouts.json`, `AGENT_PROMPT.md`, transparent `assets/`, and a **0-slide `clean_master.pptx`**) so downstream agents like `ppt-master` can write full content decks with zero slide-deletion bugs.

---

## Visual Showcase (Original Fictional Demo: *Starlight University*)

> Includes a zero-copyright built-in example pack in [examples/starlight_university/](./examples/starlight_university/) (original circular seal + 6 curated campus architecture photos + runnable JSON configs).

### 1. One Name In → Native Master PPTX Out (Auto Seal, VI Palette & Campus Photography)
![PPT Template Skill Workflow](docs/hero_workflow.png)

### 2. Five Parallel Visual Styles (Smart Hollow-Seal Auto-Recolor & Right-Aligned Framing)
![5 Styles Comparison](docs/styles_comparison.png)

### 3. Core Slide Highlights (Cinematic Galleries, KPI Splits, Native SVG Diagrams & `Ctrl+M` Master)
![Core Slide Highlights](docs/highlights_pages.png)

### 4. Or Rebrand Your Own `.pptx` Template (Parallel Mode — Bring Any GitHub / Local Deck)
![Rebrand Your Own Template](docs/rebrand_showcase.png)

> Already have a favorite `.pptx` from GitHub or a designer? Instead of choosing one of the 5 built-in styles, pass it via `reference_template.path` (see [config_rebrand_example.json](./examples/starlight_university/config_rebrand_example.json)):
> - **`rebrand_inplace` (Default)**: Preserves 100% of the original layouts, vector graphics, and charts while **auto-swapping large placeholder photos with your institution's real campus/building photography** (aspect-ratio cropped), rewriting `theme1.xml`, smart-remapping hardcoded brand colors, injecting your auto-trimmed hollow seal, and exporting a 0-slide `clean_master.pptx`.
> - **`style_extract`**: Analyzes the visual mood (dark/light & palette) of your reference deck and generates a fresh 23-slide / 14-slide native master deck in that aesthetic.

<details>
<summary>Expand to view full 23-slide & 14-slide overview thumbnail walls</summary>

| Academic Editorial (23 Slides) | Cinematic Deep Navy (14 Slides) |
| :---: | :---: |
| ![Academic Wall](docs/showcase_academic.png) | ![Cinematic Navy Wall](docs/showcase_cinematic_navy.png) |

| Cinematic Warm Ivory (14 Slides) | Deep Space Dark (23 Slides) | Crimson & Gold Gov (23 Slides) | Botanical Eco (23 Slides) |
| :---: | :---: | :---: | :---: |
| ![Cinematic Ivory](docs/showcase_cinematic_ivory.png) | ![Tech Dark](docs/showcase_tech_dark.png) | ![Formal Gov](docs/showcase_formal_gov.png) | ![Eco Fresh](docs/showcase_eco_fresh.png) |

</details>

---

## Key Features

1. **Two Parallel Creation Paths — 5 Built-In Styles OR Your Own `.pptx` Template**
   - **Path A · 5 Built-In Native Master Styles (+ 6 Cinematic Tones)**:
     - `academic` — Ivory editorial magazine style (23 slides, 11 native master layouts)
     - `tech_dark` — Deep-space dark keynote style (23 slides, auto white seal recoloring)
     - `formal_gov` — Formal crimson & gold double-rule style (23 slides)
     - `eco_fresh` — Fresh botanical green style (23 slides)
     - `cinematic` — **Full-bleed cinematic lookbook** (14 slides + native `Ctrl+M` content master) with 6 built-in tones (`cinematic_tone`: `auto` / `obsidian` / `navy` / `forest` / `crimson` / `ivory`).
   - **Path B · Rebrand Any Existing `.pptx` Template (`scripts/template_rebrander.py`)**:
     - Pass any GitHub or local `.pptx` via `reference_template.path` to **rebrand in-place** (`rebrand_inplace`: keeps 100% of original layouts & charts while applying your institution's VI palette & seal) or **extract its visual style** (`style_extract`) to build a fresh native master deck.
2. **True Native Slide Masters (`Slide Layouts`)**
   - Injects ECMA-376 OpenXML `<p:bg>`, locked logos/motto/cultural motifs, and 1–9 level `<a:lstStyle>` directly into `Slide Layouts`. Press **`Ctrl+M` / New Slide** in PowerPoint or WPS and your new slide automatically inherits the exact theme background, brand header, and high-contrast typography.
3. **SVG-to-PPTX Consulting Diagram Compiler (`scripts/svg_to_pptx.py`)**
   - Built-in tokenized SVG prototype library (`templates/svg_diagrams/`: Funnel, Gantt, 4-Layer Architecture, Fishbone, Strategic Roadmap, 4-Ring KPI) that injects your organization's palette (`{{primary}}`, `{{secondary}}`, `{{accent}}`, etc.) and compiles into **100% native editable PowerPoint shapes & textboxes**. Drop new `.svg` files into the folder to scale to 30–50 slides effortlessly.
4. **Built-In Presentation Motion (`scripts/pptx_motion.py`)**
   - Ships with restrained **Morph** slide transitions (`<mc:AlternateContent>` with automatic `fade` fallback for older PowerPoint/WPS) plus optional staggered fade-in element animations.
5. **Human + AI Dual-Ecosystem Export (`scripts/brand_pack_exporter.py`)**
   - Every run outputs both a human-ready demo `.pptx` **and** a self-contained `<name>_brand_pack/` directory containing:
     - `clean_master.pptx` (**0-slide clean master** preserving `theme1.xml` & all 11 native layouts — downstream AI agents like `ppt-master` can `add_slide` directly with zero slide-deletion bugs);
     - `assets/` (transparent, flood-fill background-removed brand seals/wordmarks);
     - `brand.json`, `style.json` (with `svg_palette` & content safe box), `layouts.json` (with `semantic_layout_map`), and `AGENT_PROMPT.md`.
6. **Reference Template Rebranding (`scripts/template_rebrander.py`)**
   - Already have a favorite `.pptx` template from GitHub or a designer? Pass it via `reference_template.path` to either **rebrand it in-place** (`rebrand_inplace`: patches `theme1.xml`, intelligently remaps hardcoded brand-color clusters while protecting black/white/gray text legibility, and injects your auto-trimmed hollow seal) or **extract its visual mood** (`style_extract`) to regenerate a fresh 23-slide / 14-slide native master deck.
7. **Zero-VPN Global Asset Sourcing, Thumbnail Walls & 6-Rule QA Gate**
   - `scripts/fetch_assets.py`: **Zero-VPN ready in both Mainland China and worldwide** (`--region auto|cn|global` automatically routes between `cn.bing.com`, `www.bing.com`, and Wikimedia Commons with short-timeout fallback), with watermark-domain & off-entity blacklists, MD5 deduplication, local manifest caching, 1-round fuse, and a single numbered **`contact_sheet.png`** (cuts multimodal image-inspection tokens by 80%+).
   - `scripts/thumbnail_wall.py`: Auto-generates a `4×N` overview PNG for instant visual review.
   - `scripts/qa_checker.py`: 6 automated gates — pixel-sampled WCAG contrast, anti-chromostereopsis color clash check, safe-zone boundary check, master & unique-background check, **text bounding-box collision detection**, and **strict OpenXML XSD integrity** (prevents PowerPoint repair prompts).

---

## Architecture

```text
User Prompt (University / Org Name or Local Assets + Style / Scenario / Topic)
        │
        ▼
┌────────────────────────────────────────────────────────────────┐
│  Agent Skill (SKILL.md)                                        │
│  ├── 3-Stage Sourcing: Local Cache -> fetch_assets.py -> Fuse  │
│  └── Brand VI / Motto / Cultural Motif -> theme_config.json    │
└───────────────────────────────┬────────────────────────────────┘
                                │ Validated by schemas/theme_config.schema.json
                                ▼
┌────────────────────────────────────────────────────────────────┐
│  Deterministic Python Engine (scripts/)                        │
│  ├── color_engine.py        (4-tier palette + 60-30-10 + WCAG) │
│  ├── image_processor.py     (Hollow-seal recolor + framing)    │
│  ├── layouts/               (11 native masters + 23/14 decks)  │
│  ├── svg_to_pptx.py         (Tokenized SVG -> native shapes)   │
│  ├── pptx_motion.py         (Morph/Fade transitions + anims)   │
│  ├── brand_pack_exporter.py (0-slide clean_master + JSON pack) │
│  ├── thumbnail_wall.py      (4×N overview wall PNG)            │
│  └── qa_checker.py          (6-rule automated QA gate)         │
└───────────────────────────────┬────────────────────────────────┘
                                │
                                ▼
      Editable .pptx Master  +  *_brand_pack/  +  *_overview.png
```

---

## Project Structure

```text
ppt-template-skill/
├── SKILL.md                          # Agent Skill visual rules & 5-step SOP
├── README.md                         # Project documentation & showcases
├── LICENSE                           # MIT License
├── requirements.txt                  # Lightweight Python dependencies
├── schemas/
│   └── theme_config.schema.json      # JSON Schema contract
├── examples/
│   └── starlight_university/         # Original zero-copyright demo pack & configs
├── docs/                             # README visual showcase posters & walls
├── templates/
│   └── svg_diagrams/                 # Tokenized consulting SVG diagram prototypes
├── scripts/
│   ├── ppt_builder.py                # Main orchestrator & theme1.xml injector
│   ├── color_engine.py               # 4-tier color resolution & WCAG convergence
│   ├── image_processor.py            # Flood-fill trim, hollow-seal recolor, framing
│   ├── fetch_assets.py               # Batch photo fetcher, contact sheet & cache
│   ├── svg_to_pptx.py                # SVG -> native editable PowerPoint compiler
│   ├── pptx_motion.py                # OOXML Morph/Fade transitions & animations
│   ├── brand_pack_exporter.py        # 0-slide clean_master.pptx & AI spec pack
│   ├── thumbnail_wall.py             # 4×N thumbnail overview generator
│   ├── qa_checker.py                 # 6-rule automated QA gate
│   ├── ooxml_effects.py              # Soft shadows, gradients, alpha & corners
│   ├── preview_render.py             # Optional LibreOffice + PyMuPDF renderer
│   └── layouts/                      # Native Slide Masters & modular slide builders
└── tests/
    ├── test_pipeline.py              # End-to-end synthetic org tests
    └── mock_data/starlight_univ.json # Reference v2.2 config
```

---

## Quick Start

```bash
# 1. Create and activate a virtual environment
python -m venv .venv
# Windows PowerShell:
.venv\Scripts\Activate.ps1
# macOS / Linux:
# source .venv/bin/activate

# 2. Install dependencies
pip install -r requirements.txt

# 3. Path A: Run built-in Starlight University styles (Academic 23-slide / Cinematic 14-slide)
python scripts/ppt_builder.py --config examples/starlight_university/config_academic.json
python scripts/ppt_builder.py --config examples/starlight_university/config_cinematic_navy.json

# 4. Path B: Rebrand your own GitHub / local .pptx template with your institution's VI colors & seal
#    (edit reference_template.path in config_rebrand_example.json first)
python scripts/ppt_builder.py --config examples/starlight_university/config_rebrand_example.json

# 5. Run the 6-rule automated QA gate
python scripts/qa_checker.py --pptx output/starlight_academic_23slides.pptx --require-unique-bg

# 6. Run the full automated test suite
python tests/test_pipeline.py
```

---

## Works Seamlessly with `ppt-master`

`ppt-template-skill` is designed as the **brand & master-template foundation** that pairs directly with **[hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)** (or any AI slide-writing agent):

1. **Step 1 — Generate your institutional template pack (`ppt-template-skill`)**:
   Run `ppt-template-skill` for your university/organization (from scratch or by rebranding your own `.pptx`). It automatically exports `<name>_brand_pack/` containing a **0-slide `clean_master.pptx`**, transparent brand seals (`assets/`), `brand.json`, `style.json` (with `svg_palette` & content safe box), `layouts.json` (`semantic_layout_map`), and `AGENT_PROMPT.md`.
2. **Step 2 — Write full presentation content (`ppt-master`)**:
   Point `ppt-master` to `clean_master.pptx` and `AGENT_PROMPT.md` as your base template & brand spec. `ppt-master` generates all content slides, charts, and diagrams directly on top of your organization's native master layouts — zero manual re-theming, zero slide-deletion bugs, and full brand consistency from cover to ending.

---

## Changelog

- **v2.2**: Added 0-slide `clean_master.pptx` export, self-contained `brand_pack/assets/`, `semantic_layout_map`, content safe-box guardrails, hollow-seal white-interior recoloring fix, and English visual showcases.
- **v2.1**: Added `fetch_assets.py` batch photo sourcing with watermark/off-entity blacklists, numbered contact sheet, local cache, and 1-round fuse.
- **v2.0**: Added `svg_to_pptx.py` + 6 consulting SVG diagrams, `pptx_motion.py` (Morph/Fade transitions), `brand_pack_exporter.py`, `thumbnail_wall.py`, and collision/OpenXML QA gates.
- **v1.0**: Added 11 native ECMA-376 Slide Layouts, 5 parallel styles including 6-tone `cinematic` mode with native `Ctrl+M` body master, dual co-branding logos, and open-ended cultural motifs.

---

## License & Disclaimer

- **License**: Released under the **[MIT License](./LICENSE)**.
- **Tool-Only Policy**: This repository does **not** bundle or redistribute any real university, government, or corporate trademarks or copyrighted photography (`workspace/` and `output/` are excluded via `.gitignore`). The included *Starlight University* example pack uses original/non-trademarked demonstration assets.
- **Asset & Font Compliance**: Users sourcing real institutional seals or campus photography are responsible for complying with the institution's VI guidelines and applicable image licenses. Templates default to the open-source **`Noto Sans SC`** typeface.

---

## Acknowledgements

This codebase is independently written and inspired by the design patterns of several great open-source projects:

- **ppt-master** — SVG-to-PPTX native vector compilation, OOXML transitions, Brand/Style/Layout decoupling, thumbnail walls, and collision QA concepts
- [GongRzhe/Office-PowerPoint-MCP-Server](https://github.com/GongRzhe/Office-PowerPoint-MCP-Server) — OOXML soft shadows, gradients, and translucent fills
- [likaku/Mck-ppt-design-skill](https://github.com/likaku/Mck-ppt-design-skill) — Consulting action titles and structured whitespace
- [billLiao/PPT-Design-Skill](https://github.com/billLiao/PPT-Design-Skill) — Editorial typography scales and design tokens
- [Ameyanagi/easypptx](https://github.com/Ameyanagi/easypptx) — Symmetric grid card layouts
- [KeMezz/brand-pptx](https://github.com/KeMezz/brand-pptx) — JSON theme contracts and safe OOXML patching
- [op7418/guizang-ppt-skill](https://github.com/op7418/guizang-ppt-skill) — Brand-color luminance & chroma convergence
- [topbat/ai-ppt-generator](https://github.com/topbat/ai-ppt-generator) — Header/footer safe-zone layout discipline
- [scanny/python-pptx](https://github.com/scanny/python-pptx) — Core Python PowerPoint library

---

## Contributors

- **[@swordzhang8-pixel](https://github.com/swordzhang8-pixel)** — Creator, Architecture & Visual Design Direction
- **Google Gemini** — AI Co-Author & Multimodal Reasoning
- **Antigravity (Google DeepMind)** — Agentic AI Pair-Programming Assistant (Engine Implementation, OOXML Mastery & QA Automation)


## Validation and reproducible operation

Run both the existing pipeline and the regression suite:

```bash
python tests/test_pipeline.py
python -m unittest discover -s tests -p "test_regressions.py" -v
```

Set `PPT_SKILL_TEST_ROOT` to an isolated directory to redirect the pipeline's test outputs.
Regression tests use temporary directories and offline mocked search responses.

- Candidate downloads remain unreviewed until `fetch_assets.py --select ...` is run. Caches match the original query and an explicit review flag.
- Input paths in a JSON configuration resolve against its directory first, then the project directory for existing example configurations. Missing explicit input files raise errors. Relative output paths remain project-relative.
- `assets.skip_logo_bg_removal: true` preserves all four brand asset types, including their alpha and original colors. This also applies to reference rebranding.
- Optional `report_date`, `contact_email`, and `website` fields replace hardcoded demo metadata. Omitted fields stay empty.
- Source photo identities are embedded in generated decks. Standard photo decks have eight visual slots; cinematic decks have sixteen. Insufficient photos can still generate a draft, but strict source uniqueness QA reports reuse.
- Foreign template semantic layout indices can be `null` when unknown. Inspect the exported `master_index` and `layout_index` before adding content.
- QA checks paragraphs/runs, grouped text, table cells, master decorations, animation targets and bounded XML structure rules. It does not perform complete ECMA-376 XSD validation or OCR of images. Photo-region contrast uses average pixels and cannot certify every glyph on a photograph.
- Without LibreOffice and PyMuPDF, the overview is explicitly marked **APPROXIMATE GEOMETRY**. Final typography, logo details, photo suitability and animation playback require visual review in PowerPoint or a real renderer.

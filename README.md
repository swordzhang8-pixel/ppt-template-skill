# ppt-template-skill · v2.5

Generate branded PowerPoint templates for universities and organizations, or rebrand an existing PPTX. Export native layouts, editable diagrams, a clean master, and an AI-ready brand pack.

An AI agent uses `SKILL.md` to research the institution and prepare assets and configuration. The Python engine builds the presentation from local files and JSON. Online research depends on the agent's available tools and network access.

## What you can build

- **Native templates** in Academic, Tech Dark, Formal Gov and Eco Fresh styles, each with 23 example slides and 11 reusable layouts.
- **Cinematic templates** with 14 example slides and six tones, including dark and ivory treatments.
- **Rebranded PPTX files** that retain the source slide structure while updating theme colors, selected color clusters and large slide-level photographs. Photo replacement retains shape IDs, rotation, effects and animation targets.
- **An AI brand pack** containing `clean_master.pptx`, brand assets, `brand.json`, `style.json`, `layouts.json` and `AGENT_PROMPT.md`.
- **Technical QA** for text contrast, overlapping text boxes, source-photo reuse, missing backgrounds, animation references and known XML structure errors.

## Visual examples

The included *Starlight University* examples use a fictional identity and six campus illustrations.

![Workflow](docs/hero_workflow.png)
![Built-in styles](docs/styles_comparison.png)
![Selected layouts](docs/highlights_pages.png)
![Reference-template rebranding](docs/rebrand_showcase.png)

<details>
<summary>Example overview images</summary>

| Academic | Cinematic navy |
| --- | --- |
| ![Academic](docs/showcase_academic.png) | ![Cinematic navy](docs/showcase_cinematic_navy.png) |

| Cinematic ivory | Tech Dark | Formal Gov | Eco Fresh |
| --- | --- | --- | --- |
| ![Ivory](docs/showcase_cinematic_ivory.png) | ![Dark](docs/showcase_tech_dark.png) | ![Formal](docs/showcase_formal_gov.png) | ![Eco](docs/showcase_eco_fresh.png) |

These images illustrate the design styles. Generate the current examples to inspect the latest behavior.
</details>

## Quick start

Run commands from the repository directory with Python 3.11 or later.

```bash
python -m venv .venv
# Windows PowerShell
.venv\Scripts\Activate.ps1
# macOS / Linux
# source .venv/bin/activate

python -m pip install -r requirements.txt
python scripts/ppt_builder.py --config examples/starlight_university/config_academic.json --qa --require-unique-bg --qa-report output/starlight_qa.json
```

The Academic example passes strict technical QA with the six bundled images. Two gallery slots remain editable image placeholders. Supply eight unique photographs to fill the cover, three chapter layouts, ending and all three gallery slots.

The Cinematic example demonstrates a photo draft using the same six images:

```bash
python scripts/ppt_builder.py --config examples/starlight_university/config_cinematic_navy.json --qa
```

Cinematic uses sixteen photo slots. Provide sixteen unique sources before running `--require-unique-bg` on a fully illustrated cinematic deck.

For an existing template, set `reference_template.path` in the rebrand example configuration:

```bash
python scripts/ppt_builder.py --config examples/starlight_university/config_rebrand_example.json --qa
```

Rebranding writes its final PPTX atomically after image processing and package validation succeed. Input and output may name the same file. Foreign layouts and drawing features still need visual review.

## Configuration and inputs

Use [the JSON Schema](schemas/theme_config.schema.json) and [example configurations](examples/starlight_university/).

| Setting | Behavior |
| --- | --- |
| `style` | `academic`, `tech_dark`, `formal_gov`, `eco_fresh`, `cinematic` or `auto` |
| `cinematic_tone` | `auto`, `obsidian`, `navy`, `forest`, `crimson` or `ivory` |
| `reference_template.mode` | `rebrand_inplace` updates an existing deck; `style_extract` maps its light/dark mood to a built-in style |
| `assets.skip_logo_bg_removal` | Preserves original alpha and colors for logos, secondary logos, wordmarks and lockups |
| `assets.bg_overlay_opacity` | Optional built-in background tint strength from 0 to 0.95, applied before the protective text gradient; omission preserves each style's original tint |
| `report_date`, `contact_email`, `website` | Optional display metadata; omitted values stay empty |
| `motion.transition` | `morph`, `fade`, `push` or `none` |
| `include_svg_diagrams` | Adds the six bundled editable diagrams to standard styles |

Input paths resolve relative to the JSON file first, then relative to the repository for legacy example paths. Relative PPTX output paths remain repository-relative. Missing explicitly supplied input files raise errors.

Keep original logos as PNG with alpha. Rasterize an SVG logo using a suitable converter before passing it to Pillow-based image processing.

## Asset collection

```bash
python scripts/fetch_assets.py --query "University name campus architecture" --out workspace/my_org/photos --count 16 --region auto
python scripts/fetch_assets.py --out workspace/my_org/photos --select 1,2,3,4,5,6,7,8
```

Inspect `contact_sheet.png`, the original images and source pages before selecting IDs. Candidate downloads are unreviewed until selection. Caches require the same query and an explicit review flag. Search channels have timeouts and network-dependent availability.

If search fails, inspect diagnostics and use official media pages or user-supplied files. Record the source page and applicable usage information. Label generated atmosphere images as illustrations.

## SVG diagrams

The compiler supports `rect`, `circle`, `ellipse`, `polygon`, `line`, `text`/`tspan` and groups with a single `translate(...)`. Use explicit colors or the palette tokens from `style.json`. Unsupported elements, inline CSS and unsupported transforms raise errors before conversion.

The six bundled diagrams are supported. General SVG files containing paths, masks, filters or external images require conversion or a different renderer.

## QA and preview

```bash
python scripts/qa_checker.py --pptx output/starlight_academic_23slides.pptx --require-unique-bg
python scripts/preview_render.py --pptx output/starlight_academic_23slides.pptx --out workspace/preview
```

The preview command requires LibreOffice on PATH and PyMuPDF. Without them, the overview generator labels its output **APPROXIMATE GEOMETRY**.

A technical pass leaves `visual_review` pending in the JSON report. XML checks cover known structure errors. Photo contrast uses average region pixels. Logo detail, actual typography, scene suitability and animation playback require visual review in PowerPoint or a real render.

Generated decks embed source-photo identities for uniqueness checks. Legacy and external files without that manifest receive a limited embedded-background check.

## Using the brand pack with other agents

Load `clean_master.pptx` and provide `AGENT_PROMPT.md` with the JSON specifications to an agent capable of editing PPTX files, such as [ppt-master](https://github.com/hugohe3/ppt-master).

Inspect `semantic_layout_map` before selecting layouts. Unknown indices are `null`; each layout also has a `master_index` and local `layout_index`. Integration depends on the downstream agent. This repository's tests exercise its own Python pipeline.

## Tests

```bash
python tests/test_pipeline.py
python -m unittest discover -s tests -p "test_regressions.py" -v
```

Set `PPT_SKILL_TEST_ROOT` to redirect pipeline fixtures and outputs to an isolated directory. Regression tests use temporary files and offline mocked search responses. GitHub Actions runs both suites.

## Changelog

- **v2.5** adds atomic rebranding, early XML validation, effective photo tint settings, SVG capability errors, a generation-plus-QA command, JSON reports and corrected example photo allocation.
- **v2.4** adds search routing diagnostics and reviewed-cache handling, source-photo tracking, safer image replacement, expanded QA and regression CI.
- **v2.3** adds reference-template rebranding and light/dark style extraction.
- **v2.2** adds clean master export, bundled brand assets and semantic layout metadata.
- **v2.0–2.1** adds SVG diagrams, transitions, brand packs, thumbnail walls and batch asset sourcing.
- **v1.0** introduces native layouts and the built-in visual styles.

## License and assets

Code is released under the [MIT License](LICENSE). The repository includes fictional demonstration assets. Real institutional files belong in the ignored `workspace/` and `output/` directories. Preserve source and usage information for any assets used in a presentation.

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

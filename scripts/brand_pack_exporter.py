"""
人机通用双生态模板包导出器（Brand / Style / Layout 解耦，v2.2）
每次生成 .pptx 模板时，同步产出一份自包含、可直接交给下游写稿 Agent（如 ppt-master）的规范包目录：
- clean_master.pptx : 0 页纯净空母版（完整保留 theme1.xml、11 套真母版、锁死背景图与校徽，下游直接 add_slide 零删页风险）
- assets/           : 已去背紧致裁剪的透明校徽/书法校名/联名徽章 PNG（单目录自包含、拷贝即用）
- brand.json        : 机构视觉身份、标准色板、校训、字体与本地打包资产相对路径
- style.json        : 视觉皮肤、完整 svg_palette 令牌、内容安全区坐标、动效预设
- layouts.json      : 语义版式速查表 (semantic_layout_map) + 全量原生 Slide Layouts 占位符坐标 + SVG 图示库目录
- AGENT_PROMPT.md   : 下游 AI Agent 即拷即用的接入指南（防暗黑隐身字 + 安全区防碰撞 + 完稿动效与 QA 闭环）
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import Any, Dict, List, Optional

from pptx import Presentation
from image_processor import prepare_brand_asset
from pptx.enum.shapes import PP_PLACEHOLDER

from layouts.primitives import FONT_MAIN
from svg_to_pptx import build_svg_palette
from photo_sources import read_photo_sources, store_photo_sources


def _export_clean_master_pptx(src_pptx: Path, dst_pptx: Path) -> Path:
    """
    从完整演示模板安全剥离全部演示幻灯片，产出 0 页纯净空母版 clean_master.pptx：
    - 100% 保留 ppt/theme/theme1.xml 与全部 11 套原生 Slide Layouts（含背景图、校徽、文化底纹与 1-9 级 lstStyle）；
    - 下游 Agent（如 ppt-master / python-pptx 脚本）直接加载本文件 add_slide 即可，彻底免除删页 XML 损坏风险。
    """
    prs = Presentation(str(src_pptx))
    xml_slides = prs.slides._sldIdLst
    for sld_id in list(xml_slides):
        r_id = sld_id.rId
        prs.part.drop_rel(r_id)
        xml_slides.remove(sld_id)
    sources = read_photo_sources(prs)
    if sources is not None:
        retained_slots = {"cover", "section_1", "section_2", "section_3", "ending", "cinematic_1", "cinematic_2"}
        store_photo_sources(prs, [entry for entry in sources if entry["slot"] in retained_slots])
    prs.save(str(dst_pptx))
    return dst_pptx


def export_brand_pack(
    pptx_path: Path,
    config: Dict[str, Any],
    colors: Dict[str, str],
    skin: Any,
    svg_diagrams: List[Path],
    ctx: Optional[Any] = None,
    pack_dir: Optional[Path] = None,
) -> Path:
    """导出自包含、人机通用的 Brand + Style + Layout 模板规范包目录。"""
    target_dir = pack_dir or pptx_path.with_name(f"{pptx_path.stem}_brand_pack")
    assets_out = target_dir / "assets"
    assets_out.mkdir(parents=True, exist_ok=True)

    # 0. 导出 0 页纯净空母版 clean_master.pptx
    clean_master_path = _export_clean_master_pptx(pptx_path, target_dir / "clean_master.pptx")

    # 1. 打包已处理好的透明品牌资产到 assets/（单目录自包含）
    bundled_assets: Dict[str, Optional[str]] = {
        "logo_clean": None,
        "secondary_logo_clean": None,
        "wordmark_clean": None,
        "lockup_clean": None,
    }
    if ctx is not None:
        for attr, key, fname in [
            ("clean_logo", "logo_clean", "logo_clean.png"),
            ("clean_secondary_logo", "secondary_logo_clean", "secondary_logo_clean.png"),
            ("clean_wordmark", "wordmark_clean", "wordmark_clean.png"),
            ("clean_lockup", "lockup_clean", "lockup_clean.png"),
        ]:
            src_p = getattr(ctx, attr, None)
            if src_p and Path(src_p).exists():
                dst_p = assets_out / fname
                shutil.copy2(src_p, dst_p)
                bundled_assets[key] = f"assets/{fname}"

    if ctx is None:
        for source_key, bundled_key in [
            ("logo_path", "logo_clean"), ("secondary_logo_path", "secondary_logo_clean"),
            ("wordmark_path", "wordmark_clean"), ("lockup_path", "lockup_clean"),
        ]:
            source = config.get("assets", {}).get(source_key)
            if source:
                dest = assets_out / f"{bundled_key}.png"
                prepare_brand_asset(source, dest, config.get("assets", {}).get("skip_logo_bg_removal", False))
                bundled_assets[bundled_key] = f"assets/{dest.name}"

    # 2. brand.json
    brand_data = {
        "schema_version": "2.2",
        "org_name": config.get("org_name", ""),
        "org_name_en": config.get("org_name_en", ""),
        "sub_org_name": config.get("sub_org_name", ""),
        "org_type": config.get("org_type", "general"),
        "motto": config.get("motto", ""),
        "scenario": config.get("scenario", "general"),
        "topic": config.get("topic", ""),
        "palette": {
            "primary": colors["primary"],
            "secondary": colors["secondary"],
            "accent": colors["accent"],
            "light_bg": colors.get("bg_light", colors.get("light_bg", "#F8FAFC")),
            "text_dark": colors.get("text_dark", "#0F172A"),
            "color_source": colors.get("source", "resolved"),
        },
        "typography": {
            "primary_font": FONT_MAIN,
            "fallback_fonts": ["Microsoft YaHei", "PingFang SC", "Arial"],
        },
        "bundled_assets": bundled_assets,
        "demo_pptx": "../" + pptx_path.name,
        "clean_master_pptx": clean_master_path.name,
    }
    (target_dir / "brand.json").write_text(json.dumps(brand_data, ensure_ascii=False, indent=2), encoding="utf-8")

    # 3. style.json（含完整 svg_palette 与内容安全区坐标）
    style_name = config.get("style", "academic")
    is_cinematic = style_name == "cinematic"
    motion_cfg = config.get("motion", {"enabled": True, "transition": "morph", "animate_elements": False})
    svg_palette = build_svg_palette(colors, skin)
    content_safe_box = (
        {"left": 0.72, "top": 1.92, "width": 11.89, "height": 4.52}
        if is_cinematic
        else {"left": 0.75, "top": 1.78, "width": 11.83, "height": 4.85}
    )

    reference = config.get("reference_template", {})
    if reference.get("path") and reference.get("mode", "rebrand_inplace") == "rebrand_inplace":
        reference_prs = Presentation(str(clean_master_path))
        width = reference_prs.slide_width / 914400
        height = reference_prs.slide_height / 914400
        content_safe_box = {"left": width * .06, "top": height * .24,
                            "width": width * .88, "height": height * .64}

    style_data = {
        "style": style_name,
        "cinematic_tone": config.get("cinematic_tone", "auto"),
        "is_dark": bool(skin.is_dark),
        "canvas_bg": skin.canvas_bg,
        "panel_bg": skin.surface_bg,
        "line_muted": skin.line_muted,
        "text_primary": skin.text_primary,
        "text_body": skin.text_body,
        "text_muted": skin.text_muted,
        "svg_palette": svg_palette,
        "content_safe_box_in": content_safe_box,
        "visual_rules": {
            "color_ratio": "60-30-10",
            "anti_chromostereopsis": True,
            "wcag_min_contrast": 4.5,
            "zero_duplicate_imagery": "validate_source_manifest",
            "full_bleed_svg_must_use_blank_layout": True,
        },
        "motion": motion_cfg,
    }
    (target_dir / "style.json").write_text(json.dumps(style_data, ensure_ascii=False, indent=2), encoding="utf-8")

    # 4. layouts.json（含语义版式速查表 semantic_layout_map + 占位符精确坐标）
    prs = Presentation(str(clean_master_path))
    layouts_meta: List[Dict[str, Any]] = []
    for master_idx, idx, layout in [
        (mi, li, layout) for mi, master in enumerate(prs.slide_masters)
        for li, layout in enumerate(master.slide_layouts)
    ]:
        phs = []
        for ph in layout.placeholders:
            phs.append(
                {
                    "idx": ph.placeholder_format.idx,
                    "name": ph.name,
                    "left_in": round(ph.left / 914400.0, 2),
                    "top_in": round(ph.top / 914400.0, 2),
                    "width_in": round(ph.width / 914400.0, 2),
                    "height_in": round(ph.height / 914400.0, 2),
                }
            )
        layouts_meta.append({"master_index": master_idx, "layout_index": idx, "name": layout.name, "placeholders": phs})

    # Preserve the simple first-master index API, but discover semantics from actual layouts.
    semantic_map = {key: None for key in (
        "cover", "content", "section", "two_col", "compare", "free", "caption_content", "blank"
    )}
    name_roles = {
        "cover": ("01_封面页", "01_电影海报封面"),
        "content": ("02_标准正文页", "02_电影标准正文页"),
        "section": ("03_章节页_风景A", "03_电影沉浸章节页"),
        "two_col": ("04_双栏正文页", "04_电影双栏正文页"),
        "compare": ("05_对比正文页", "05_电影对比正文页"),
        "free": ("06_自由图文正文页", "06_电影自由正文页"),
        "caption_content": ("08_图文混排正文页", "08_电影图文混排页"),
        "blank": ("11_纯净空白页", "07_电影纯色画布页"),
    }
    for idx, layout in enumerate(prs.slide_layouts):
        for role, names in name_roles.items():
            if layout.name in names:
                semantic_map[role] = idx
        types = [ph.placeholder_format.type for ph in layout.placeholders]
        utility_types = (PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER)
        only_utilities = all(sh.is_placeholder and sh.placeholder_format.type in utility_types for sh in layout.shapes)
        if only_utilities and semantic_map["blank"] is None:
            semantic_map["blank"] = idx
        if PP_PLACEHOLDER.CENTER_TITLE in types and semantic_map["cover"] is None:
            semantic_map["cover"] = idx
        if PP_PLACEHOLDER.TITLE in types and PP_PLACEHOLDER.OBJECT in types and semantic_map["content"] is None:
            semantic_map["content"] = idx
    if semantic_map["free"] is None:
        semantic_map["free"] = semantic_map["blank"]

    layouts_data = {
        "slide_size_in": {
            "width": round(prs.slide_width / 914400.0, 3),
            "height": round(prs.slide_height / 914400.0, 3),
        },
        "clean_master_slides": len(prs.slides),
        "semantic_layout_map": semantic_map,
        "content_safe_box_in": content_safe_box,
        "master_layouts": layouts_meta,
        "svg_diagram_library": [p.name for p in svg_diagrams],
    }
    (target_dir / "layouts.json").write_text(json.dumps(layouts_data, ensure_ascii=False, indent=2), encoding="utf-8")

    # 5. AGENT_PROMPT.md（下游 Agent 零踩坑接入指南）
    layout_lines = "\n".join(
        f"- Master `{m['master_index']}`, layout `{m['layout_index']}` (`{m['name']}`): placeholders={[p['idx'] for p in m['placeholders']]}"
        for m in layouts_meta
    )
    svg_lines = "\n".join(f"- `{p.name}`" for p in svg_diagrams) if svg_diagrams else "- (none)"
    agent_md = f"""# AI Agent Template Pack (v2.2) — {brand_data['org_name']}

This self-contained directory is an AI-ready **Brand / Style / Layout** specification pack for downstream slide-generation agents (e.g., `ppt-master` or custom `python-pptx` agents).

## 1. Always Start From `clean_master.pptx` (0-Slide Clean Master)
- **DO NOT** append slides to `{pptx_path.name}` (which contains sample demo slides).
- **ALWAYS** load `clean_master.pptx` — it has **0 slides** while preserving 100% of `theme1.xml`, all native Slide Layouts, locked brand logos, background imagery, and 1–9 level placeholder styles.

## 2. Semantic Layout Map (`layouts.json`)
- `cover`: Layout `{semantic_map['cover']}`
- `content` (default title + body): Layout `{semantic_map['content']}`
- `section` (chapter divider): Layout `{semantic_map['section']}`
- `two_col`: Layout `{semantic_map['two_col']}`
- `compare`: Layout `{semantic_map['compare']}`
- `free` (header + footer locked, open canvas inside safe box): Layout `{semantic_map['free']}`
- `blank` (pure canvas, NO header/footer): Layout `{semantic_map['blank']}`

Null semantic indices mean unknown; inspect master_layouts and never index with null.
All available layouts (master_index + layout_index):
{layout_lines}

## 3. Content Safe Box & Full-Bleed SVG Rule (Prevent Overlap)
- When placing partial content, charts, or SVG diagrams on `free` / `content` layouts, stay strictly inside:
  `left={content_safe_box['left']}"`, `top={content_safe_box['top']}"`, `width={content_safe_box['width']}"`, `height={content_safe_box['height']}"`.
- **Full-Bleed 16:9 SVG Rule (`ppt-master` integration)**: If your agent renders a full-slide 16:9 SVG (`1280x720` / `13.333"x7.5"`), you **MUST** instantiate it on `blank` (Layout `{semantic_map['blank']}`) so it never collides with the master header/footer.

## 4. Brand Palette & Dark-Mode Anti-Invisible-Text Rule (`brand.json` / `style.json`)
- **Primary / Secondary / Accent**: `{colors['primary']}` / `{colors['secondary']}` / `{colors['accent']}`
- **Canvas / Panel / Line**: `{skin.canvas_bg}` / `{skin.surface_bg}` / `{skin.line_muted}`
- **Text Primary / Body / Muted**: `{skin.text_primary}` / `{skin.text_body}` / `{skin.text_muted}`
- **Font**: `{FONT_MAIN}`
- **Dark-Mode Guard (`is_dark={style_data['is_dark']}`)**: Whenever adding custom `add_textbox()` shapes (outside native placeholders), ALWAYS set explicit `font.color.rgb` from `style.json` (`text_primary` / `text_body`) and `font.name = "{FONT_MAIN}"` to avoid invisible black text on dark backgrounds.
- **Bundled Transparent Assets**: `{bundled_assets}`

## 5. Consulting SVG Diagram Prototypes (`templates/svg_diagrams/`)
Use `scripts/svg_to_pptx.py` with `style.json["svg_palette"]` to compile any of these into native editable shapes:
{svg_lines}

## 6. Post-Generation Motion & QA Gate (Mandatory)
After generating all content slides into your output `.pptx`:
1. Re-apply consistent slide transitions via `scripts/pptx_motion.py` (`apply_deck_motion(prs, style["motion"])`).
2. Run `python scripts/qa_checker.py --pptx <your_final_deck.pptx>` to check estimated text contrast, text-box collisions, animation targets and known XML structure errors. Follow with a real render and visual review.
"""
    (target_dir / "AGENT_PROMPT.md").write_text(agent_md, encoding="utf-8")
    return target_dir

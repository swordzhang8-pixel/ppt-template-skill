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

from layouts.primitives import FONT_MAIN
from svg_to_pptx import build_svg_palette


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
        "demo_pptx": pptx_path.name,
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
            "zero_duplicate_imagery": True,
            "full_bleed_svg_must_use_blank_layout": True,
        },
        "motion": motion_cfg,
    }
    (target_dir / "style.json").write_text(json.dumps(style_data, ensure_ascii=False, indent=2), encoding="utf-8")

    # 4. layouts.json（含语义版式速查表 semantic_layout_map + 占位符精确坐标）
    prs = Presentation(str(clean_master_path))
    layouts_meta: List[Dict[str, Any]] = []
    for idx, layout in enumerate(prs.slide_layouts):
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
        layouts_meta.append({"layout_index": idx, "name": layout.name, "placeholders": phs})

    semantic_map = {
        "cover": 0,
        "content": 1,
        "section": 2,
        "two_col": 3,
        "compare": 4,
        "free": 5,
        "caption_content": 7,
        "blank": 6 if is_cinematic else 10,
    }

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
        f"- Layout `{m['layout_index']}` (`{m['name']}`): placeholders={[p['idx'] for p in m['placeholders']]}"
        for m in layouts_meta
    )
    svg_lines = "\n".join(f"- `{p.name}`" for p in svg_diagrams) if svg_diagrams else "- (none)"
    agent_md = f"""# AI Agent Template Pack (v2.2) — {brand_data['org_name']}

This self-contained directory is an AI-ready **Brand / Style / Layout** specification pack for downstream slide-generation agents (e.g., `ppt-master` or custom `python-pptx` agents).

## 1. Always Start From `clean_master.pptx` (0-Slide Clean Master)
- **DO NOT** append slides to `{pptx_path.name}` (which contains sample demo slides).
- **ALWAYS** load `clean_master.pptx` — it has **0 slides** while preserving 100% of `theme1.xml`, all 11 native Slide Layouts, locked brand logos, background imagery, and 1–9 level placeholder styles.

## 2. Semantic Layout Map (`layouts.json`)
- `cover`: Layout `{semantic_map['cover']}`
- `content` (default title + body): Layout `{semantic_map['content']}`
- `section` (chapter divider): Layout `{semantic_map['section']}`
- `two_col`: Layout `{semantic_map['two_col']}`
- `compare`: Layout `{semantic_map['compare']}`
- `free` (header + footer locked, open canvas inside safe box): Layout `{semantic_map['free']}`
- `blank` (pure canvas, NO header/footer): Layout `{semantic_map['blank']}`

All available layouts:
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
2. Run `python scripts/qa_checker.py --pptx <your_final_deck.pptx>` to verify WCAG contrast, zero text collisions, and strict OpenXML integrity.
"""
    (target_dir / "AGENT_PROMPT.md").write_text(agent_md, encoding="utf-8")
    return target_dir

"""
人机通用双生态模板包导出器（Brand / Style / Layout 解耦，v2.0）
每次生成 .pptx 模板时，同步产出一份符合 Brand + Style + Layout 规范的 AI 可读模板包目录：
- brand.json      : 机构视觉身份、标准色板、校训、字体与品牌资产清单
- style.json      : 视觉皮肤、色彩比例规则、排版规范与动效预设
- layouts.json    : 从 .pptx 提取的全部原生 Slide Layouts 元数据（含占位符精确坐标）+ SVG 图示库目录
- AGENT_PROMPT.md : 供其他 AI Agent（如 ppt-master / 写稿 Agent）直接调用的规范说明书
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, List

from pptx import Presentation

from layouts.primitives import FONT_MAIN


def export_brand_pack(
    pptx_path: Path,
    config: Dict[str, Any],
    colors: Dict[str, str],
    skin: Any,
    svg_diagrams: List[Path],
    pack_dir: Path | None = None,
) -> Path:
    """导出人机通用的 Brand + Style + Layout 模板规范包目录。"""
    target_dir = pack_dir or pptx_path.with_name(f"{pptx_path.stem}_brand_pack")
    target_dir.mkdir(parents=True, exist_ok=True)

    # 1. brand.json
    brand_data = {
        "schema_version": "2.0",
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
            "light_bg": colors.get("light_bg", "#F8FAFC"),
            "text_dark": colors.get("text_dark", "#0F172A"),
            "color_source": colors.get("source", "resolved"),
        },
        "typography": {
            "primary_font": FONT_MAIN,
            "fallback_fonts": ["Microsoft YaHei", "PingFang SC", "Arial"],
        },
        "template_pptx": pptx_path.name,
    }
    (target_dir / "brand.json").write_text(json.dumps(brand_data, ensure_ascii=False, indent=2), encoding="utf-8")

    # 2. style.json
    motion_cfg = config.get("motion", {"enabled": True, "transition": "morph", "animate_elements": False})
    style_data = {
        "style": config.get("style", "academic"),
        "cinematic_tone": config.get("cinematic_tone", "auto"),
        "is_dark": bool(skin.is_dark),
        "canvas_bg": skin.canvas_bg,
        "panel_bg": skin.surface_bg,
        "line_muted": skin.line_muted,
        "text_primary": skin.text_primary,
        "text_body": skin.text_body,
        "text_muted": skin.text_muted,
        "visual_rules": {
            "color_ratio": "60-30-10",
            "anti_chromostereopsis": True,
            "wcag_min_contrast": 4.5,
            "zero_duplicate_imagery": True,
        },
        "motion": motion_cfg,
    }
    (target_dir / "style.json").write_text(json.dumps(style_data, ensure_ascii=False, indent=2), encoding="utf-8")

    # 3. layouts.json（从真实生成的 .pptx 提取全部原生母版与占位符坐标）
    prs = Presentation(str(pptx_path))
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

    layouts_data = {
        "slide_size_in": {
            "width": round(prs.slide_width / 914400.0, 3),
            "height": round(prs.slide_height / 914400.0, 3),
        },
        "total_demo_slides": len(prs.slides),
        "master_layouts": layouts_meta,
        "svg_diagram_library": [p.name for p in svg_diagrams],
    }
    (target_dir / "layouts.json").write_text(json.dumps(layouts_data, ensure_ascii=False, indent=2), encoding="utf-8")

    # 4. AGENT_PROMPT.md（供任意写稿 AI Agent 直接加载调用）
    layout_lines = "\n".join(f"- Layout `{m['layout_index']}`: `{m['name']}` ({len(m['placeholders'])} placeholders)" for m in layouts_meta)
    svg_lines = "\n".join(f"- `{p.name}`" for p in svg_diagrams) if svg_diagrams else "- (none)"
    agent_md = f"""# AI Agent Template Pack — {brand_data['org_name']}

This directory is an AI-ready **Brand / Style / Layout** specification pack paired with `{pptx_path.name}`.

## 1. Brand Identity (`brand.json`)
- **Organization**: {brand_data['org_name']} ({brand_data['org_name_en']})
- **Primary / Secondary / Accent**: `{colors['primary']}` / `{colors['secondary']}` / `{colors['accent']}`
- **Typography**: `{FONT_MAIN}`
- **Style**: `{style_data['style']}` (dark={style_data['is_dark']}, tone=`{style_data['cinematic_tone']}`)

## 2. Native Slide Layouts (`layouts.json`)
When generating new slides programmatically with `python-pptx`, load `{pptx_path.name}` as base and instantiate slides from these native layouts:
{layout_lines}

## 3. Consulting SVG Diagram Prototypes (`templates/svg_diagrams/`)
Use `scripts/svg_to_pptx.py` to compile any tokenized SVG diagram into editable native shapes using this pack's palette:
{svg_lines}

## 4. Mandatory Quality Rules
1. Follow 60-30-10 color balance; never combine clashing high-chroma pairs.
2. Keep text contrast >= 4.5:1 against its actual background.
3. Run `scripts/qa_checker.py` (including collision & OpenXML checks) before delivery.
"""
    (target_dir / "AGENT_PROMPT.md").write_text(agent_md, encoding="utf-8")
    return target_dir

"""
PPT 母版渲染核心引擎（分组 B）
参考借鉴：
- KeMezz/brand-pptx 的 theme.json + 安全 OOXML 编辑工作流
- topbat/ai-ppt-generator 的页眉/页脚与 Logo 保护区理念

功能：
1. 读取并按 JSON Schema 校验 theme_config.json
2. 串联 color_engine（3级配色决策）与 image_processor（16:9裁切+主色渐变蒙版+校徽徽章化）
3. 生成包含 8 种标准机构汇报版式的可编辑 .pptx 模板：
   (1) 封面页 (2) 目录页 (3) 章节过渡页 (4) 标准正文页
   (5) 双栏对比页 (6) KPI/数据页 (7) 重点强调页 (8) 致谢封底页
4. 直接修改底层 OOXML (ppt/theme/theme1.xml)，将专属色板写入 PowerPoint 原生主题色，
   确保用户后续新增图表、形状时自动继承该单位配色。
"""

from __future__ import annotations

import argparse
import json
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, Optional

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from color_engine import derive_palette, hex_to_rgb, resolve_colors
from image_processor import prepare_background, wrap_logo_with_badge

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SCHEMA_PATH = PROJECT_ROOT / "schemas" / "theme_config.schema.json"
SKELETON_DIR = PROJECT_ROOT / "assets" / "skeletons"

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
FONT_MAIN = "Noto Sans SC"


def _rgb(hex_color: str) -> RGBColor:
    return RGBColor(*hex_to_rgb(hex_color))


def _hex_clean(hex_color: str) -> str:
    return hex_color.lstrip("#").upper()


def load_config(config_path: Path) -> Dict[str, Any]:
    with config_path.open("r", encoding="utf-8") as f:
        config = json.load(f)

    try:
        import jsonschema  # type: ignore

        with SCHEMA_PATH.open("r", encoding="utf-8") as sf:
            schema = json.load(sf)
        jsonschema.validate(instance=config, schema=schema)
    except ImportError:
        print("[WARN] jsonschema 未安装，跳过 Schema 校验。")

    return config


def patch_theme_xml(pptx_path: Path, colors: Dict[str, str], theme_name: str = "OrgTheme") -> None:
    """
    底层 OOXML 主题注入：
    修改 ppt/theme/theme1.xml 中的 a:clrScheme（dk1/lt1/dk2/lt2/accent1~6）
    与 a:fontScheme（东亚开源字体 Noto Sans SC），重新打包为合法 .pptx。
    """
    primary = _hex_clean(colors["primary"])
    secondary = _hex_clean(colors["secondary"])
    accent = _hex_clean(colors["accent"])
    bg_light = _hex_clean(colors["bg_light"])
    text_dark = _hex_clean(colors["text_dark"])

    # 为图表序列构造 6 个协调的 accent 色
    color_map = {
        "dk1": text_dark,
        "lt1": "FFFFFF",
        "dk2": primary,
        "lt2": bg_light,
        "accent1": primary,
        "accent2": secondary,
        "accent3": accent,
        "accent4": "4A6FA5",
        "accent5": "6B8E9B",
        "accent6": "94A3B8",
    }

    tmp_zip = pptx_path.with_suffix(".tmp.pptx")
    with zipfile.ZipFile(pptx_path, "r") as zin, zipfile.ZipFile(tmp_zip, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                root = etree.fromstring(data)
                clr_scheme = root.find(f".//{{{NS_A}}}clrScheme")
                if clr_scheme is not None:
                    clr_scheme.set("name", theme_name)
                    for tag_name, hex_val in color_map.items():
                        node = clr_scheme.find(f"{{{NS_A}}}{tag_name}")
                        if node is not None:
                            for child in list(node):
                                node.remove(child)
                            srgb = etree.SubElement(node, f"{{{NS_A}}}srgbClr")
                            srgb.set("val", hex_val)

                # 统一设置开源字体 Noto Sans SC
                for font_group in ("majorFont", "minorFont"):
                    fg = root.find(f".//{{{NS_A}}}{font_group}")
                    if fg is not None:
                        ea = fg.find(f"{{{NS_A}}}ea")
                        if ea is not None:
                            ea.set("typeface", FONT_MAIN)

                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)

    shutil.move(str(tmp_zip), str(pptx_path))


def _set_solid_bg(slide: Any, hex_color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(hex_color)


def _add_full_bg_image(slide: Any, prs: Presentation, img_path: Path) -> None:
    slide.shapes.add_picture(str(img_path), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)


def _add_rect(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_hex: str,
    rounded: bool = False,
    border_hex: Optional[str] = None,
) -> Any:
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(fill_hex)
    if border_hex:
        shape.line.color.rgb = _rgb(border_hex)
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def _add_textbox(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_size: int = 18,
    color_hex: str = "#162032",
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    p.font.name = FONT_MAIN
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = _rgb(color_hex)
    return tb


def _add_header_footer(
    slide: Any,
    org_name: str,
    title: str,
    page_num: int,
    colors: Dict[str, str],
    logo_img: Optional[Path],
) -> None:
    """统一的内页页眉 + 页脚保护区（借鉴 ai-ppt-generator 保护区规范）。"""
    _set_solid_bg(slide, colors["bg_light"])
    # 顶部主题细色带
    _add_rect(slide, 0, 0, 13.333, 0.10, colors["primary"])
    # 标题区
    _add_rect(slide, 0.65, 0.45, 0.10, 0.48, colors["accent"])
    _add_textbox(slide, 0.88, 0.42, 9.2, 0.55, title, font_size=26, color_hex=colors["primary"], bold=True)

    # 右上角校徽保护区
    if logo_img and logo_img.exists():
        slide.shapes.add_picture(str(logo_img), Inches(12.05), Inches(0.28), height=Inches(0.68))

    # 顶部分隔线
    _add_rect(slide, 0.65, 1.12, 12.03, 0.02, "#D8E0EA")

    # 底部页脚保护区
    _add_rect(slide, 0.65, 6.95, 12.03, 0.015, "#D8E0EA")
    _add_textbox(slide, 0.65, 7.03, 8.0, 0.32, f"{org_name}  |  专属汇报演示模板", font_size=11, color_hex="#64748B")
    _add_textbox(
        slide, 11.4, 7.03, 1.28, 0.32, f"{page_num:02d}", font_size=11, color_hex=colors["primary"], bold=True, align=PP_ALIGN.RIGHT
    )


def _generate_8_layout_deck(
    config: Dict[str, Any],
    colors: Dict[str, str],
    logo_img: Optional[Path],
    cover_bg_img: Optional[Path],
    section_bg_img: Optional[Path],
    output_path: Path,
) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    org_name = config["org_name"]
    org_name_en = config.get("org_name_en", "ORGANIZATION PRESENTATION TEMPLATE")

    # ==========================================================
    # 1. 封面页 (Cover)
    # ==========================================================
    s1 = prs.slides.add_slide(blank_layout)
    if cover_bg_img and cover_bg_img.exists():
        _add_full_bg_image(s1, prs, cover_bg_img)
    else:
        _set_solid_bg(s1, colors["primary"])
        _add_rect(s1, 9.6, 0, 3.733, 7.5, colors["secondary"])

    # 左侧强调竖条
    _add_rect(s1, 0.85, 2.25, 0.12, 2.45, colors["accent"])

    if logo_img and logo_img.exists():
        s1.shapes.add_picture(str(logo_img), Inches(0.85), Inches(0.65), height=Inches(1.05))
        _add_textbox(s1, 2.08, 0.88, 7.5, 0.6, org_name, font_size=22, color_hex="#FFFFFF", bold=True)
    else:
        _add_textbox(s1, 0.85, 0.85, 8.5, 0.6, org_name, font_size=24, color_hex="#FFFFFF", bold=True)

    _add_textbox(s1, 1.18, 2.25, 9.2, 1.1, "请输入演示文稿主标题", font_size=44, color_hex="#FFFFFF", bold=True)
    _add_textbox(s1, 1.18, 3.45, 8.5, 0.65, org_name_en, font_size=18, color_hex="#E2E8F0")
    _add_textbox(s1, 1.18, 4.20, 8.5, 0.55, "汇报人：XXX   |   部门/学院：XXX   |   2026年12月", font_size=15, color_hex="#CBD5E1")

    # ==========================================================
    # 2. 目录页 (TOC / Agenda)
    # ==========================================================
    s2 = prs.slides.add_slide(blank_layout)
    _set_solid_bg(s2, colors["bg_light"])
    _add_rect(s2, 0, 0, 4.2, 7.5, colors["primary"])
    _add_rect(s2, 4.2, 0, 0.12, 7.5, colors["accent"])

    if logo_img and logo_img.exists():
        s2.shapes.add_picture(str(logo_img), Inches(0.65), Inches(0.65), height=Inches(0.85))
    _add_textbox(s2, 0.65, 2.7, 3.1, 0.8, "CONTENTS", font_size=34, color_hex="#FFFFFF", bold=True)
    _add_textbox(s2, 0.65, 3.55, 3.1, 0.6, "汇报目录", font_size=22, color_hex="#E2E8F0")

    toc_items = [
        ("01", "项目背景与研究意义", "Background & Motivation"),
        ("02", "核心方案与技术架构", "Methodology & Architecture"),
        ("03", "阶段成果与数据分析", "Results & Data Analysis"),
        ("04", "总结展望与工作计划", "Conclusion & Future Work"),
    ]
    for idx, (num, cn, en) in enumerate(toc_items):
        y = 1.25 + idx * 1.38
        _add_rect(s2, 4.95, y, 7.5, 1.08, "#FFFFFF", rounded=True, border_hex="#E2E8F0")
        _add_rect(s2, 5.15, y + 0.19, 0.72, 0.70, colors["accent"] if idx == 0 else colors["primary"], rounded=True)
        _add_textbox(s2, 5.15, y + 0.27, 0.72, 0.55, num, font_size=20, color_hex="#FFFFFF", bold=True, align=PP_ALIGN.CENTER)
        _add_textbox(s2, 6.10, y + 0.16, 6.0, 0.45, cn, font_size=20, color_hex=colors["text_dark"], bold=True)
        _add_textbox(s2, 6.10, y + 0.62, 6.0, 0.35, en, font_size=12, color_hex="#64748B")

    # ==========================================================
    # 3. 章节过渡页 (Section Divider)
    # ==========================================================
    s3 = prs.slides.add_slide(blank_layout)
    bg_sec = section_bg_img or cover_bg_img
    if bg_sec and bg_sec.exists():
        _add_full_bg_image(s3, prs, bg_sec)
    else:
        _set_solid_bg(s3, colors["primary"])

    _add_textbox(s3, 0.95, 1.7, 3.2, 1.8, "01", font_size=96, color_hex=colors["accent"], bold=True)
    _add_rect(s3, 1.05, 3.65, 1.6, 0.08, colors["accent"])
    _add_textbox(s3, 1.05, 3.95, 9.8, 0.9, "第一章：项目背景与核心目标", font_size=38, color_hex="#FFFFFF", bold=True)
    _add_textbox(s3, 1.05, 4.95, 9.2, 0.6, "PART 01  |  BACKGROUND & OBJECTIVES", font_size=16, color_hex="#E2E8F0")

    # ==========================================================
    # 4. 标准正文页 (Content - Single Column)
    # ==========================================================
    s4 = prs.slides.add_slide(blank_layout)
    _add_header_footer(s4, org_name, "标准正文页：核心观点阐述", 4, colors, logo_img)
    _add_rect(s4, 0.65, 1.45, 12.03, 5.20, "#FFFFFF", rounded=True, border_hex="#E2E8F0")
    _add_textbox(
        s4,
        1.05,
        1.80,
        11.2,
        4.5,
        "• 核心要点一：在此输入简洁有力的主题论点，建议单页文字精炼，突出关键结论。\n\n"
        "• 核心要点二：所有色彩已写入底层 theme1.xml，新建形状或图表将自动继承本单位主题色。\n\n"
        "• 核心要点三：页眉校徽与页脚留有固定保护区，排版时无需担心元素遮挡。",
        font_size=20,
        color_hex=colors["text_dark"],
    )

    # ==========================================================
    # 5. 双栏对比 / 图文混排页 (Two-Column)
    # ==========================================================
    s5 = prs.slides.add_slide(blank_layout)
    _add_header_footer(s5, org_name, "双栏对比 / 图文混排页", 5, colors, logo_img)
    # 左栏
    _add_rect(s5, 0.65, 1.45, 5.8, 5.20, "#FFFFFF", rounded=True, border_hex="#E2E8F0")
    _add_rect(s5, 0.65, 1.45, 5.8, 0.62, colors["primary"])
    _add_textbox(s5, 0.90, 1.56, 5.3, 0.42, "左侧方案 / 现状分析", font_size=18, color_hex="#FFFFFF", bold=True)
    _add_textbox(
        s5, 0.90, 2.30, 5.3, 4.1, "• 关键特征 1：可放文字说明或要点列表\n\n• 关键特征 2：结构清晰，左右对称\n\n• 关键特征 3：适合优劣对比与方案论证",
        font_size=17,
        color_hex=colors["text_dark"],
    )
    # 右栏
    _add_rect(s5, 6.88, 1.45, 5.8, 5.20, "#FFFFFF", rounded=True, border_hex="#E2E8F0")
    _add_rect(s5, 6.88, 1.45, 5.8, 0.62, colors["secondary"])
    _add_textbox(s5, 7.13, 1.56, 5.3, 0.42, "右侧方案 / 图表配图区", font_size=18, color_hex="#FFFFFF", bold=True)
    _add_rect(s5, 7.25, 2.40, 5.05, 3.85, colors["bg_light"], rounded=True, border_hex="#CBD5E1")
    _add_textbox(
        s5, 7.25, 4.05, 5.05, 0.6, "【在此插入实验截图 / 架构图 / 实景照片】", font_size=15, color_hex="#64748B", align=PP_ALIGN.CENTER
    )

    # ==========================================================
    # 6. 数据 / 关键指标页 (KPI & Chart)
    # ==========================================================
    s6 = prs.slides.add_slide(blank_layout)
    _add_header_footer(s6, org_name, "关键指标与数据展示页", 6, colors, logo_img)
    kpis = [
        ("98.6%", "核心指标达成率", colors["primary"]),
        ("3.2x", "效率提升倍数", colors["secondary"]),
        ("120+", "覆盖业务/教学场景", colors["accent"]),
    ]
    for i, (val, label, bar_color) in enumerate(kpis):
        x = 0.65 + i * 4.14
        _add_rect(s6, x, 1.45, 3.75, 1.85, "#FFFFFF", rounded=True, border_hex="#E2E8F0")
        _add_rect(s6, x, 1.45, 3.75, 0.12, bar_color)
        _add_textbox(s6, x + 0.25, 1.78, 3.25, 0.80, val, font_size=38, color_hex=bar_color, bold=True)
        _add_textbox(s6, x + 0.25, 2.65, 3.25, 0.45, label, font_size=15, color_hex="#475569")

    _add_rect(s6, 0.65, 3.60, 12.03, 3.05, "#FFFFFF", rounded=True, border_hex="#E2E8F0")
    _add_textbox(
        s6,
        0.65,
        4.85,
        12.03,
        0.6,
        "【图表占位区：在 PowerPoint 中点击「插入 -> 图表」，将自动应用本单位专属主题色】",
        font_size=16,
        color_hex="#64748B",
        align=PP_ALIGN.CENTER,
    )

    # ==========================================================
    # 7. 重点强调 / 金句页 (Key Takeaway)
    # ==========================================================
    s7 = prs.slides.add_slide(blank_layout)
    _set_solid_bg(s7, colors["primary"])
    _add_rect(s7, 5.9, 1.75, 1.53, 0.08, colors["accent"])
    _add_textbox(
        s7,
        1.4,
        2.35,
        10.53,
        2.4,
        "“在此放置整场汇报最核心的一句话结论、\n愿景宣言或关键洞察。”",
        font_size=36,
        color_hex="#FFFFFF",
        bold=True,
        align=PP_ALIGN.CENTER,
    )
    _add_textbox(
        s7, 1.4, 5.15, 10.53, 0.55, f"— {org_name}", font_size=18, color_hex=colors["accent"], align=PP_ALIGN.CENTER
    )

    # ==========================================================
    # 8. 致谢封底页 (Ending)
    # ==========================================================
    s8 = prs.slides.add_slide(blank_layout)
    if cover_bg_img and cover_bg_img.exists():
        _add_full_bg_image(s8, prs, cover_bg_img)
    else:
        _set_solid_bg(s8, colors["primary"])

    if logo_img and logo_img.exists():
        s8.shapes.add_picture(str(logo_img), Inches(6.05), Inches(1.45), height=Inches(1.20))

    _add_textbox(s8, 1.5, 3.05, 10.33, 1.0, "THANK YOU", font_size=54, color_hex="#FFFFFF", bold=True, align=PP_ALIGN.CENTER)
    _add_textbox(s8, 1.5, 4.15, 10.33, 0.65, "感谢聆听 · 敬请各位专家批评指正", font_size=24, color_hex="#E2E8F0", align=PP_ALIGN.CENTER)
    _add_rect(s8, 5.4, 5.05, 2.53, 0.06, colors["accent"])
    _add_textbox(
        s8, 1.5, 5.35, 10.33, 0.55, f"{org_name}  |  {org_name_en}", font_size=14, color_hex="#CBD5E1", align=PP_ALIGN.CENTER
    )

    prs.save(str(output_path))


def build_template(config: Dict[str, Any]) -> Path:
    output_path = Path(config["output_path"])
    if not output_path.is_absolute():
        output_path = PROJECT_ROOT / output_path
    output_path.parent.mkdir(parents=True, exist_ok=True)

    assets = config.get("assets", {}) or {}
    logo_raw = assets.get("logo_path")
    cover_bg_raw = assets.get("cover_bg_path")
    section_bg_raw = assets.get("section_bg_path")
    opacity = float(assets.get("bg_overlay_opacity", 0.58))
    use_badge = bool(assets.get("logo_badge", True))

    # 色彩解析：支持显式 colors 或自动通过 color_engine 推导
    colors = config.get("colors")
    if not colors or colors.get("source") == "auto":
        colors = resolve_colors(
            org_type=config.get("org_type", "general"),
            logo_path=logo_raw,
        )
    else:
        # 补齐潜在缺失字段
        colors = {**derive_palette(colors["primary"], source=colors.get("source", "user_custom")), **colors}

    with tempfile.TemporaryDirectory(prefix="ppt_tpl_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        logo_ready: Optional[Path] = None
        cover_bg_ready: Optional[Path] = None
        section_bg_ready: Optional[Path] = None

        if logo_raw and Path(logo_raw).exists():
            logo_ready = wrap_logo_with_badge(logo_raw, tmp_path / "logo_ready.png", force_badge=use_badge)

        if cover_bg_raw and Path(cover_bg_raw).exists():
            cover_bg_ready = prepare_background(cover_bg_raw, tmp_path, colors["primary"], opacity=opacity, tag="cover")

        if section_bg_raw and Path(section_bg_raw).exists():
            section_bg_ready = prepare_background(
                section_bg_raw, tmp_path, colors["primary"], opacity=min(0.85, opacity + 0.08), tag="section"
            )

        style = config.get("style", "academic")
        skeleton_path = SKELETON_DIR / f"{style}.pptx"

        if skeleton_path.exists():
            shutil.copy2(skeleton_path, output_path)
            patch_theme_xml(output_path, colors, theme_name=config["org_name"])
            print(f"[OK] 已基于手工骨架 {skeleton_path.name} 注入主题色并生成模板：{output_path}")
        else:
            _generate_8_layout_deck(config, colors, logo_ready, cover_bg_ready, section_bg_ready, output_path)
            patch_theme_xml(output_path, colors, theme_name=config["org_name"])
            print(f"[OK] 已生成 8 版式专属 PPT 模板并写入 theme1.xml：{output_path}")

    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Build organization-branded PPTX template.")
    parser.add_argument("--config", required=True, help="Path to theme_config.json")
    args = parser.parse_args()

    config = load_config(Path(args.config))
    build_template(config)


if __name__ == "__main__":
    main()

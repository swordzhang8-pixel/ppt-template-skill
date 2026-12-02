"""
PPT 母版渲染核心引擎（分组 B - v0.4 16 页全功能模块化架构）
负责：
1. 校验 theme_config.json
2. 串联 color_engine（3级配色）与 image_processor（校徽/书法校名无框去背紧致裁剪 + 杂志级建筑羽化）
3. 调度 scripts/layouts/ 下 4 大板块生成完整 16 页标准机构模板：
   - 板块一（引导与过渡）：01 封面 / 02 目录 / 03 章节页
   - 板块二（常规正文）：04 三栏并列 / 05 四宫格 / 06 左文右图画廊 / 07 团队人物
   - 板块三（逻辑图示库）：08 SWOT四象限 / 09 箭头流程图 / 10 时间轴 / 11 金字塔层级 / 12 中心发散 / 13 专业三线表
   - 板块四（数据与收尾）：14 KPI+原生柱状图 / 15 金句总结 / 16 致谢封底
4. 底层 OOXML 主题注入：将专属色板与开源字体 Noto Sans SC 写入 ppt/theme/theme1.xml
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, Optional

from lxml import etree
from pptx import Presentation
from pptx.util import Inches

SCRIPTS_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPTS_DIR.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from brand_pack_exporter import export_brand_pack
from run_metrics import RunMetrics, write_json_atomic
from photo_sources import store_photo_sources, source_identity
from color_engine import are_hues_harmonious, derive_palette, extract_logo_primary_color, resolve_colors, resolve_topic_color
from image_processor import (
    add_subtle_darkmode_backing,
    clean_and_trim_logo,
    crop_to_aspect,
    generate_motif_overlay,
    is_monochrome_logo,
    make_editorial_cover_bg,
    make_logo_watermark,
    make_section_bg,
    prepare_brand_asset,
    recolor_transparent_png,
)
from layouts.cinematic_deck import build_cinematic_deck
from layouts.content_slides import (
    build_image_gallery_slide,
    build_team_profile_slide,
    build_three_pillars_slide,
    build_two_by_two_grid_slide,
)
from layouts.diagram_slides import (
    build_executive_table_slide,
    build_hub_spoke_slide,
    build_kpi_chart_slide,
    build_process_flow_slide,
    build_pyramid_hierarchy_slide,
    build_swot_matrix_slide,
    build_timeline_slide,
)
from layouts.master_layouts import IDX_CONTENT_FREE, setup_master_layouts
from layouts.opening_closing import (
    build_cover_slide,
    build_ending_slide,
    build_quote_slide,
    build_section_slide,
    build_toc_slide,
)
from layouts.primitives import FONT_MAIN, RenderContext, add_editorial_frame
from layouts.scenarios import get_scenario
from layouts.skins import get_skin
from pptx_motion import apply_deck_motion
from svg_to_pptx import build_svg_palette, list_svg_diagram_templates, parse_svg_metadata, render_svg_to_slide
from template_rebrander import analyze_reference_template, rebrand_reference_pptx
from thumbnail_wall import generate_thumbnail_wall

SCHEMA_PATH = PROJECT_ROOT / "schemas" / "theme_config.schema.json"
SKELETON_DIR = PROJECT_ROOT / "assets" / "skeletons"
SVG_DIAGRAM_DIR = PROJECT_ROOT / "templates" / "svg_diagrams"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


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

    def resolve_input(value):
        if not value or Path(value).is_absolute():
            return value
        local = config_path.resolve().parent / value
        return str(local if local.exists() else PROJECT_ROOT / value)

    assets = config.get("assets") or {}
    for key, value in list(assets.items()):
        if key.endswith("_path"):
            assets[key] = resolve_input(value)
        elif key == "landmark_paths":
            assets[key] = [resolve_input(item) for item in value]
    if config.get("reference_template"):
        config["reference_template"]["path"] = resolve_input(config["reference_template"].get("path"))
    return config


def patch_theme_xml(pptx_path: Path, colors: Dict[str, str], theme_name: str = "OrgTheme") -> None:
    """将机构专属色板与开源字体 Noto Sans SC 注入底层 ppt/theme/theme1.xml。"""
    primary = _hex_clean(colors["primary"])
    secondary = _hex_clean(colors["secondary"])
    accent = _hex_clean(colors["accent"])
    bg_light = _hex_clean(colors["bg_light"])
    text_dark = _hex_clean(colors["text_dark"])

    color_map = {
        "dk1": text_dark,
        "lt1": "FFFFFF",
        "dk2": primary,
        "lt2": bg_light,
        "accent1": primary,
        "accent2": secondary,
        "accent3": accent,
        "accent4": "4A6FA5",
        "accent5": "64748B",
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

                for font_group in ("majorFont", "minorFont"):
                    fg = root.find(f".//{{{NS_A}}}{font_group}")
                    if fg is not None:
                        ea = fg.find(f"{{{NS_A}}}ea")
                        if ea is not None:
                            ea.set("typeface", FONT_MAIN)

                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)

    shutil.move(str(tmp_zip), str(pptx_path))


def _generate_standard_deck(
    ctx: RenderContext,
    output_path: Path,
    include_svg_diagrams: bool = True,
    motion_cfg: Optional[Dict[str, Any]] = None,
) -> int:
    setup_master_layouts(ctx)
    sc = ctx.active_scenario

    # 板块一：引导与第一章过渡 (1-3)
    build_cover_slide(ctx)
    build_toc_slide(ctx)
    build_section_slide(
        ctx,
        part_num="01",
        title=sc.sec1_title,
        subtitle=sc.sec1_subtitle,
        bg_index=0,
    )

    # 板块二：常规正文排版 (4-7)
    build_three_pillars_slide(ctx)
    build_two_by_two_grid_slide(ctx)
    build_image_gallery_slide(ctx)
    build_team_profile_slide(ctx)

    # 第二章独立风景过渡页 (8)
    build_section_slide(
        ctx,
        part_num="02",
        title=sc.sec2_title,
        subtitle=sc.sec2_subtitle,
        bg_index=1,
    )

    # 板块三：核心逻辑图示库 (9-14)
    build_swot_matrix_slide(ctx, page_num=9)
    build_process_flow_slide(ctx, page_num=10)
    build_timeline_slide(ctx, page_num=11)
    build_pyramid_hierarchy_slide(ctx, page_num=12)
    build_hub_spoke_slide(ctx, page_num=13)
    build_executive_table_slide(ctx, page_num=14)

    # 板块三扩展：咨询级 SVG 矢量图示原型库（漏斗/甘特/系统架构/鱼骨/路线图/四维环图 -> 100% 原生可编辑形状）
    next_page = 15
    if include_svg_diagrams:
        svg_files = list_svg_diagram_templates(SVG_DIAGRAM_DIR)
        svg_pal = build_svg_palette(ctx.colors, ctx.active_skin)
        free_layout = ctx.prs.slide_layouts[IDX_CONTENT_FREE]
        for svg_path in svg_files:
            title_t, desc_t = parse_svg_metadata(svg_path)
            s_svg = ctx.prs.slides.add_slide(free_layout)
            add_editorial_frame(s_svg, ctx, "CONSULTING DIAGRAM", title_t, desc_t, page_num=next_page)
            render_svg_to_slide(s_svg, svg_path, svg_pal, left=0.75, top=1.78, width=11.83, height=4.85)
            next_page += 1

    # 板块四：数据可视化与收尾
    build_kpi_chart_slide(ctx, page_num=next_page)
    build_quote_slide(ctx)
    build_ending_slide(ctx)

    apply_deck_motion(ctx.prs, motion_cfg or {"enabled": True, "transition": "morph", "animate_elements": False})
    ctx.prs.save(str(output_path))
    return len(ctx.prs.slides)


def build_template(config: Dict[str, Any], metrics: Optional[RunMetrics] = None) -> Path:
    metrics = metrics or RunMetrics()
    metrics.counters["generation_attempts"] = metrics.counters.get("generation_attempts", 0) + 1
    output_path = Path(config["output_path"])
    if not output_path.is_absolute():
        output_path = PROJECT_ROOT / output_path
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with metrics.stage("asset_validation"):
        assets = config.get("assets", {}) or {}
        for key, value in assets.items():
            if key.endswith("_path") and value and not Path(value).is_file():
                raise FileNotFoundError(f"Missing asset {key}: {value}")
        for value in assets.get("landmark_paths", []):
            if not Path(value).is_file():
                raise FileNotFoundError(f"Missing landmark image: {value}")
        logo_raw = assets.get("logo_path")
        secondary_logo_raw = assets.get("secondary_logo_path")
        wordmark_raw = assets.get("wordmark_path")
        lockup_raw = assets.get("lockup_path")
        cover_bg_raw = assets.get("cover_bg_path")
        section_bg_raw = assets.get("section_bg_path")
        ending_bg_raw = assets.get("ending_bg_path")
        landmark_raws = [p for p in (assets.get("landmark_paths") or []) if p and Path(p).exists()]

        # 汇总所有可用地标风景照（去重保序），用于封面/多章节/画廊/封底的不重复轮换
        pool: list[Path] = []
        seen_sources = set()
        source_hashes = {}
        photo_sources = []
        for p in [cover_bg_raw, section_bg_raw, ending_bg_raw, *landmark_raws]:
            if p and Path(p).exists():
                resolved = Path(p).resolve()
                if resolved not in source_hashes:
                    source_hashes[resolved] = source_identity(resolved)
                identity = source_hashes[resolved]
                if identity not in seen_sources:
                    seen_sources.add(identity)
                    pool.append(resolved)

    topic = config.get("topic", "")
    scenario_name = config.get("scenario", "general")
    scenario = get_scenario(scenario_name, topic=topic)

    colors = config.get("colors")
    if not colors or colors.get("source") == "auto":
        colors = resolve_colors(org_type=config.get("org_type", "general"), logo_path=logo_raw, topic=topic or None)
    else:
        colors = {**derive_palette(colors["primary"], source=colors.get("source", "user_custom")), **colors}

    # 检查是否传入了外部参考模板（GitHub 开源模板或用户本地 .pptx）
    ref_cfg = config.get("reference_template") or {}
    ref_path_raw = ref_cfg.get("path")
    ref_mode = ref_cfg.get("mode", "rebrand_inplace")
    if ref_path_raw is not None and str(ref_path_raw).strip() != "":
        ref_candidate = Path(str(ref_path_raw))
        if not ref_candidate.exists():
            raise FileNotFoundError(
                f"参考模板文件不存在：{ref_path_raw}。请检查 reference_template.path 配置路径（已阻止静默回退生成默认模板）。"
            )
        ref_path = ref_candidate.resolve()
        if ref_mode == "rebrand_inplace":
            with metrics.stage("reference_rebrand"):
                with tempfile.TemporaryDirectory(prefix="rebrand_") as rtmp:
                    info = rebrand_reference_pptx(
                        ref_pptx=ref_path,
                        output_path=output_path,
                        colors=colors,
                        org_name=config["org_name"],
                        logo_path=Path(logo_raw) if (logo_raw and Path(logo_raw).exists()) else None,
                        landmark_paths=pool,
                        tmp_dir=Path(rtmp),
                        skip_logo_bg_removal=bool(assets.get("skip_logo_bg_removal", False)),
                    )
            ref_skin = get_skin("tech_dark" if info["is_dark_reference"] else "academic", colors)
            print(
                f"[OK] 已基于外部参考模板 {ref_path.name} 完成高保真机构换肤（重染 {info['remapped_hardcoded_colors']} 处色块 + 替换 {info['replaced_photos']} 张机构大图 + theme1.xml + 校徽注入）：{output_path}"
            )
            if config.get("export_brand_pack", True):
                svg_list = list_svg_diagram_templates(SVG_DIAGRAM_DIR)
                with metrics.stage("brand_pack_export"):
                    pack_dir = export_brand_pack(output_path, config, colors, ref_skin, svg_list)
                print(f"[OK] 已同步导出人机通用 Brand/Style/Layout 模板包（含 clean_master.pptx）：{pack_dir}")
            if config.get("generate_thumbnail_wall", True):
                with metrics.stage("overview_render"):
                    wall_path = generate_thumbnail_wall(output_path)
                print(f"[OK] 已生成 4xN 全景缩略图总览墙：{wall_path}")
            return output_path
        elif ref_mode == "style_extract":
            ref_info = analyze_reference_template(ref_path)
            config = dict(config)
            config["style"] = ref_info["suggested_style"]
            config["cinematic_tone"] = ref_info["suggested_cinematic_tone"]
            print(f"[INFO] 已从参考模板 {ref_path.name} 提取风格基因 -> style={config['style']} (dark={ref_info['is_dark']})")

    # 若未显式指定风格且主题命中了推荐皮肤（如汇报植物 -> eco_fresh），自动切换最搭皮肤
    style = config.get("style")
    if not style or style == "auto":
        _, suggested_style = resolve_topic_color(topic)
        style = suggested_style or "academic"
    cinematic_tone = config.get("cinematic_tone", "auto")
    if style == "cinematic":
        skin = get_skin("academic" if cinematic_tone == "ivory" else "tech_dark", colors)
    else:
        skin = get_skin(style, colors)

    config = {**config, "style": style}

    # 灵魂符号底纹自动决策（auto -> 挖掘机构/学院文化意象：花卉/航天星轨/DNA双螺旋/海洋水波/科技点阵/中式回纹）
    motif_cfg = config.get("motif", "auto")
    custom_motif_raw = assets.get("custom_motif_path")
    if motif_cfg == "auto":
        hint = f"{topic} {config.get('sub_org_name', '')} {config.get('org_name', '')}".lower()
        if any(k in hint for k in ("航空", "航天", "飞行", "卫星", "火箭", "空间", "天文", "aerospace", "space")):
            motif_type = "aerospace"
        elif any(k in hint for k in ("校花", "花卉", "樱花", "牡丹", "荷花", "园艺", "blossom", "flower")):
            motif_type = "blossom"
        elif any(k in hint for k in ("医学", "生命", "基因", "药学", "临床", "生物", "medical", "bio")):
            motif_type = "bio_helix"
        elif any(k in hint for k in ("海洋", "水", "生态", "环保", "植物", "湖", "林", "ocean", "eco")) or style == "eco_fresh":
            motif_type = "wave"
        elif style == "tech_dark" or config.get("org_type") == "tech" or any(k in hint for k in ("信息", "计算机", "人工智能", "电子", "工程", "科技")):
            motif_type = "tech_grid"
        elif style == "formal_gov" or config.get("org_type") == "government":
            motif_type = "classic"
        else:
            motif_type = "tech_grid"
    else:
        motif_type = motif_cfg

    with tempfile.TemporaryDirectory(prefix="ppt_tpl_") as tmp_dir:
        with metrics.stage("brand_preparation"):
            tmp_path = Path(tmp_dir)
            clean_logo: Optional[Path] = None
            clean_secondary_logo: Optional[Path] = None
            clean_wordmark: Optional[Path] = None
            clean_lockup: Optional[Path] = None
            watermark_logo: Optional[Path] = None
            watermark_white: Optional[Path] = None
            if custom_motif_raw and Path(custom_motif_raw).exists():
                # 支持纯白底黑线稿或透明底 PNG：先用反向亮度提取精细线条（保留全部细腻叶脉/花瓣），再按主题色染成 13% 清晰雅致底纹
                from image_processor import _rgb_white_bg_to_transparent_motif
                motif_overlay = _rgb_white_bg_to_transparent_motif(
                    custom_motif_raw,
                    tmp_path / "motif_overlay.png",
                    "#FFFFFF" if skin.is_dark else colors["primary"],
                    alpha_ratio=0.14 if skin.is_dark else 0.13,
                )
            else:
                motif_overlay = generate_motif_overlay(
                    tmp_path / "motif_overlay.png", motif_type=motif_type, tint_hex=colors["primary"], is_dark=skin.is_dark
                )
            cover_bg_ready: Optional[Path] = None
            section_bgs_ready: list[Path] = []
            ending_bg_ready: Optional[Path] = None
            gallery_photos_ready: list[Path] = []

            # 校徽/校名智能色彩适配（Smart Logo-Color Harmony）：
            # - 暗黑皮肤 (tech_dark)：单色校徽与书法校名自动重染纯白 #FFFFFF，多彩院徽加微光圆衬
            # - 亮色皮肤：若校徽原色与当前主题主色属于邻近和谐色（色相差 <= 95°，如蓝校徽+绿主题），
            #   则保留校徽与书法校名原本的官方颜色以丰富层次；若超过 95°（如蓝校徽+政务红），则自动重染为主色防撞色。
            brand_target_hex = "#FFFFFF" if skin.is_dark else colors["primary"]
            keep_original_brand_color = False

            skip_logo_bg = bool(assets.get("skip_logo_bg_removal", False))
            if logo_raw and Path(logo_raw).exists():
                raw_clean_logo = prepare_brand_asset(logo_raw, tmp_path / "logo_clean.png", skip_logo_bg)
                watermark_logo = make_logo_watermark(raw_clean_logo, tmp_path / "logo_wm.png", colors["primary"], alpha_ratio=0.055)
                watermark_white = make_logo_watermark(raw_clean_logo, tmp_path / "logo_wm_white.png", "#FFFFFF", alpha_ratio=0.07)

                logo_orig_hex = extract_logo_primary_color(raw_clean_logo)
                if not skin.is_dark and logo_orig_hex and are_hues_harmonious(logo_orig_hex, colors["primary"]):
                    keep_original_brand_color = True

                if skip_logo_bg:
                    clean_logo = raw_clean_logo
                elif skin.is_dark:
                    if is_monochrome_logo(raw_clean_logo):
                        clean_logo = recolor_transparent_png(raw_clean_logo, tmp_path / "logo_themed.png", "#FFFFFF")
                    else:
                        clean_logo = add_subtle_darkmode_backing(raw_clean_logo, tmp_path / "logo_dark_backed.png")
                elif keep_original_brand_color:
                    clean_logo = raw_clean_logo
                elif is_monochrome_logo(raw_clean_logo):
                    clean_logo = recolor_transparent_png(raw_clean_logo, tmp_path / "logo_themed.png", brand_target_hex)
                else:
                    clean_logo = raw_clean_logo

            if secondary_logo_raw and Path(secondary_logo_raw).exists():
                raw_sec_logo = prepare_brand_asset(secondary_logo_raw, tmp_path / "secondary_logo_clean.png", skip_logo_bg)
                if skip_logo_bg:
                    clean_secondary_logo = raw_sec_logo
                elif skin.is_dark:
                    if is_monochrome_logo(raw_sec_logo):
                        clean_secondary_logo = recolor_transparent_png(raw_sec_logo, tmp_path / "sec_logo_themed.png", "#FFFFFF")
                    else:
                        clean_secondary_logo = add_subtle_darkmode_backing(raw_sec_logo, tmp_path / "sec_logo_dark_backed.png")
                elif is_monochrome_logo(raw_sec_logo) and not keep_original_brand_color:
                    clean_secondary_logo = recolor_transparent_png(raw_sec_logo, tmp_path / "sec_logo_themed.png", brand_target_hex)
                else:
                    clean_secondary_logo = raw_sec_logo

            if wordmark_raw and Path(wordmark_raw).exists():
                raw_wm = prepare_brand_asset(wordmark_raw, tmp_path / "wordmark_clean.png", skip_logo_bg, max_size=900)
                if skip_logo_bg:
                    clean_wordmark = raw_wm
                elif skin.is_dark:
                    clean_wordmark = recolor_transparent_png(raw_wm, tmp_path / "wordmark_themed.png", "#FFFFFF")
                elif keep_original_brand_color:
                    clean_wordmark = raw_wm
                else:
                    clean_wordmark = recolor_transparent_png(raw_wm, tmp_path / "wordmark_themed.png", brand_target_hex)

            if lockup_raw and Path(lockup_raw).exists():
                raw_lu = prepare_brand_asset(lockup_raw, tmp_path / "lockup_clean.png", skip_logo_bg)
                if skip_logo_bg:
                    clean_lockup = raw_lu
                elif skin.is_dark and is_monochrome_logo(raw_lu):
                    clean_lockup = recolor_transparent_png(raw_lu, tmp_path / "lockup_themed.png", "#FFFFFF")
                elif not keep_original_brand_color and is_monochrome_logo(raw_lu):
                    clean_lockup = recolor_transparent_png(raw_lu, tmp_path / "lockup_themed.png", brand_target_hex)
                else:
                    clean_lockup = raw_lu

        with metrics.stage("photo_preparation"):
            if pool and style != "cinematic":
                # 严格去重分配器（Unique Slot Allocator）：
                cover_src = Path(cover_bg_raw).resolve() if (cover_bg_raw and Path(cover_bg_raw).exists()) else pool[0]

                if ending_bg_raw and Path(ending_bg_raw).exists():
                    end_src = Path(ending_bg_raw).resolve()
                else:
                    non_cover = [p for p in pool if p != cover_src]
                    end_src = non_cover[-1] if non_cover else cover_src

                remaining = [p for p in pool if p not in (cover_src, end_src)]
                if section_bg_raw and Path(section_bg_raw).exists():
                    sec_pref = Path(section_bg_raw).resolve()
                    if sec_pref in remaining:
                        remaining.remove(sec_pref)
                        remaining.insert(0, sec_pref)
                    elif sec_pref not in (cover_src, end_src):
                        remaining.insert(0, sec_pref)

                sec_pool = remaining if remaining else ([p for p in pool if p != cover_src] or pool)

                photo_sources.append({"slot": "cover", "sha256": source_hashes[cover_src]})
                cover_bg_ready = make_editorial_cover_bg(
                    cover_src, tmp_path / "cover_editorial.jpg", canvas_hex=skin.canvas_bg, primary_hex=colors["primary"], dark_mode=skin.is_dark, overlay_opacity=assets.get("bg_overlay_opacity")
                )
                sec_candidates_3 = list(sec_pool)
                for p in pool:
                    if p not in sec_candidates_3:
                        sec_candidates_3.append(p)
                for idx in range(3):
                    src = sec_candidates_3[idx % len(sec_candidates_3)]
                    photo_sources.append({"slot": f"section_{idx+1}", "sha256": source_hashes[src]})
                    sec_out = make_section_bg(src, tmp_path / f"section_{idx+1}.jpg", primary_hex=colors["primary"], overlay_opacity=assets.get("bg_overlay_opacity"))
                    section_bgs_ready.append(sec_out)

                photo_sources.append({"slot": "ending", "sha256": source_hashes[end_src]})
                ending_bg_ready = make_editorial_cover_bg(
                    end_src, tmp_path / "ending_editorial.jpg", canvas_hex=skin.canvas_bg, primary_hex=colors["primary"], dark_mode=skin.is_dark, overlay_opacity=assets.get("bg_overlay_opacity")
                )

                if len(pool) >= 2:
                    gallery_sizes = [(1256, 510), (604, 330), (604, 330)]
                    for g_idx, g_size in enumerate(gallery_sizes):
                        used = {item["sha256"] for item in photo_sources}
                        available = [p for p in pool if source_hashes[p] not in used]
                        if not available:
                            print("[NOTE] No unused gallery photos remain; keeping editable image placeholders.")
                            break
                        src = available[0]
                        photo_sources.append({"slot": f"gallery_{g_idx+1}", "sha256": source_hashes[src]})
                        g_img = crop_to_aspect(src, target_size=g_size)
                        g_out = tmp_path / f"gallery_{g_idx+1}.jpg"
                        g_img.save(g_out, quality=92)
                        gallery_photos_ready.append(g_out)

        skeleton_path = SKELETON_DIR / f"{style}.pptx"

        if skeleton_path.exists():
            shutil.copy2(skeleton_path, output_path)
            with metrics.stage("theme_patch"):
                patch_theme_xml(output_path, colors, theme_name=config["org_name"])
            print(f"[OK] 已基于手工骨架 {skeleton_path.name} 注入主题色并生成模板：{output_path}")
        else:
            prs = Presentation()
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
            ctx = RenderContext(
                prs=prs,
                org_name=config["org_name"],
                org_name_en=config.get("org_name_en", "ORGANIZATION PRESENTATION"),
                colors=colors,
                skin=skin,
                scenario=scenario,
                topic=topic,
                sub_org_name=config.get("sub_org_name", ""),
                motto=config.get("motto", ""),
                report_date=config.get("report_date", ""),
                contact_email=config.get("contact_email", ""),
                website=config.get("website", ""),
                clean_logo=clean_logo,
                clean_secondary_logo=clean_secondary_logo,
                clean_wordmark=clean_wordmark,
                clean_lockup=clean_lockup,
                watermark_logo=watermark_logo,
                watermark_white=watermark_white,
                motif_overlay=motif_overlay,
                cover_bg=cover_bg_ready,
                section_bgs=section_bgs_ready,
                ending_bg=ending_bg_ready,
                gallery_photos=gallery_photos_ready,
            )
            store_photo_sources(ctx.prs, photo_sources)
            motion_cfg = config.get("motion", {"enabled": True, "transition": "morph", "animate_elements": False})
            include_svg = bool(config.get("include_svg_diagrams", True))
            if style == "cinematic":
                with metrics.stage("deck_generation"):
                    build_cinematic_deck(ctx, pool, output_path, tone=cinematic_tone, motion_cfg=motion_cfg, overlay_opacity=assets.get("bg_overlay_opacity"))
                with metrics.stage("theme_patch"):
                    patch_theme_xml(output_path, colors, theme_name=config["org_name"])
                print(f"[OK] 已生成 14 页电影级全出血画册风 PPT 模板（基调: {cinematic_tone}，含原生电影正文母版与动效）并写入 theme1.xml：{output_path}")
            else:
                with metrics.stage("deck_generation"):
                    total_slides = _generate_standard_deck(ctx, output_path, include_svg_diagrams=include_svg, motion_cfg=motion_cfg)
                with metrics.stage("theme_patch"):
                    patch_theme_xml(output_path, colors, theme_name=config["org_name"])
                print(f"[OK] 已生成 {total_slides} 页咨询级机构 PPT 模板（含原生母版/SVG矢量图示/动效）并写入 theme1.xml：{output_path}")

            # 导出人机通用 Brand/Style/Layout 双生态规范包（含 0 页纯净 clean_master.pptx 与自包含 assets/）
            if config.get("export_brand_pack", True):
                svg_list = list_svg_diagram_templates(SVG_DIAGRAM_DIR)
                with metrics.stage("brand_pack_export"):
                    pack_dir = export_brand_pack(output_path, config, colors, skin, svg_list, ctx=ctx)
                print(f"[OK] 已同步导出人机通用 Brand/Style/Layout 模板包（含 clean_master.pptx）：{pack_dir}")

            # 生成 4×N 全景缩略图总览墙
            if config.get("generate_thumbnail_wall", True):
                with metrics.stage("overview_render"):
                    wall_path = generate_thumbnail_wall(output_path)
                print(f"[OK] 已生成 4xN 全景缩略图总览墙：{wall_path}")

    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Build an organization-branded PPTX template and optionally run technical QA.")
    parser.add_argument("--config", required=True, help="Path to theme_config.json")
    parser.add_argument("--qa", action="store_true", help="Run technical QA after generation")
    parser.add_argument("--require-unique-bg", action="store_true", help="Require photo backgrounds and unique photo sources")
    parser.add_argument("--qa-report", type=Path, help="Save a JSON technical QA report")
    args = parser.parse_args()

    metrics = RunMetrics()
    with metrics.stage("configuration"):
        config = load_config(Path(args.config))
    if args.qa_report:
        report_path = args.qa_report.resolve()
        output_path = Path(config["output_path"])
        if not output_path.is_absolute():
            output_path = PROJECT_ROOT / output_path
        if args.qa_report.suffix.lower() != ".json":
            parser.error("--qa-report must use a .json filename")
        if report_path in (Path(args.config).resolve(), output_path.resolve()):
            parser.error("--qa-report must differ from the config and PPTX output")
    report = {"pptx": None, "technical_qa": "not_run", "issues": [], "visual_review": "pending"}
    exit_code = 0
    try:
        output = build_template(config, metrics=metrics)
        report["pptx"] = str(output)
        if args.qa or args.require_unique_bg or args.qa_report:
            from qa_checker import run_qa_check
            metrics.counters["qa_runs"] = 1
            with metrics.stage("technical_qa"):
                ok, issues = run_qa_check(output, require_unique_backgrounds=args.require_unique_bg)
            report.update(technical_qa="passed" if ok else "failed", issues=issues)
            if not ok:
                for issue in issues:
                    print(issue)
                exit_code = 1
            else:
                print("[PASS] Technical QA passed. Rendered visual review is pending.")
    except Exception as exc:
        report.update(technical_qa="not_run", error=f"{type(exc).__name__}: {exc}")
        print(f"[FAIL] {report['error']}", file=sys.stderr)
        exit_code = 1
    finally:
        report["timings"] = metrics.snapshot()
        if args.qa_report:
            write_json_atomic(args.qa_report, report)
        print(f"[TIME] total: {report['timings']['total_seconds']:.3f}s")
    raise SystemExit(exit_code)



if __name__ == "__main__":
    main()

"""
外部参考模板机构化换肤与风格提取引擎（Reference Template Rebrander，v2.3）
支持用户传入任意外部 .pptx 模板（如 GitHub 开源模板或本地收藏模板），提供两种工作模式：
1. rebrand_inplace（保真换肤，默认）：
   - 保留原模板的版式、矢量图形、图表及图片形状的动画引用；
   - 注入目标机构的 ppt/theme/theme1.xml 标准色板与开源字体；
   - 智能扫描原模板所有硬编码 <a:srgbClr>（跳过黑/白/中性灰保护文字可读性），将原主色簇/点缀色簇平滑映射为机构主色/副色/点缀色；
   - 在封面与母版安全区自动注入去背且暗底自动镂空变白的机构校徽与品牌页脚标识。
2. style_extract（风格基因提取）：
   - 自动分析外部参考模板的画布明暗与主色倾向，映射为内置 5 大风格/电影基调后，用本引擎全新生成 23 页/14 页机构真母版。
"""

from __future__ import annotations

import colorsys
import copy
import os
import tempfile
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree
from pptx import Presentation
from pptx.util import Inches

from color_engine import hex_to_rgb
from photo_sources import store_photo_sources, source_identity
from image_processor import clean_and_trim_logo, crop_to_aspect, is_monochrome_logo, recolor_transparent_png, prepare_brand_asset
from layouts.primitives import FONT_MAIN, add_picture_fit

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _hex_clean(hex_c: str) -> str:
    return hex_c.lstrip("#").upper()


def _rgb_to_hls_deg(hex_val: str) -> Tuple[float, float, float, float]:
    """返回 (hue_deg, lightness, saturation, chroma)。"""
    r, g, b = (c / 255.0 for c in hex_to_rgb("#" + _hex_clean(hex_val)))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    chroma = max(r, g, b) - min(r, g, b)
    return h * 360.0, l, s, chroma


def _hue_dist_deg(h1: float, h2: float) -> float:
    d = abs(h1 - h2) % 360.0
    return min(d, 360.0 - d)


def _recolor_preserving_lightness(orig_l: float, target_hex: str) -> str:
    """保持原色明暗层级（避免浅底变太深或深字变太浅），仅将色相与彩度迁移至目标机构色。"""
    tr, tg, tb = (c / 255.0 for c in hex_to_rgb(target_hex))
    th, tl, ts = colorsys.rgb_to_hls(tr, tg, tb)
    # 若原色非常浅（背景/淡色块）或非常深，适度保留原明度梯度
    blended_l = max(0.10, min(0.92, orig_l * 0.65 + tl * 0.35))
    nr, ng, nb = colorsys.hls_to_rgb(th, blended_l, min(0.85, ts))
    return f"{round(nr*255):02X}{round(ng*255):02X}{round(nb*255):02X}"


def analyze_reference_template(ref_pptx: Path) -> Dict[str, Any]:
    """分析外部参考 .pptx 模板的主画布明暗度与高频硬编码品牌色簇。"""
    bg_lums: List[float] = []
    chroma_buckets: Counter[int] = Counter()
    bucket_samples: Dict[int, Counter[str]] = {}

    with zipfile.ZipFile(ref_pptx, "r") as zf:
        for name in zf.namelist():
            if not name.endswith(".xml"):
                continue
            if not (
                name.startswith("ppt/slides/")
                or name.startswith("ppt/slideLayouts/")
                or name.startswith("ppt/slideMasters/")
            ):
                continue
            try:
                root = etree.fromstring(zf.read(name))
            except Exception:
                continue

            # 统计背景亮度判断明/暗风格
            for bg_clr in root.xpath(".//*[local-name()='bg']//*[local-name()='srgbClr']"):
                val = (bg_clr.get("val") or "").upper()
                if len(val) == 6:
                    _, l, _, _ = _rgb_to_hls_deg(val)
                    bg_lums.append(l)

            # 统计形状填充/边框中的高彩度硬编码色（排除纯黑白灰）
            for clr in root.xpath(".//*[local-name()='spPr']//*[local-name()='srgbClr']"):
                val = (clr.get("val") or "").upper()
                if len(val) != 6:
                    continue
                h, l, s, chroma = _rgb_to_hls_deg(val)
                if chroma >= 0.14 and 0.10 <= l <= 0.90:
                    bucket = int(h // 30) % 12
                    chroma_buckets[bucket] += 1
                    bucket_samples.setdefault(bucket, Counter())[val] += 1

    avg_bg_l = sum(bg_lums) / len(bg_lums) if bg_lums else 0.92
    is_dark = avg_bg_l < 0.38

    top_buckets = [b for b, _ in chroma_buckets.most_common(3)]
    primary_hue_deg = (top_buckets[0] * 30.0 + 15.0) if len(top_buckets) >= 1 else None
    accent_hue_deg = None
    for b in top_buckets[1:]:
        cand_h = b * 30.0 + 15.0
        if primary_hue_deg is not None and _hue_dist_deg(primary_hue_deg, cand_h) >= 45.0:
            accent_hue_deg = cand_h
            break

    suggested_style = "tech_dark" if is_dark else "academic"
    suggested_tone = "obsidian" if is_dark else "ivory"
    return {
        "is_dark": is_dark,
        "avg_bg_lightness": round(avg_bg_l, 3),
        "primary_hue_deg": primary_hue_deg,
        "accent_hue_deg": accent_hue_deg,
        "suggested_style": suggested_style,
        "suggested_cinematic_tone": suggested_tone,
    }


def _rebrand_reference_pptx(
    ref_pptx: Path,
    output_path: Path,
    colors: Dict[str, str],
    org_name: str,
    logo_path: Optional[Path] = None,
    landmark_paths: Optional[List[Path]] = None,
    tmp_dir: Optional[Path] = None,
    skip_logo_bg_removal: bool = False,
) -> Dict[str, Any]:
    """
    对外部参考 .pptx 模板执行高保真机构换肤（rebrand_inplace）：
    1. 保留原模板全部版式、形状、图表与母版骨架；
    2. 注入机构 theme1.xml 配色与 Noto Sans SC 字体；
    3. 智能映射硬编码 <a:srgbClr> 主色簇 -> primary，点缀色簇 -> accent（跳过黑/白/灰保护文字）；
    4. 若提供 landmark_paths，自动将原模板中的大型占位摄影图按原宽高比替换为目标机构的校园/单位实景大片；
    5. 在封面页安全角注入自动去背、智能暗底变白的机构校徽。
    """
    analysis = analyze_reference_template(ref_pptx)
    is_dark = analysis["is_dark"]
    orig_primary_h = analysis["primary_hue_deg"]
    orig_accent_h = analysis["accent_hue_deg"]

    primary = _hex_clean(colors["primary"])
    secondary = _hex_clean(colors["secondary"])
    accent = _hex_clean(colors["accent"])
    bg_light = _hex_clean(colors.get("bg_light", "#F8FAFC"))
    text_dark = _hex_clean(colors.get("text_dark", "#0F172A"))

    theme_color_map = {
        "dk1": text_dark,
        "lt1": "FFFFFF",
        "dk2": primary,
        "lt2": bg_light,
        "accent1": primary,
        "accent2": secondary,
        "accent3": accent,
        "accent4": secondary,
        "accent5": "64748B",
        "accent6": "94A3B8",
    }

    output_path.parent.mkdir(parents=True, exist_ok=True)
    remapped_count = 0

    tmp_zip = output_path.with_suffix(".rebrand.tmp.pptx")
    with zipfile.ZipFile(ref_pptx, "r") as zin, zipfile.ZipFile(tmp_zip, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/theme/theme") and item.filename.endswith(".xml"):
                root = etree.fromstring(data)
                clr_scheme = root.find(f".//{{{NS_A}}}clrScheme")
                if clr_scheme is not None:
                    clr_scheme.set("name", org_name)
                    for tag_name, hex_val in theme_color_map.items():
                        node = clr_scheme.find(f"{{{NS_A}}}{tag_name}")
                        if node is not None:
                            for ch in list(node):
                                node.remove(ch)
                            etree.SubElement(node, f"{{{NS_A}}}srgbClr", val=hex_val)
                for font_group in ("majorFont", "minorFont"):
                    fg = root.find(f".//{{{NS_A}}}{font_group}")
                    if fg is not None:
                        ea = fg.find(f"{{{NS_A}}}ea")
                        if ea is not None:
                            ea.set("typeface", FONT_MAIN)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

            elif item.filename.endswith(".xml") and (
                item.filename.startswith("ppt/slides/")
                or item.filename.startswith("ppt/slideLayouts/")
                or item.filename.startswith("ppt/slideMasters/")
                or item.filename.startswith("ppt/charts/")
            ):
                try:
                    root = etree.fromstring(data)
                    modified = False
                    # 仅重染形状/图表填充与边框中的高彩度硬编码色，绝不误改黑白灰正文文字
                    for clr in root.xpath(
                        ".//*[local-name()='spPr' or local-name()='bgPr']//*[local-name()='srgbClr']"
                    ):
                        val = (clr.get("val") or "").upper()
                        if len(val) != 6:
                            continue
                        h, l, s, chroma = _rgb_to_hls_deg(val)
                        if chroma < 0.14 or l < 0.08 or l > 0.94:
                            continue
                        if orig_primary_h is not None and _hue_dist_deg(h, orig_primary_h) <= 45.0:
                            clr.set("val", _recolor_preserving_lightness(l, colors["primary"]))
                            modified = True
                            remapped_count += 1
                        elif orig_accent_h is not None and _hue_dist_deg(h, orig_accent_h) <= 45.0:
                            clr.set("val", _recolor_preserving_lightness(l, colors["accent"]))
                            modified = True
                            remapped_count += 1
                    if modified:
                        data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                except Exception:
                    pass

            zout.writestr(item, data)

    os.replace(tmp_zip, output_path)

    # 替换外部模板中的大型占位照片为目标机构实景大片 + 注入去背校徽
    valid_photos = [p for p in (landmark_paths or []) if p and p.exists()]
    replaced_photos = 0
    work_tmp = tmp_dir or output_path.parent

    if valid_photos or (logo_path and logo_path.exists()):
        prs = Presentation(str(output_path))
        sw_emu = float(prs.slide_width)
        sh_emu = float(prs.slide_height)
        slide_area = max(1.0, sw_emu * sh_emu)

        # 4. 自动检测大型照片占位（面积 >= 18% 且非小图标）并按原框宽高比无缝替换为机构实景图
        if valid_photos:
            photo_sources = []
            photo_idx = 0
            for s_i, slide in enumerate(prs.slides):
                pics_to_replace = []
                for shape in list(slide.shapes):
                    try:
                        if shape.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
                            area_ratio = (float(shape.width) * float(shape.height)) / slide_area
                            if area_ratio >= 0.18:
                                pics_to_replace.append(shape)
                    except Exception:
                        continue
                for old_pic in pics_to_replace:
                    src_p = valid_photos[photo_idx % len(valid_photos)]
                    photo_idx += 1
                    photo_sources.append({"slot": f"rebrand_photo_{photo_idx}", "sha256": source_identity(src_p)})
                    l, t, w, h = old_pic.left, old_pic.top, old_pic.width, old_pic.height
                    old_el = old_pic._element
                    old_rids = [
                        value for blip in old_el.xpath(".//*[local-name()='blip']")
                        for key, value in blip.attrib.items() if key.endswith("}embed")
                    ]

                    # 严格按原图框真实宽高比计算裁剪尺寸，避免竖图框（如 4:6）被单独 clamp 拉伸
                    aspect = max(0.1, float(w) / max(1.0, float(h)))
                    long_edge = 1440
                    if aspect >= 1.0:
                        tw_px = long_edge
                        th_px = max(120, int(round(long_edge / aspect)))
                    else:
                        th_px = long_edge
                        tw_px = max(120, int(round(long_edge * aspect)))

                    cropped = work_tmp / f"_rebrand_pic_{s_i}_{replaced_photos}.jpg"
                    crop_to_aspect(src_p, target_size=(tw_px, th_px)).save(cropped, format="JPEG", quality=92)

                    # 保持原层级、原旋转角度与原翻转状态
                    new_pic = slide.shapes.add_picture(str(cropped), l, t, width=w, height=h)
                    new_el = new_pic._element
                    # Keep the original shape, its ID, animation targets, links and effects.
                    # Only replace the image fill. The new image was already cropped to the frame.
                    old_fill = old_el.find("{http://schemas.openxmlformats.org/presentationml/2006/main}blipFill")
                    new_fill = new_el.find("{http://schemas.openxmlformats.org/presentationml/2006/main}blipFill")
                    old_el.replace(old_fill, new_fill)
                    new_el.getparent().remove(new_el)

                    # 彻底断开孤立的旧图关系，确保原始照片不会残留在导出 .pptx 的 ppt/media/ 中
                    remaining_embeds = {
                        v
                        for blip in slide._element.xpath(".//*[local-name()='blip']")
                        for k, v in blip.attrib.items()
                        if k.endswith("}embed")
                    }
                    for old_rid in old_rids:
                        if old_rid not in remaining_embeds and old_rid in slide.part.rels:
                            slide.part.drop_rel(old_rid)

                    replaced_photos += 1

        # 5. 在封面页右上安全留白区注入去背且暗底自动镂空变白的机构校徽
        if logo_path and logo_path.exists() and len(prs.slides) > 0:
            clean_logo = prepare_brand_asset(logo_path, work_tmp / "_rebrand_logo_clean.png", skip_logo_bg_removal)
            if is_dark and not skip_logo_bg_removal and is_monochrome_logo(clean_logo):
                ready_logo = recolor_transparent_png(clean_logo, work_tmp / "_rebrand_logo_white.png", "#FFFFFF")
            else:
                ready_logo = clean_logo
            s0 = prs.slides[0]
            sw_in = prs.slide_width / 914400.0
            for master in prs.slide_masters:
                # Masters have no public add_picture API; attach a copied picture with its own relation.
                _, rid = master.part.get_or_add_image_part(str(ready_logo))
                add_picture_fit(s0, ready_logo, sw_in - 1.45, 0.45, max_w=0.95, max_h=0.95)
                source_pic = s0.shapes[-1]._element
                master_pic = copy.deepcopy(source_pic)
                for blip in master_pic.xpath(".//*[local-name()='blip']"):
                    blip.set("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed", rid)
                cnv = master_pic.xpath(".//*[local-name()='cNvPr']")[0]
                existing_ids = [int(v) for v in master._element.xpath(".//*[local-name()='cNvPr']/@id")]
                cnv.set("id", str(max(existing_ids, default=0) + 1))
                cnv.set("name", "BrandLogo")
                master._element.spTree.insert_element_before(master_pic, "p:extLst")
                source_pic.getparent().remove(source_pic)

        if valid_photos:
            store_photo_sources(prs, photo_sources)
        prs.save(str(output_path))

    return {
        "mode": "rebrand_inplace",
        "is_dark_reference": is_dark,
        "remapped_hardcoded_colors": remapped_count,
        "replaced_photos": replaced_photos,
        "output_path": str(output_path),
    }


def rebrand_reference_pptx(
    ref_pptx: Path,
    output_path: Path,
    colors: Dict[str, str],
    org_name: str,
    logo_path: Optional[Path] = None,
    landmark_paths: Optional[List[Path]] = None,
    tmp_dir: Optional[Path] = None,
    skip_logo_bg_removal: bool = False,
) -> Dict[str, Any]:
    """Publish a completed rebrand atomically, including when input equals output."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".rebrand-", dir=output_path.parent) as transaction:
        stage = Path(transaction) / "result.pptx"
        info = _rebrand_reference_pptx(
            ref_pptx=Path(ref_pptx), output_path=stage, colors=colors,
            org_name=org_name, logo_path=logo_path, landmark_paths=landmark_paths,
            tmp_dir=Path(transaction), skip_logo_bg_removal=skip_logo_bg_removal,
        )
        with zipfile.ZipFile(stage) as archive:
            damaged_part = archive.testzip()
            if damaged_part:
                raise ValueError(f"Damaged PPTX part: {damaged_part}")
        Presentation(str(stage))
        os.replace(stage, output_path)
    info["output_path"] = str(output_path)
    return info

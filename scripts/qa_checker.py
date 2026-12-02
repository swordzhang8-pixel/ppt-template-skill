"""
Bounded technical checks for PPTX text contrast, collisions, layout completeness,
source-photo reuse, animation references and known XML structure errors.
Image averages and shape geometry do not replace a real render or visual review.
"""

from __future__ import annotations

import argparse
import hashlib
import colorsys
import io
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree
from PIL import Image, ImageFilter, ImageStat
from pptx import Presentation

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from color_engine import contrast_ratio, rgb_to_hex

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def _resolve_layout_bg(zf: zipfile.ZipFile, layout_idx_1based: int) -> Tuple[Optional[str], Optional[Image.Image], Optional[str]]:
    """
    解析指定 slideLayout 的背景：
    返回 (solid_hex, bg_image, image_md5)
    """
    layout_path = f"ppt/slideLayouts/slideLayout{layout_idx_1based}.xml"
    rels_path = f"ppt/slideLayouts/_rels/slideLayout{layout_idx_1based}.xml.rels"
    if layout_path not in zf.namelist():
        return None, None, None

    root = etree.fromstring(zf.read(layout_path))
    bg = root.find(f".//{{{NS_P}}}bg/{{{NS_P}}}bgPr")
    if bg is None:
        return "#FFFFFF", None, None

    solid = bg.find(f"{{{NS_A}}}solidFill/{{{NS_A}}}srgbClr")
    if solid is not None and solid.get("val"):
        return "#" + solid.get("val"), None, None

    blip = bg.find(f"{{{NS_A}}}blipFill/{{{NS_A}}}blip")
    if blip is not None and rels_path in zf.namelist():
        r_id = blip.get(f"{{{NS_R}}}embed")
        rels_root = etree.fromstring(zf.read(rels_path))
        for rel in rels_root.findall(f"{{{NS_REL}}}Relationship"):
            if rel.get("Id") == r_id:
                target = rel.get("Target", "").replace("../", "ppt/")
                if target in zf.namelist():
                    raw = zf.read(target)
                    md5 = hashlib.md5(raw).hexdigest()
                    img = Image.open(io.BytesIO(raw)).convert("RGB")
                    return None, img, md5
    return "#FFFFFF", None, None


def _sample_region_avg_hex(img: Image.Image, left_ratio: float, top_ratio: float, w_ratio: float, h_ratio: float) -> str:
    """采样背景图在文字框正下方区域的平均颜色 HEX。"""
    iw, ih = img.size
    x0 = max(0, min(iw - 1, int(left_ratio * iw)))
    y0 = max(0, min(ih - 1, int(top_ratio * ih)))
    x1 = max(x0 + 1, min(iw, int((left_ratio + w_ratio) * iw)))
    y1 = max(y0 + 1, min(ih, int((top_ratio + h_ratio) * ih)))
    crop = img.crop((x0, y0, x1, y1)).resize((16, 16), Image.Resampling.BILINEAR)
    pixels = list(crop.get_flattened_data()) if hasattr(crop, "get_flattened_data") else list(crop.getdata())
    r = sum(p[0] for p in pixels) // len(pixels)
    g = sum(p[1] for p in pixels) // len(pixels)
    b = sum(p[2] for p in pixels) // len(pixels)
    return rgb_to_hex((r, g, b))


def _find_underlying_shape_fill(slide: Any, target_shape: Any, target_index: int) -> Optional[str]:
    """检测文字框正下方是否存在实心填充色块（如 SWOT 徽章、箭头、金字塔梯形、中心圆）。"""
    cx = float(target_shape.left) + float(target_shape.width) / 2.0
    cy = float(target_shape.top) + float(target_shape.height) / 2.0
    for idx in range(target_index - 1, -1, -1):
        sh = slide.shapes[idx]
        l, t, w, h = float(sh.left), float(sh.top), float(sh.width), float(sh.height)
        if l <= cx <= l + w and t <= cy <= t + h:
            try:
                if sh.fill.type == 1 and sh.fill.fore_color.rgb is not None:
                    return f"#{sh.fill.fore_color.rgb}"
            except Exception:
                pass
    return None


def _get_effective_font_color(paragraph: Any, layout_default_hex: str = "#162032") -> str:
    if paragraph.font and paragraph.font.color and paragraph.font.color.type is not None:
        try:
            rgb_val = paragraph.font.color.rgb
            if rgb_val is not None:
                return f"#{rgb_val}"
        except Exception:
            pass
    for run in paragraph.runs:
        if run.font and run.font.color and run.font.color.type is not None:
            try:
                rgb_val = run.font.color.rgb
                if rgb_val is not None:
                    return f"#{rgb_val}"
            except Exception:
                pass
    return layout_default_hex



def _walk_shapes(shapes, transform=(0.0, 0.0, 1.0, 1.0)):
    """Yield slide-space boxes, including transformed children of groups."""
    ox, oy, sx, sy = transform
    for shape in shapes:
        box = (ox + shape.left * sx, oy + shape.top * sy,
               shape.width * sx, shape.height * sy)
        if shape.shape_type == 6:
            xfrm = shape._element.grpSpPr.xfrm
            if xfrm is not None and xfrm.chExt is not None:
                nx = box[2] / max(1, xfrm.chExt.cx)
                ny = box[3] / max(1, xfrm.chExt.cy)
                yield from _walk_shapes(shape.shapes, (
                    box[0] - xfrm.chOff.x * nx, box[1] - xfrm.chOff.y * ny, nx, ny))
        else:
            yield shape, box


def _theme_palette(part):
    """Resolve colors from the theme related to the actual master."""
    if part.partname.startswith("/ppt/slides/"):
        part = part.slide_layout.part
    for rel in part.rels.values():
        if rel.reltype.endswith("/slideMaster"):
            return _theme_palette(rel.target_part)
        if rel.reltype.endswith("/theme"):
            root = etree.fromstring(rel.target_part.blob)
            colors = {}
            for node in root.findall(".//{" + NS_A + "}clrScheme/*"):
                if len(node):
                    colors[etree.QName(node).localname] = "#" + (
                        node[0].get("val") if etree.QName(node[0]).localname == "srgbClr"
                        else node[0].get("lastClr", "000000"))
            colors.update(tx1=colors.get("dk1", "#000000"), tx2=colors.get("dk2", "#000000"),
                          bg1=colors.get("lt1", "#FFFFFF"), bg2=colors.get("lt2", "#FFFFFF"))
            return colors
    return {}


def _xml_color(node, palette):
    for child in node:
        tag = etree.QName(child).localname
        if tag == "srgbClr":
            value = "#" + child.get("val", "000000")
        elif tag == "schemeClr":
            value = palette.get(child.get("val"), "#000000")
        elif tag == "sysClr":
            value = "#" + child.get("lastClr", "000000")
        else:
            continue
        rgb = [int(value[i:i+2], 16) for i in (1, 3, 5)]
        for modifier in child:
            amount = int(modifier.get("val", "100000")) / 100000
            kind = etree.QName(modifier).localname
            if kind in ("lumMod", "shade"):
                rgb = [v * amount for v in rgb]
            elif kind == "lumOff":
                rgb = [v + 255 * amount for v in rgb]
            elif kind == "tint":
                rgb = [v + (255-v) * amount for v in rgb]
        return rgb_to_hex(tuple(max(0, min(255, round(v))) for v in rgb))
    return None


def _shape_fill(shape, palette):
    fills = shape._element.xpath("./*[local-name()='spPr']/*[local-name()='solidFill']")
    return _xml_color(fills[0], palette) if fills else None


def _part_background(owner, palette):
    bg = owner._element.find(".//{" + NS_P + "}bg/{" + NS_P + "}bgPr")
    if bg is not None:
        fill = bg.find("{" + NS_A + "}solidFill")
        if fill is not None:
            return _xml_color(fill, palette), None
        blip = bg.find(".//{" + NS_A + "}blip")
        if blip is not None:
            rid = blip.get("{" + NS_R + "}embed")
            if rid in owner.part.rels:
                return None, Image.open(io.BytesIO(owner.part.rels[rid].target_part.blob)).convert("RGB")
    return None, None


def _font_values(paragraph, run, shape, palette):
    nodes = []
    if run is not None and run._r.rPr is not None:
        nodes.append(run._r.rPr)
    ppr = paragraph._p.pPr
    if ppr is not None:
        nodes.extend(ppr.findall("{" + NS_A + "}defRPr"))
    if shape is not None and shape.is_placeholder:
        layout = getattr(shape.part, "slide_layout", None)
        if layout is not None:
            for ph in layout.placeholders:
                if ph.placeholder_format.idx == shape.placeholder_format.idx:
                    nodes.extend(ph._element.xpath(".//*[local-name()='defRPr']"))
    color = None
    size = None
    for node in nodes:
        fill = node.find("{" + NS_A + "}solidFill")
        if color is None and fill is not None:
            color = _xml_color(fill, palette)
        if size is None and node.get("sz"):
            size = int(node.get("sz")) / 100
    return color or palette.get("tx1", "#000000"), size or 14.0


def _check_xml_structure(pptx_path: Path) -> List[str]:
    """Check XML before parsing font sizes and other typed Office properties."""
    issues = []
    valid_order = ["defPPr"] + [f"lvl{k}pPr" for k in range(1, 10)] + ["extLst"]
    with zipfile.ZipFile(pptx_path) as archive:
        for name in archive.namelist():
            if not name.endswith((".xml", ".rels")):
                continue
            try:
                root = etree.fromstring(archive.read(name))
            except etree.XMLSyntaxError as exc:
                issues.append(f"[FAIL][OpenXML] {name}: {exc}")
                continue
            for node in root.xpath(".//*[@sz]"):
                size_value = node.get("sz", "")
                if etree.QName(node).namespace == NS_A and not (size_value.isascii() and size_value.isdigit()):
                    issues.append(f"[FAIL][OpenXML] {name}: 非整数字号 {node.get('sz')}")
            for ls in root.xpath(".//*[local-name()='lstStyle']"):
                tags = [etree.QName(child).localname for child in ls]
                indices = [valid_order.index(tag) if tag in valid_order else -1 for tag in tags]
                if -1 in indices or indices != sorted(set(indices)):
                    issues.append(f"[FAIL][OpenXML] {name}: lstStyle 子节点顺序非法")
    return issues


def run_qa_check(pptx_path: Path, require_unique_backgrounds: bool = False,
                 require_bg_photo: bool = False, mode: str = "auto") -> Tuple[bool, List[str]]:
    from photo_sources import read_photo_sources
    issues = []
    if not pptx_path.exists():
        return False, [f"[FAIL] 文件不存在: {pptx_path}"]
    try:
        issues = _check_xml_structure(pptx_path)
        if issues:
            return False, issues
        prs = Presentation(str(pptx_path))
    except (zipfile.BadZipFile, KeyError, ValueError, etree.XMLSyntaxError) as exc:
        return False, [f"[FAIL][OpenXML] {exc}"]
    all_layouts = [layout for master in prs.slide_masters for layout in master.slide_layouts]
    names = [layout.name for layout in all_layouts]
    if mode == "auto":
        mode = "cinematic" if "01_电影海报封面" in names else ("standard" if "01_封面页" in names else "rebrand")
    expected = {
        "standard": ["01_封面页", "02_标准正文页", "03_章节页_风景A", "07_章节页_风景B", "09_章节页_风景C", "10_致谢封底页"],
        "cinematic": ["01_电影海报封面", "02_电影标准正文页", "03_电影沉浸章节页", "04_电影双栏正文页"],
        "rebrand": [],
    }
    for name in expected[mode]:
        if name not in names:
            issues.append(f"[FAIL][Master] 缺少版式: {name}")
    slots = (["01_封面页", "03_章节页_风景A", "07_章节页_风景B", "09_章节页_风景C", "10_致谢封底页"]
             if mode == "standard" else ["01_电影海报封面", "03_电影沉浸章节页"] if mode == "cinematic" else [])
    if require_unique_backgrounds:
        sources = read_photo_sources(prs)
        seen = {}
        if sources is not None:
            for source in sources:
                digest = source["sha256"]
                if digest in seen:
                    issues.append(f"[FAIL][Uniqueness] {source['slot']} 与 {seen[digest]} 复用源照片")
                seen[digest] = source["slot"]
        else:
            print("[WARN][Uniqueness] Legacy/external deck has no source manifest; only identical embedded backgrounds can be checked.")
            for layout in all_layouts:
                if layout.name in slots:
                    _, image = _part_background(layout, _theme_palette(layout.part))
                    if image is not None:
                        digest = hashlib.sha256(image.tobytes()).hexdigest()
                        if digest in seen:
                            issues.append(f"[FAIL][Uniqueness] {layout.name} 与 {seen[digest]} 背景相同")
                        seen[digest] = layout.name
    if require_bg_photo or require_unique_backgrounds:
        for layout in all_layouts:
            if layout.name in slots:
                _, bg_pil = _part_background(layout, _theme_palette(layout.part))
                if bg_pil is None:
                    issues.append(f"[FAIL][MissingPhoto] {layout.name} 缺少背景照片")
                else:
                    bw_p, bh_p = bg_pil.size
                    roi = bg_pil.crop((int(bw_p * 0.55), int(bh_p * 0.12), int(bw_p * 0.95), int(bh_p * 0.88)))
                    roi_gray = roi.convert("L").resize((360, 270), Image.Resampling.BILINEAR)
                    edge_mean = float(ImageStat.Stat(roi_gray.filter(ImageFilter.FIND_EDGES).crop((4, 4, 356, 266))).mean[0])
                    if edge_mean < 7.5:
                        issues.append(
                            f"[FAIL][BlurPhoto] {layout.name} 右侧建筑实景清晰度得分仅 {edge_mean:.1f} (< 7.5)，疑似低清放大糊图，请更换 >= 1400x780 高清原图！"
                        )

    for index, slide in enumerate(prs.slides, 1):
        palette = _theme_palette(slide.part)
        background, bg_image = None, None
        for owner in (slide, slide.slide_layout, slide.slide_layout.slide_master):
            background, bg_image = _part_background(owner, palette)
            if background or bg_image is not None:
                break
        background = background or "#FFFFFF"
        # Include visible layout/master decorations, excluding their placeholder sample text.
        inherited = []
        for owner in (slide.slide_layout.slide_master, slide.slide_layout):
            inherited.extend((shape, box) for shape, box in _walk_shapes(owner.shapes) if not shape.is_placeholder)
        items = inherited + list(_walk_shapes(slide.shapes))
        text_boxes = []
        for pos, (shape, box) in enumerate(items):
            frames = []
            if shape.has_text_frame:
                frames.append((shape.text_frame, box, shape, None))
            if shape.has_table:
                y = box[1]
                for row in shape.table.rows:
                    x = box[0]
                    for ci, cell in enumerate(row.cells):
                        width = shape.table.columns[ci].width
                        if not cell.is_spanned:
                            cell_fill = cell._tc.find("{" + NS_A + "}tcPr/{" + NS_A + "}solidFill")
                            cell_bg = _xml_color(cell_fill, palette) if cell_fill is not None else None
                            frames.append((cell.text_frame, (x, y, width, row.height), None, cell_bg))
                        x += width
                    y += row.height
            for frame, bounds, font_shape, cell_bg in frames:
                text = frame.text.strip()
                if not text:
                    continue
                x, y, width, height = bounds
                fg_bg = cell_bg or _shape_fill(shape, palette)
                if fg_bg is None:
                    cx, cy = x + width / 2, y + height / 2
                    for under, ub in reversed(items[:pos]):
                        ux, uy, uw, uh = ub
                        if ux <= cx <= ux + uw and uy <= cy <= uy + uh:
                            fg_bg = _shape_fill(under, palette)
                            if fg_bg:
                                break
                if fg_bg is None:
                    fg_bg = (_sample_region_avg_hex(bg_image, x/prs.slide_width, y/prs.slide_height,
                              width/prs.slide_width, height/prs.slide_height) if bg_image is not None else background)
                for paragraph in frame.paragraphs:
                    if not paragraph.text.strip():
                        continue
                    for run in list(paragraph.runs) or [None]:
                        if run is not None and not run.text.strip():
                            continue
                        foreground, size = _font_values(paragraph, run, font_shape, palette)
                        ratio = contrast_ratio(foreground, fg_bg)
                        threshold = 3.0 if size >= 24 else 4.5
                        fg_rgb = tuple(int(foreground[k:k+2], 16)/255 for k in (1, 3, 5))
                        bg_rgb = tuple(int(fg_bg[k:k+2], 16)/255 for k in (1, 3, 5))
                        fh = colorsys.rgb_to_hls(*fg_rgb)[0]
                        bh = colorsys.rgb_to_hls(*bg_rgb)[0]
                        hue_gap = min(abs(fh-bh), 1-abs(fh-bh))*360
                        if max(fg_rgb)-min(fg_rgb) >= .35 and max(bg_rgb)-min(bg_rgb) >= .25 and hue_gap >= 90:
                            issues.append(f"[FAIL][Vibration] 第 {index} 页「{paragraph.text[:24]}」文字与背景高彩度撞色")

                        if ratio < threshold and "占位" not in text and "Official Presentation" not in text:
                            issues.append(f"[FAIL][Contrast] 第 {index} 页「{paragraph.text[:24]}」 {foreground}/{fg_bg}={ratio:.2f}, 需 {threshold}")
                            break
                if shape._element in {sh._element for sh in slide.shapes} and mode == "standard" and slide.slide_layout.name in slots:
                    limit = 0.52 if "章节" in slide.slide_layout.name else 0.58
                    if (x + width) / prs.slide_width > limit + 0.02:
                        issues.append(f"[FAIL][SafeZone] 第 {index} 页「{text[:18]}」超出照片文字安全区")
                text_boxes.append((x, y, x+width, y+height, text))
        for i, (l1, t1, r1, b1, text1) in enumerate(text_boxes):
            for l2, t2, r2, b2, text2 in text_boxes[i+1:]:
                iw, ih = min(r1, r2)-max(l1, l2), min(b1, b2)-max(t1, t2)
                if iw > 109728 and ih > 109728:
                    overlap = iw*ih / max(1, min((r1-l1)*(b1-t1), (r2-l2)*(b2-t2)))
                    if overlap >= 0.3:
                        issues.append(f"[FAIL][Collision] 第 {index} 页「{text1[:12]}」与「{text2[:12]}」重叠")
        # Detect broken animation references after editing.
        shape_ids = set(slide._element.xpath(".//*[local-name()='cNvPr']/@id"))
        for target in slide._element.xpath(".//*[local-name()='spTgt']/@spid"):
            if target not in shape_ids:
                issues.append(f"[FAIL][Animation] 第 {index} 页动画引用不存在的 shape ID {target}")

    checked_assets = set()
    owners = list(prs.slides) + all_layouts + list(prs.slide_masters)
    for owner in owners:
        for shape, _ in _walk_shapes(owner.shapes):
            if shape.shape_type != 13 or not any(token in shape.name.lower() for token in ("logo", "wordmark", "lockup")):
                continue
            blob = shape.image.blob
            digest = hashlib.sha256(blob).hexdigest()
            if digest in checked_assets:
                continue
            checked_assets.add(digest)
            with Image.open(io.BytesIO(blob)) as image:
                alpha = image.convert("RGBA").getchannel("A")
                if alpha.getbbox() is None:
                    issues.append(f"[FAIL][LogoHealth] {shape.name} 完全透明")
            # Color alone cannot distinguish a legitimate black logo from a damaged one.
            # Original/processed image comparison belongs to preparation and visual review.

    return not issues, issues


def main() -> None:
    parser = argparse.ArgumentParser(description="Automated QA gate checker for generated PPTX templates.")
    parser.add_argument("--pptx", required=True, help="Path to generated .pptx file")
    parser.add_argument("--require-unique-bg", action="store_true", help="Fail if cover/sections/ending lack photos or share identical background image")
    parser.add_argument("--require-bg-photo", action="store_true", help="Fail if cover/sections lack real architectural/landscape background photos")
    parser.add_argument("--mode", choices=["auto", "standard", "cinematic", "rebrand"], default="auto", help="Template QA mode (default: auto)")
    args = parser.parse_args()

    ok, issues = run_qa_check(
        Path(args.pptx),
        require_unique_backgrounds=args.require_unique_bg,
        require_bg_photo=args.require_bg_photo,
        mode=args.mode,
    )
    if ok:
        print(f"[PASS] 自动技术质检通过（对比度 / 碰撞重叠 / XML结构 / 透明标志 / 母版与背景）：{args.pptx}")
        print("[NOTE] 自动 QA [PASS] 仅覆盖技术指标，不能替代人工/多模态视觉终检（细字残缺、校徽细节、建筑主体美感仍需开图复核）。")
        sys.exit(0)
    else:
        print(f"[QA FAILED] 发现 {len(issues)} 项问题：")
        for item in issues:
            print("  -", item)
        sys.exit(1)


if __name__ == "__main__":
    main()

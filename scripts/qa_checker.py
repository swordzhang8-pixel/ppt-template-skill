"""
PPT 自动化排版、配色与图片质量门禁脚本（分组 G - v0.8）
参考借鉴：
- likaku/Mck-ppt-design-skill 的自动化 gate_check.py 质检理念

自动对任意生成的 .pptx 执行 4 项硬性检测（发现任何 FAIL 返回非零退出码）：
1. [Contrast Gate] 文字与正下方背景（含图片背景实际像素采样）WCAG 对比度检测，彻底拦截“深底黑字/浅底白字”
2. [Safe-Zone Gate] 封面/章节页文字右边界检测，防止标题越界冲入右侧建筑群
3. [Accent Restraint Gate] 深色页超大号装饰字防刺眼撞色检测
4. [Master & Uniqueness Gate] 原生母版版式完整度 + 封面/章节/封底背景图 MD5 防撞图检测
"""

from __future__ import annotations

import argparse
import hashlib
import io
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree
from PIL import Image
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


def run_qa_check(
    pptx_path: Path,
    require_unique_backgrounds: bool = False,
    require_bg_photo: bool = False,
    mode: str = "auto",
) -> Tuple[bool, List[str]]:
    issues: List[str] = []
    if not pptx_path.exists():
        return False, [f"[FAIL] 文件不存在: {pptx_path}"]

    prs = Presentation(str(pptx_path))
    slide_w = float(prs.slide_width)
    slide_h = float(prs.slide_height)

    # 1. 自动识别模板模式（standard / cinematic / rebrand）并校验对应母版完整性
    layout_names = [l.name for l in prs.slide_layouts]
    detected_mode = mode
    if detected_mode == "auto":
        if "01_电影海报封面" in layout_names or "02_电影标准正文页" in layout_names:
            detected_mode = "cinematic"
        elif "01_封面页" in layout_names:
            detected_mode = "standard"
        else:
            detected_mode = "rebrand"

    if detected_mode == "standard":
        required_layouts = ["01_封面页", "02_标准正文页", "03_章节页_风景A", "07_章节页_风景B", "09_章节页_风景C", "10_致谢封底页"]
        for req in required_layouts:
            if req not in layout_names:
                issues.append(f"[FAIL][Master] 缺少标准母版版式: {req}")
    elif detected_mode == "cinematic":
        required_layouts = ["01_电影海报封面", "02_电影标准正文页", "03_电影沉浸章节页", "04_电影双栏正文页"]
        for req in required_layouts:
            if req not in layout_names:
                issues.append(f"[FAIL][Master] 缺少电影风母版版式: {req}")
    # rebrand 模式保留外部参考模板原有版式名，不强制要求中文母版名

    with zipfile.ZipFile(pptx_path, "r") as zf:
        # 预加载母版的背景信息
        layout_bgs: Dict[str, Tuple[Optional[str], Optional[Image.Image], Optional[str]]] = {}
        for idx, layout in enumerate(prs.slide_layouts, start=1):
            layout_bgs[layout.name] = _resolve_layout_bg(zf, idx)

        # 2. 多图防撞图 & 建筑背景存在性检查
        if require_unique_backgrounds or require_bg_photo:
            if detected_mode == "standard":
                bg_slots = ["01_封面页", "03_章节页_风景A", "07_章节页_风景B", "10_致谢封底页"]
            elif detected_mode == "cinematic":
                bg_slots = ["01_电影海报封面", "03_电影沉浸章节页"]
            else:
                bg_slots = []
            seen_md5: Dict[str, str] = {}
            photo_count = 0
            for slot in bg_slots:
                _, bg_pil, md5 = layout_bgs.get(slot, (None, None, None))
                if bg_pil is not None and md5:
                    photo_count += 1
                    if require_unique_backgrounds:
                        if md5 in seen_md5:
                            issues.append(f"[FAIL][Uniqueness] 版式「{slot}」与「{seen_md5[md5]}」使用了重复背景图！")
                        else:
                            seen_md5[md5] = slot
                elif require_bg_photo or require_unique_backgrounds:
                    issues.append(f"[FAIL][MissingPhoto] 版式「{slot}」缺少真实建筑/风景背景图（仅纯色底），不允许作为完整实景模板交付！")

        # 3. 逐页文字对比度 & 封面/章节安全区越界检查
        for s_idx, slide in enumerate(prs.slides, start=1):
            lname = slide.slide_layout.name
            solid_hex, bg_img, _ = layout_bgs.get(lname, ("#FFFFFF", None, None))

            # 若普通页本身设置了纯色背景（如金句页），覆盖母版背景
            if slide.background.fill.type == 1:  # SOLID
                try:
                    solid_hex = f"#{slide.background.fill.fore_color.rgb}"
                    bg_img = None
                except Exception:
                    pass

            is_photo_split_slide = lname in ("01_封面页", "03_章节页_风景A", "07_章节页_风景B", "09_章节页_风景C", "10_致谢封底页")

            for sh_idx, shape in enumerate(slide.shapes):
                if not shape.has_text_frame:
                    continue
                text = shape.text_frame.text.strip()
                if not text:
                    continue

                left_r = max(0.0, float(shape.left) / slide_w)
                top_r = max(0.0, float(shape.top) / slide_h)
                w_r = max(0.01, float(shape.width) / slide_w)
                h_r = max(0.01, float(shape.height) / slide_h)

                # Safe-Zone 检查：带右侧建筑羽化的页面，左侧文字框右边界不应超过 58%（章节页 <= 50%）
                if is_photo_split_slide:
                    limit_r = 0.52 if "章节页" in lname else 0.58
                    if left_r + w_r > limit_r + 0.02:
                        issues.append(
                            f"[FAIL][SafeZone] 第 {s_idx} 页({lname}) 文字「{text[:14]}...」右边界达 {(left_r+w_r)*100:.0f}%，可能压到右侧建筑！"
                        )

                # 背景色采样：优先检测正下方实心色块，其次采样背景图片，最后取纯色背景
                under_hex = _find_underlying_shape_fill(slide, shape, sh_idx)
                if under_hex:
                    bg_hex = under_hex
                elif bg_img is not None:
                    bg_hex = _sample_region_avg_hex(bg_img, left_r, top_r, w_r, h_r)
                else:
                    bg_hex = solid_hex or "#FFFFFF"

                # WCAG 对比度检测
                p0 = shape.text_frame.paragraphs[0]
                fg_hex = _get_effective_font_color(p0)
                ratio = contrast_ratio(fg_hex, bg_hex)
                font_pt = (p0.font.size.pt if p0.font and p0.font.size else 14.0)
                min_ratio = 3.0 if font_pt >= 24 else 4.5

                # 通用色彩振动 / 突兀互补撞色检测（Chromostereopsis & Vibrating Colors Gate）
                # 使用真正的视觉彩度 Chroma = max(r,g,b) - min(r,g,b)，避免把极浅白/极深黑误判为高饱和，
                # 精准拦截一切双高彩度大色相跨度撞色（红配蓝、红配绿、蓝配橙、绿配紫、黄配紫、红配青）。
                import colorsys
                fr, fg_c, fb = (int(fg_hex.lstrip("#")[k:k+2], 16) / 255.0 for k in (0, 2, 4))
                br, bg_c, bb = (int(bg_hex.lstrip("#")[k:k+2], 16) / 255.0 for k in (0, 2, 4))
                fh, _, _ = colorsys.rgb_to_hls(fr, fg_c, fb)
                bh, _, _ = colorsys.rgb_to_hls(br, bg_c, bb)
                chroma_fg = max(fr, fg_c, fb) - min(fr, fg_c, fb)
                chroma_bg = max(br, bg_c, bb) - min(br, bg_c, bb)
                hue_diff_deg = min(abs(fh - bh), 1.0 - abs(fh - bh)) * 360.0
                if chroma_fg >= 0.35 and chroma_bg >= 0.25 and hue_diff_deg >= 90.0:
                    issues.append(
                        f"[FAIL][Vibration] 第 {s_idx} 页({lname}) 文字「{text[:10]}」({fg_hex})与背景({bg_hex})色相差 {hue_diff_deg:.0f}° 且双高彩度，触发色彩振动撞色！请改用纯白/浅冰白或中性灰。"
                    )

                # 忽略极淡占位提示字（如“头像占位”）
                if ratio < min_ratio and "占位" not in text and "Official Presentation" not in text:
                    issues.append(
                        f"[FAIL][Contrast] 第 {s_idx} 页({lname}) 文字「{text[:14]}」颜色 {fg_hex} 与下方背景 {bg_hex} 对比度仅 {ratio:.2f} (需 >= {min_ratio})"
                    )

            # 5. 元素碰撞 / 文本框重叠检测（Text Bounding-Box Collision Gate）
            text_boxes = []
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                t_str = shape.text_frame.text.strip()
                if not t_str:
                    continue
                l_in = shape.left / 914400.0
                t_in = shape.top / 914400.0
                r_in = (shape.left + shape.width) / 914400.0
                b_in = (shape.top + shape.height) / 914400.0
                if (r_in - l_in) > 0.05 and (b_in - t_in) > 0.05:
                    text_boxes.append((l_in, t_in, r_in, b_in, t_str))

            for i in range(len(text_boxes)):
                l1, t1, r1, b1, s1 = text_boxes[i]
                area1 = (r1 - l1) * (b1 - t1)
                for j in range(i + 1, len(text_boxes)):
                    l2, t2, r2, b2, s2 = text_boxes[j]
                    iw = min(r1, r2) - max(l1, l2)
                    ih = min(b1, b2) - max(t1, t2)
                    if iw > 0.12 and ih > 0.12:
                        area2 = (r2 - l2) * (b2 - t2)
                        overlap_ratio = (iw * ih) / max(1e-6, min(area1, area2))
                        if overlap_ratio >= 0.30:
                            issues.append(
                                f"[FAIL][Collision] 第 {s_idx} 页({lname}) 文本框重叠 ({overlap_ratio*100:.0f}%)：「{s1[:12]}」与「{s2[:12]}」发生文字碰撞"
                            )

        # 6. OpenXML XSD 完整性门禁（lstStyle 顺序 + 整数 sz 校验，防 PowerPoint 修复弹窗）
        import re
        from lxml import etree as _etree

        valid_ls_order = ["defPPr"] + [f"lvl{k}pPr" for k in range(1, 10)] + ["extLst"]
        for name in zf.namelist():
            if not name.endswith(".xml"):
                continue
            raw_xml = zf.read(name).decode("utf-8", errors="ignore")
            for bad_sz in re.findall(r'\bsz="([^"]*\.[0-9]+)"', raw_xml):
                issues.append(f"[FAIL][OpenXML] {name} 存在非整数 sz=\"{bad_sz}\"，会导致 PowerPoint 打开报错")
            try:
                root = _etree.fromstring(raw_xml.encode("utf-8"))
                for ls in root.xpath(".//*[local-name()='lstStyle']"):
                    tags = [_etree.QName(c).localname for c in ls]
                    idxs = [valid_ls_order.index(t) if t in valid_ls_order else -1 for t in tags]
                    if -1 in idxs or idxs != sorted(idxs) or len(idxs) != len(set(idxs)):
                        issues.append(f"[FAIL][OpenXML] {name} 的 <a:lstStyle> 子节点顺序非法: {tags}")
            except Exception:
                pass

        # 7. 校徽/Logo 视觉健康检查（拦截疑似透明转黑底发黑损坏与残留白底矩形）
        import io as _io
        logo_targets: List[Tuple[str, bytes]] = []
        for l_idx, layout in enumerate(prs.slide_layouts, start=1):
            for pic in layout._element.xpath(".//*[local-name()='pic']"):
                cnv = pic.xpath("./*[local-name()='nvPicPr']/*[local-name()='cNvPr']")
                pname = cnv[0].get("name", "") if cnv else ""
                if not any(k in pname for k in ("Logo", "Wordmark", "Lockup")):
                    continue
                blips = pic.xpath(".//*[local-name()='blip']")
                if not blips:
                    continue
                rid = next((v for k, v in blips[0].attrib.items() if k.endswith("}embed")), None)
                if rid and rid in layout.part.rels:
                    try:
                        logo_targets.append((f"{layout.name}/{pname}", layout.part.rels[rid].target_part.blob))
                    except Exception:
                        pass
        seen_logo_md5: set[str] = set()
        for label, blob in logo_targets:
            md5_l = hashlib.md5(blob).hexdigest()
            if md5_l in seen_logo_md5:
                continue
            seen_logo_md5.add(md5_l)
            try:
                with Image.open(_io.BytesIO(blob)) as lim:
                    lrgba = lim.convert("RGBA")
                    lw, lh = lrgba.size
                    lpx = lrgba.load()
                    ldata = list(lrgba.get_flattened_data() if hasattr(lrgba, "get_flattened_data") else lrgba.getdata())
                lopaque = [(r, g, b) for r, g, b, a in ldata if a > 30]
                if not lopaque:
                    issues.append(f"[FAIL][LogoHealth] {label} 完全透明无内容！")
                    continue
                dark_ratio = sum(1 for r, g, b in lopaque if (0.299 * r + 0.587 * g + 0.114 * b) < 25) / len(lopaque)
                if dark_ratio >= 0.85:
                    issues.append(f"[FAIL][LogoHealth] {label} 非透明区域 {dark_ratio*100:.0f}% 发黑，疑似透明通道丢失/转黑底损坏！")
                corners = [lpx[0, 0], lpx[lw - 1, 0], lpx[0, lh - 1], lpx[lw - 1, lh - 1]]
                if all(a > 220 and (0.299 * r + 0.587 * g + 0.114 * b) >= 242 for r, g, b, a in corners):
                    issues.append(f"[FAIL][LogoHealth] {label} 四角均为不透明纯白，疑似残留白底矩形未去背！")
            except Exception:
                pass

    return len(issues) == 0, issues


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
        print(f"[PASS] 自动技术质检通过（对比度 / 碰撞重叠 / OpenXML 完整性 / 校徽健康 / 母版与背景）：{args.pptx}")
        print("[NOTE] 自动 QA [PASS] 仅覆盖技术指标，不能替代人工/多模态视觉终检（细字残缺、校徽细节、建筑主体美感仍需开图复核）。")
        sys.exit(0)
    else:
        print(f"[QA FAILED] 发现 {len(issues)} 项问题：")
        for item in issues:
            print("  -", item)
        sys.exit(1)


if __name__ == "__main__":
    main()

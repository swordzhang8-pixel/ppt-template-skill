"""
SVG -> 原生可编辑 PowerPoint 矢量形状编译引擎（v2.0）
核心原理：
1. 读取带配色占位符（{{primary}}、{{secondary}}、{{accent}}、{{panel}}、{{line}}、
   {{text_primary}}、{{text_body}}、{{text_muted}}、{{white}}）的 SVG 矢量图示模板；
2. 注入 color_engine.py 计算出的机构专属色板与当前皮肤语义色；
3. 将 SVG 的 <rect>、<circle>、<ellipse>、<polygon>、<line>、<text>/<tspan>、<g translate>
   逐一编译为 100% 原生可编辑的 PowerPoint 形状与文本框（双击改字、任意拆解/换色）。
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from color_engine import hex_to_rgb
from layouts.primitives import FONT_MAIN
from ooxml_effects import set_corner_radius, set_line_alpha, set_solid_alpha_fill

_TRANSLATE_RE = re.compile(r"translate\(\s*([+-]?\d*\.?\d+)(?:[\s,]+([+-]?\d*\.?\d+))?\s*\)")


def _parse_float(val: Optional[str], default: float = 0.0) -> float:
    if not val:
        return default
    cleaned = val.strip().replace("px", "").replace("pt", "")
    try:
        return float(cleaned)
    except ValueError:
        return default


def _parse_hex(val: Optional[str]) -> Optional[str]:
    if not val:
        return None
    v = val.strip()
    if v.lower() in ("none", "transparent", ""):
        return None
    if v.startswith("#") and len(v) == 7:
        return v.upper()
    if v.startswith("#") and len(v) == 4:
        return ("#" + "".join(c * 2 for c in v[1:])).upper()
    return None


def _rgb(hex_color: str) -> RGBColor:
    return RGBColor(*hex_to_rgb(hex_color))


def _apply_palette_tokens(svg_text: str, palette: Dict[str, str]) -> str:
    rendered = svg_text
    for key, hex_val in palette.items():
        rendered = rendered.replace(f"{{{{{key}}}}}", hex_val)
    return rendered


def build_svg_palette(colors: Dict[str, str], skin: Any) -> Dict[str, str]:
    """将机构主题色 + 当前皮肤语义色统一映射为 SVG 占位符字典。"""
    return {
        "primary": colors["primary"],
        "secondary": colors["secondary"],
        "accent": colors["accent"],
        "primary_text": skin.highlight_primary,
        "secondary_text": skin.highlight_secondary,
        "accent_text": skin.highlight_accent,
        "canvas": skin.canvas_bg,
        "panel": skin.surface_bg,
        "panel_alt": skin.surface_alt_bg,
        "line": skin.line_muted,
        "text_primary": skin.text_primary,
        "text_body": skin.text_body,
        "text_muted": skin.text_muted,
        "white": "#FFFFFF",
    }


def _apply_shape_style(shape: Any, el: etree._Element, scale_pt: float) -> None:
    fill_hex = _parse_hex(el.get("fill"))
    fill_opacity = _parse_float(el.get("fill-opacity"), 1.0)
    if fill_hex:
        if fill_opacity < 0.99:
            set_solid_alpha_fill(shape, fill_hex, alpha_pct=max(5, int(round(fill_opacity * 100))))
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = _rgb(fill_hex)
    else:
        shape.fill.background()

    stroke_hex = _parse_hex(el.get("stroke"))
    stroke_w = _parse_float(el.get("stroke-width"), 1.0)
    stroke_opacity = _parse_float(el.get("stroke-opacity"), 1.0)
    if stroke_hex and stroke_w > 0:
        pt_w = max(0.5, stroke_w * scale_pt)
        if stroke_opacity < 0.99:
            set_line_alpha(shape, stroke_hex, width_pt=pt_w, alpha_pct=max(10, int(round(stroke_opacity * 100))))
        else:
            shape.line.color.rgb = _rgb(stroke_hex)
            shape.line.width = Pt(pt_w)
    else:
        shape.line.fill.background()


def parse_svg_metadata(svg_path: Path) -> Tuple[str, str]:
    """读取 SVG 内的 <title> 与 <desc> 作为幻灯片标题与副标题。"""
    root = etree.fromstring(svg_path.read_bytes())
    title_el = root.find(".//{*}title")
    desc_el = root.find(".//{*}desc")
    title = (title_el.text or "").strip() if title_el is not None else svg_path.stem.replace("_", " ").title()
    desc = (desc_el.text or "").strip() if desc_el is not None else "SVG 矢量原型自动编译 · 100% 原生可编辑形状"
    return title, desc


def render_svg_to_slide(
    slide: Any,
    svg_path: Path,
    palette: Dict[str, str],
    left: float = 0.75,
    top: float = 1.72,
    width: float = 11.83,
    height: float = 4.95,
) -> int:
    """
    将单个带配色占位符的 SVG 文件编译为当前 slide 上的原生 PowerPoint 形状。
    返回成功创建的形状数量。
    """
    raw_text = svg_path.read_text(encoding="utf-8")
    svg_text = _apply_palette_tokens(raw_text, palette)
    root = etree.fromstring(svg_text.encode("utf-8"))

    supported = {"svg", "g", "rect", "circle", "ellipse", "polygon", "line", "text", "tspan", "title", "desc"}
    unsupported = set()
    for node in root.iter():
        if not isinstance(node.tag, str):
            continue
        tag = etree.QName(node).localname
        if tag not in supported:
            unsupported.add(tag)
        if node.get("style"):
            unsupported.add("inline style")
        transform = node.get("transform")
        if transform and not _TRANSLATE_RE.fullmatch(transform.strip()):
            unsupported.add(f"transform={transform}")
        if tag == "g" and any(node.get(key) is not None for key in ("fill", "stroke", "opacity", "font-size")):
            unsupported.add("inherited group styles")
    if unsupported:
        raise ValueError(f"{svg_path.name}: unsupported SVG features: {', '.join(sorted(unsupported))}")

    vb = root.get("viewBox")
    if vb:
        parts = [float(x) for x in re.split(r"[\s,]+", vb.strip()) if x]
        if len(parts) != 4:
            raise ValueError(f"{svg_path.name}: viewBox requires four numbers")
        vb_x, vb_y, vb_w, vb_h = parts
    else:
        vb_x, vb_y = 0.0, 0.0
        vb_w = _parse_float(root.get("width"), 1200.0)
        vb_h = _parse_float(root.get("height"), 500.0)

    if vb_w <= 0 or vb_h <= 0:
        raise ValueError(f"{svg_path.name}: SVG dimensions must be positive")

    scale = min(width / max(1e-6, vb_w), height / max(1e-6, vb_h))
    rendered_w = vb_w * scale
    rendered_h = vb_h * scale
    origin_x = left + (width - rendered_w) / 2.0
    origin_y = top + (height - rendered_h) / 2.0
    # 1 inch = 72 pt
    scale_pt = scale * 72.0

    def map_x(x: float) -> float:
        return origin_x + (x - vb_x) * scale

    def map_y(y: float) -> float:
        return origin_y + (y - vb_y) * scale

    created = 0

    def walk(node: etree._Element, dx: float = 0.0, dy: float = 0.0) -> None:
        nonlocal created
        transform = node.get("transform", "")
        m = _TRANSLATE_RE.search(transform)
        if m:
            dx += float(m.group(1))
            dy += float(m.group(2) or 0.0)

        tag = etree.QName(node).localname

        if tag in ("svg", "g"):
            for child in node:
                if isinstance(child.tag, str):
                    walk(child, dx, dy)
            return

        if tag == "rect":
            x = _parse_float(node.get("x")) + dx
            y = _parse_float(node.get("y")) + dy
            w = _parse_float(node.get("width"))
            h = _parse_float(node.get("height"))
            rx = _parse_float(node.get("rx"))
            if w <= 0 or h <= 0:
                return
            mso_t = MSO_SHAPE.ROUNDED_RECTANGLE if rx > 0 else MSO_SHAPE.RECTANGLE
            sh = slide.shapes.add_shape(mso_t, Inches(map_x(x)), Inches(map_y(y)), Inches(w * scale), Inches(h * scale))
            if rx > 0:
                ratio = min(0.45, max(0.02, rx / max(1e-6, min(w, h))))
                set_corner_radius(sh, ratio)
            _apply_shape_style(sh, node, scale_pt)
            created += 1

        elif tag in ("circle", "ellipse"):
            cx = _parse_float(node.get("cx")) + dx
            cy = _parse_float(node.get("cy")) + dy
            if tag == "circle":
                rx = ry = _parse_float(node.get("r"))
            else:
                rx = _parse_float(node.get("rx"))
                ry = _parse_float(node.get("ry"))
            if rx <= 0 or ry <= 0:
                return
            sh = slide.shapes.add_shape(
                MSO_SHAPE.OVAL,
                Inches(map_x(cx - rx)),
                Inches(map_y(cy - ry)),
                Inches(rx * 2 * scale),
                Inches(ry * 2 * scale),
            )
            _apply_shape_style(sh, node, scale_pt)
            created += 1

        elif tag == "polygon":
            pts_raw = (node.get("points") or "").strip()
            nums = [float(n) for n in re.split(r"[\s,]+", pts_raw) if n]
            if len(nums) < 6:
                return
            pts = [(nums[i] + dx, nums[i + 1] + dy) for i in range(0, len(nums) - 1, 2)]
            fb = slide.shapes.build_freeform(Inches(map_x(pts[0][0])), Inches(map_y(pts[0][1])))
            fb.add_line_segments([(Inches(map_x(px)), Inches(map_y(py))) for px, py in pts[1:]], close=True)
            sh = fb.convert_to_shape()
            _apply_shape_style(sh, node, scale_pt)
            created += 1

        elif tag == "line":
            x1 = _parse_float(node.get("x1")) + dx
            y1 = _parse_float(node.get("y1")) + dy
            x2 = _parse_float(node.get("x2")) + dx
            y2 = _parse_float(node.get("y2")) + dy
            conn = slide.shapes.add_connector(
                MSO_CONNECTOR.STRAIGHT,
                Inches(map_x(x1)),
                Inches(map_y(y1)),
                Inches(map_x(x2)),
                Inches(map_y(y2)),
            )
            stroke_hex = _parse_hex(node.get("stroke")) or palette.get("line", "#CBD5E1")
            stroke_w = _parse_float(node.get("stroke-width"), 1.5)
            conn.line.color.rgb = _rgb(stroke_hex)
            conn.line.width = Pt(max(0.75, stroke_w * scale_pt))
            created += 1

        elif tag == "text":
            x = _parse_float(node.get("x")) + dx
            y = _parse_float(node.get("y")) + dy
            font_sz_svg = _parse_float(node.get("font-size"), 16.0)
            font_pt = max(8.5, round(font_sz_svg * scale_pt * 0.92, 1))
            bold = (node.get("font-weight") or "").lower() in ("bold", "600", "700", "800")
            fill_hex = _parse_hex(node.get("fill")) or palette.get("text_body", "#334155")
            anchor = (node.get("text-anchor") or "start").lower()

            lines: List[str] = []
            tspans = node.findall("{*}tspan")
            if tspans:
                for ts in tspans:
                    if ts.text and ts.text.strip():
                        lines.append(ts.text.strip())
            elif node.text and node.text.strip():
                lines.append(node.text.strip())
            if not lines:
                return

            box_w_svg = _parse_float(node.get("data-width"), 0.0)
            if box_w_svg <= 0:
                max_chars = max(len(ln) for ln in lines)
                box_w_svg = max(90.0, max_chars * font_sz_svg * 0.95)
            box_h_svg = max(font_sz_svg * 1.45 * len(lines), font_sz_svg * 1.55)

            if anchor == "middle":
                align = PP_ALIGN.CENTER
                left_svg = x - box_w_svg / 2.0
            elif anchor == "end":
                align = PP_ALIGN.RIGHT
                left_svg = x - box_w_svg
            else:
                align = PP_ALIGN.LEFT
                left_svg = x

            top_svg = y - font_sz_svg * 0.92
            tb = slide.shapes.add_textbox(
                Inches(map_x(left_svg)),
                Inches(map_y(top_svg)),
                Inches(box_w_svg * scale),
                Inches(box_h_svg * scale),
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.02)
            tf.margin_right = Inches(0.02)
            tf.margin_top = Inches(0.01)
            tf.margin_bottom = Inches(0.01)
            for li, ln in enumerate(lines):
                p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
                p.text = ln
                p.alignment = align
                p.font.name = FONT_MAIN
                p.font.size = Pt(font_pt)
                p.font.bold = bold
                p.font.color.rgb = _rgb(fill_hex)
            created += 1

    walk(root)
    if not created:
        raise ValueError(f"{svg_path.name}: SVG contains no renderable shapes")
    return created


def list_svg_diagram_templates(diagram_dir: Path) -> List[Path]:
    if not diagram_dir.exists():
        return []
    return sorted(diagram_dir.glob("*.svg"))

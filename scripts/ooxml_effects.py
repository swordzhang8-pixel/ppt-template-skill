"""
OOXML 高级视觉材质与特效库（v0.2）
参考借鉴：
- GongRzhe/Office-PowerPoint-MCP-Server 的底层 OOXML 视觉特效注入思路

解决 python-pptx 原生 API 缺失柔和阴影、线性渐变与半透明玻璃拟态的问题，
让生成的卡片、装饰条和蒙版具备 Apple Keynote / 麦肯锡咨询级质感。
"""

from __future__ import annotations

from typing import Any

from lxml import etree

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _hex(color: str) -> str:
    return color.lstrip("#").upper()


def set_soft_shadow(
    shape: Any,
    blur_pt: float = 12.0,
    dist_pt: float = 4.0,
    angle_deg: float = 90.0,
    alpha_pct: int = 12,
    color_hex: str = "#0F172A",
) -> None:
    """为形状注入细腻的弥散投影 (a:effectLst/a:outerShdw)。"""
    sp_pr = shape._element.spPr
    for existing in sp_pr.findall(f"{{{NS_A}}}effectLst"):
        sp_pr.remove(existing)

    effect_lst = etree.SubElement(sp_pr, f"{{{NS_A}}}effectLst")
    outer = etree.SubElement(
        effect_lst,
        f"{{{NS_A}}}outerShdw",
        attrib={
            "blurRad": str(int(blur_pt * 12700)),
            "dist": str(int(dist_pt * 12700)),
            "dir": str(int(angle_deg * 60000)),
            "algn": "ctr",
            "rotWithShape": "0",
        },
    )
    srgb = etree.SubElement(outer, f"{{{NS_A}}}srgbClr", attrib={"val": _hex(color_hex)})
    etree.SubElement(srgb, f"{{{NS_A}}}alpha", attrib={"val": str(alpha_pct * 1000)})


def set_gradient_fill(
    shape: Any,
    start_hex: str,
    end_hex: str,
    angle_deg: float = 135.0,
    start_alpha_pct: int = 100,
    end_alpha_pct: int = 100,
) -> None:
    """为形状注入平滑双色线性渐变填充 (a:gradFill)。"""
    sp_pr = shape._element.spPr
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill"):
        for node in sp_pr.findall(f"{{{NS_A}}}{tag}"):
            sp_pr.remove(node)

    grad_fill = etree.SubElement(sp_pr, f"{{{NS_A}}}gradFill", attrib={"flip": "none", "rotWithShape": "1"})
    gs_lst = etree.SubElement(grad_fill, f"{{{NS_A}}}gsLst")

    gs1 = etree.SubElement(gs_lst, f"{{{NS_A}}}gs", attrib={"pos": "0"})
    c1 = etree.SubElement(gs1, f"{{{NS_A}}}srgbClr", attrib={"val": _hex(start_hex)})
    if start_alpha_pct < 100:
        etree.SubElement(c1, f"{{{NS_A}}}alpha", attrib={"val": str(start_alpha_pct * 1000)})

    gs2 = etree.SubElement(gs_lst, f"{{{NS_A}}}gs", attrib={"pos": "100000"})
    c2 = etree.SubElement(gs2, f"{{{NS_A}}}srgbClr", attrib={"val": _hex(end_hex)})
    if end_alpha_pct < 100:
        etree.SubElement(c2, f"{{{NS_A}}}alpha", attrib={"val": str(end_alpha_pct * 1000)})

    etree.SubElement(grad_fill, f"{{{NS_A}}}lin", attrib={"ang": str(int(angle_deg * 60000)), "scaled": "1"})


def set_solid_alpha_fill(shape: Any, color_hex: str, alpha_pct: int = 85) -> None:
    """为形状注入半透明纯色填充（用于玻璃拟态面板与水印装饰）。"""
    sp_pr = shape._element.spPr
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill"):
        for node in sp_pr.findall(f"{{{NS_A}}}{tag}"):
            sp_pr.remove(node)

    solid = etree.SubElement(sp_pr, f"{{{NS_A}}}solidFill")
    srgb = etree.SubElement(solid, f"{{{NS_A}}}srgbClr", attrib={"val": _hex(color_hex)})
    if alpha_pct < 100:
        etree.SubElement(srgb, f"{{{NS_A}}}alpha", attrib={"val": str(alpha_pct * 1000)})


def set_line_alpha(shape: Any, color_hex: str, width_pt: float = 0.75, alpha_pct: int = 40) -> None:
    """设置极细半透明边框（玻璃卡片高光边/极简细线）。"""
    sp_pr = shape._element.spPr
    for node in sp_pr.findall(f"{{{NS_A}}}ln"):
        sp_pr.remove(node)

    ln = etree.SubElement(sp_pr, f"{{{NS_A}}}ln", attrib={"w": str(int(width_pt * 12700))})
    solid = etree.SubElement(ln, f"{{{NS_A}}}solidFill")
    srgb = etree.SubElement(solid, f"{{{NS_A}}}srgbClr", attrib={"val": _hex(color_hex)})
    if alpha_pct < 100:
        etree.SubElement(srgb, f"{{{NS_A}}}alpha", attrib={"val": str(alpha_pct * 1000)})


def set_corner_radius(shape: Any, radius_ratio: float = 0.06) -> None:
    """精细控制圆角矩形的圆角半径（避免默认圆角过大显得廉价）。"""
    if shape.adjustments and len(shape.adjustments) > 0:
        shape.adjustments[0] = radius_ratio

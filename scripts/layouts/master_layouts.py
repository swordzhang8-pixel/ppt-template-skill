"""
真·幻灯片母版版式注入模块（v0.7）
使用标准 ECMA-376 OpenXML 节点直接将封面、3套不同风景背景的章节页、
5套带锁死校徽水印的正文页以及致谢封底页写入 .pptx 底层 Slide Layouts：
- 01_封面页
- 02_标准正文页
- 03_章节页_风景A
- 04_双栏正文页
- 05_对比正文页
- 06_自由图文正文页
- 07_章节页_风景B
- 08_图文混排正文页
- 09_章节页_风景C
- 10_致谢封底页
- 11_纯净空白页

用户在 PowerPoint / WPS 中点「新建幻灯片 ▾」即可直接选择任意风景章节页或正文页，
且背景图、校徽与淡彩水印全部锁死在母版层，编辑文字时绝不会误拖误删。
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Optional, Tuple

from lxml import etree
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from color_engine import hex_to_rgb
from layouts.primitives import (
    CANVAS_LIGHT,
    FONT_MAIN,
    LINE_MUTED,
    TEXT_MUTED,
    RenderContext,
)

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

IDX_COVER = 0
IDX_CONTENT_STANDARD = 1
IDX_SECTION_A = 2
IDX_CONTENT_TWO_COL = 3
IDX_CONTENT_COMPARE = 4
IDX_CONTENT_FREE = 5
IDX_SECTION_B = 6
IDX_CONTENT_CAPTION = 7
IDX_SECTION_C = 8
IDX_ENDING = 9
IDX_BLANK = 10

_EMU_PER_INCH = 914400


def _emu(inches: float) -> str:
    return str(int(round(inches * _EMU_PER_INCH)))


def _rgb(hex_color: str) -> RGBColor:
    return RGBColor(*hex_to_rgb(hex_color))


def _next_shape_id(sp_tree: Any) -> str:
    max_id = 100
    for node in sp_tree.xpath(".//*[local-name()='cNvPr']"):
        try:
            val = int(node.get("id", "0"))
            if val > max_id:
                max_id = val
        except ValueError:
            pass
    return str(max_id + 1)


def _get_sp_tree(layout: Any) -> Any:
    return layout._element.find(f"{{{NS_P}}}cSld/{{{NS_P}}}spTree")


def _set_layout_name(layout: Any, name: str) -> None:
    c_sld = layout._element.find(f"{{{NS_P}}}cSld")
    if c_sld is not None:
        c_sld.set("name", name)


def _set_layout_solid_bg(layout: Any, hex_color: str) -> None:
    c_sld = layout._element.find(f"{{{NS_P}}}cSld")
    if c_sld is None:
        return
    for old_bg in c_sld.findall(f"{{{NS_P}}}bg"):
        c_sld.remove(old_bg)

    bg = etree.Element(f"{{{NS_P}}}bg")
    bg_pr = etree.SubElement(bg, f"{{{NS_P}}}bgPr")
    solid = etree.SubElement(bg_pr, f"{{{NS_A}}}solidFill")
    etree.SubElement(solid, f"{{{NS_A}}}srgbClr", val=hex_color.lstrip("#").upper())
    etree.SubElement(bg_pr, f"{{{NS_A}}}effectLst")
    c_sld.insert(0, bg)


def _set_layout_image_bg(layout: Any, img_path: Path) -> None:
    c_sld = layout._element.find(f"{{{NS_P}}}cSld")
    if c_sld is None or not img_path.exists():
        return
    for old_bg in c_sld.findall(f"{{{NS_P}}}bg"):
        c_sld.remove(old_bg)

    _, r_id = layout.part.get_or_add_image_part(str(img_path))

    bg = etree.Element(f"{{{NS_P}}}bg")
    bg_pr = etree.SubElement(bg, f"{{{NS_P}}}bgPr")
    blip_fill = etree.SubElement(bg_pr, f"{{{NS_A}}}blipFill", dpi="0", rotWithShape="1")
    etree.SubElement(blip_fill, f"{{{NS_A}}}blip", {f"{{{NS_R}}}embed": r_id})
    stretch = etree.SubElement(blip_fill, f"{{{NS_A}}}stretch")
    etree.SubElement(stretch, f"{{{NS_A}}}fillRect")
    etree.SubElement(bg_pr, f"{{{NS_A}}}effectLst")
    c_sld.insert(0, bg)


def _add_layout_rect(layout: Any, left: float, top: float, width: float, height: float, color_hex: str, name: str = "Line") -> None:
    sp_tree = _get_sp_tree(layout)
    if sp_tree is None:
        return
    sid = _next_shape_id(sp_tree)
    sp = etree.SubElement(sp_tree, f"{{{NS_P}}}sp")
    nv = etree.SubElement(sp, f"{{{NS_P}}}nvSpPr")
    etree.SubElement(nv, f"{{{NS_P}}}cNvPr", id=sid, name=f"{name}_{sid}")
    etree.SubElement(nv, f"{{{NS_P}}}cNvSpPr")
    etree.SubElement(nv, f"{{{NS_P}}}nvPr")

    sp_pr = etree.SubElement(sp, f"{{{NS_P}}}spPr")
    xfrm = etree.SubElement(sp_pr, f"{{{NS_A}}}xfrm")
    etree.SubElement(xfrm, f"{{{NS_A}}}off", x=_emu(left), y=_emu(top))
    etree.SubElement(xfrm, f"{{{NS_A}}}ext", cx=_emu(width), cy=_emu(height))
    prst = etree.SubElement(sp_pr, f"{{{NS_A}}}prstGeom", prst="rect")
    etree.SubElement(prst, f"{{{NS_A}}}avLst")
    solid = etree.SubElement(sp_pr, f"{{{NS_A}}}solidFill")
    etree.SubElement(solid, f"{{{NS_A}}}srgbClr", val=color_hex.lstrip("#").upper())
    ln = etree.SubElement(sp_pr, f"{{{NS_A}}}ln")
    etree.SubElement(ln, f"{{{NS_A}}}noFill")


def _add_layout_picture(
    layout: Any,
    img_path: Path,
    left: float,
    top: float,
    width: float,
    height: float,
    name: str = "Pic",
    insert_at_bottom: bool = False,
) -> None:
    sp_tree = _get_sp_tree(layout)
    if sp_tree is None or not img_path.exists():
        return
    _, r_id = layout.part.get_or_add_image_part(str(img_path))
    sid = _next_shape_id(sp_tree)

    pic = etree.Element(f"{{{NS_P}}}pic")
    nv = etree.SubElement(pic, f"{{{NS_P}}}nvPicPr")
    etree.SubElement(nv, f"{{{NS_P}}}cNvPr", id=sid, name=f"{name}_{sid}")
    c_nv_pic = etree.SubElement(nv, f"{{{NS_P}}}cNvPicPr")
    etree.SubElement(c_nv_pic, f"{{{NS_A}}}picLocks", noChangeAspect="1")
    etree.SubElement(nv, f"{{{NS_P}}}nvPr")

    blip_fill = etree.SubElement(pic, f"{{{NS_P}}}blipFill")
    etree.SubElement(blip_fill, f"{{{NS_A}}}blip", {f"{{{NS_R}}}embed": r_id})
    stretch = etree.SubElement(blip_fill, f"{{{NS_A}}}stretch")
    etree.SubElement(stretch, f"{{{NS_A}}}fillRect")

    sp_pr = etree.SubElement(pic, f"{{{NS_P}}}spPr")
    xfrm = etree.SubElement(sp_pr, f"{{{NS_A}}}xfrm")
    etree.SubElement(xfrm, f"{{{NS_A}}}off", x=_emu(left), y=_emu(top))
    etree.SubElement(xfrm, f"{{{NS_A}}}ext", cx=_emu(width), cy=_emu(height))
    prst = etree.SubElement(sp_pr, f"{{{NS_A}}}prstGeom", prst="rect")
    etree.SubElement(prst, f"{{{NS_A}}}avLst")

    if insert_at_bottom:
        # 插在 <p:grpSpPr> 之后，确保水印位于所有占位符最底层
        sp_tree.insert(2, pic)
    else:
        sp_tree.append(pic)


def _add_layout_picture_fit(
    layout: Any,
    img_path: Path,
    left: float,
    top: float,
    max_w: float,
    max_h: float,
    name: str = "Pic",
    insert_at_bottom: bool = False,
) -> Tuple[float, float]:
    with Image.open(img_path) as im:
        iw, ih = im.size
    aspect = iw / max(1, ih)
    h = max_h
    w = h * aspect
    if w > max_w:
        w = max_w
        h = w / aspect
    y_offset = (max_h - h) / 2.0
    _add_layout_picture(layout, img_path, left, top + y_offset, w, h, name=name, insert_at_bottom=insert_at_bottom)
    return w, h


def _add_layout_text(
    layout: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_size: int = 10,
    color_hex: str = "#64748B",
    bold: bool = False,
) -> None:
    sp_tree = _get_sp_tree(layout)
    if sp_tree is None:
        return
    sid = _next_shape_id(sp_tree)
    sp = etree.SubElement(sp_tree, f"{{{NS_P}}}sp")
    nv = etree.SubElement(sp, f"{{{NS_P}}}nvSpPr")
    etree.SubElement(nv, f"{{{NS_P}}}cNvPr", id=sid, name=f"Text_{sid}")
    etree.SubElement(nv, f"{{{NS_P}}}cNvSpPr", txBox="1")
    etree.SubElement(nv, f"{{{NS_P}}}nvPr")

    sp_pr = etree.SubElement(sp, f"{{{NS_P}}}spPr")
    xfrm = etree.SubElement(sp_pr, f"{{{NS_A}}}xfrm")
    etree.SubElement(xfrm, f"{{{NS_A}}}off", x=_emu(left), y=_emu(top))
    etree.SubElement(xfrm, f"{{{NS_A}}}ext", cx=_emu(width), cy=_emu(height))
    prst = etree.SubElement(sp_pr, f"{{{NS_A}}}prstGeom", prst="rect")
    etree.SubElement(prst, f"{{{NS_A}}}avLst")
    etree.SubElement(sp_pr, f"{{{NS_A}}}noFill")

    tx_body = etree.SubElement(sp, f"{{{NS_P}}}txBody")
    etree.SubElement(tx_body, f"{{{NS_A}}}bodyPr", wrap="square", lIns="0", tIns="0", rIns="0", bIns="0")
    etree.SubElement(tx_body, f"{{{NS_A}}}lstStyle")
    p = etree.SubElement(tx_body, f"{{{NS_A}}}p")
    r = etree.SubElement(p, f"{{{NS_A}}}r")
    r_pr = etree.SubElement(r, f"{{{NS_A}}}rPr", lang="zh-CN", sz=str(int(round(font_size * 100))), b="1" if bold else "0")
    solid = etree.SubElement(r_pr, f"{{{NS_A}}}solidFill")
    etree.SubElement(solid, f"{{{NS_A}}}srgbClr", val=color_hex.lstrip("#").upper())
    etree.SubElement(r_pr, f"{{{NS_A}}}latin", typeface=FONT_MAIN)
    etree.SubElement(r_pr, f"{{{NS_A}}}ea", typeface=FONT_MAIN)
    t = etree.SubElement(r, f"{{{NS_A}}}t")
    t.text = text


def _add_layout_brand_header(layout: Any, ctx: RenderContext, left: float, top: float, height: float, compact: bool = False) -> None:
    has_sec = bool(ctx.clean_secondary_logo and ctx.clean_secondary_logo.exists())
    max_primary_w = (3.2 if has_sec else 3.8) if compact else (4.4 if has_sec else 5.8)

    cursor_x = left
    if ctx.clean_lockup and ctx.clean_lockup.exists():
        w_used, _ = _add_layout_picture_fit(layout, ctx.clean_lockup, cursor_x, top, max_primary_w, height, name="Lockup")
        cursor_x += w_used
    else:
        if ctx.clean_logo and ctx.clean_logo.exists():
            lw, _ = _add_layout_picture_fit(layout, ctx.clean_logo, cursor_x, top, height * 1.4, height, name="Logo")
            cursor_x += lw + (0.14 if compact else 0.20)

        if ctx.clean_wordmark and ctx.clean_wordmark.exists():
            if ctx.clean_logo and ctx.clean_logo.exists() and not compact:
                _add_layout_rect(layout, cursor_x - 0.10, top + height * 0.14, 0.015, height * 0.72, LINE_MUTED)
            wm_h = height * (0.76 if compact else 0.72)
            wm_top = top + (height - wm_h) / 2.0
            wm_w, _ = _add_layout_picture_fit(
                layout, ctx.clean_wordmark, cursor_x, wm_top, max(1.4, max_primary_w - (cursor_x - left)), wm_h, name="Wordmark"
            )
            cursor_x += wm_w
        else:
            if compact:
                _add_layout_text(layout, cursor_x, top + height * 0.22, 3.4, height * 0.6, ctx.full_org_display, font_size=10, color_hex=ctx.active_skin.text_muted, bold=True)
                cursor_x += 2.6
            else:
                if ctx.clean_logo and ctx.clean_logo.exists():
                    _add_layout_rect(layout, cursor_x - 0.10, top + height * 0.14, 0.015, height * 0.72, LINE_MUTED)
                _add_layout_text(layout, cursor_x, top + height * 0.10, 3.8, 0.38, ctx.full_org_display, font_size=17, color_hex=ctx.active_skin.highlight_primary, bold=True)
                _add_layout_text(layout, cursor_x, top + height * 0.56, 3.8, 0.26, ctx.org_name_en, font_size=9, color_hex=ctx.active_skin.text_muted)
                cursor_x += 3.6

    # 右侧自动衔接联名第二 Logo（院徽 / 实验室 / 合作单位）
    if has_sec and ctx.clean_secondary_logo is not None:
        gap = 0.16 if compact else 0.24
        _add_layout_rect(layout, cursor_x + gap * 0.48, top + height * 0.16, 0.015, height * 0.68, LINE_MUTED, name="CoLogoRule")
        sec_h = height * (0.86 if compact else 0.88)
        _add_layout_picture_fit(
            layout, ctx.clean_secondary_logo, cursor_x + gap, top + (height - sec_h) / 2.0, sec_h * 1.4, sec_h, name="SecondaryLogo"
        )


def _clear_layout_placeholders(layout: Any, keep_indices: tuple[int, ...] = ()) -> None:
    sp_tree = _get_sp_tree(layout)
    if sp_tree is None:
        return
    for ph in list(layout.placeholders):
        if ph.placeholder_format.idx not in keep_indices:
            sp_tree.remove(ph._element)


def _style_placeholder(
    ph: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    font_size: int,
    color_hex: str,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
) -> None:
    ph.left = Inches(left)
    ph.top = Inches(top)
    ph.width = Inches(width)
    ph.height = Inches(height)

    # 1. 同时写入底层 <a:lstStyle><a:lvl1pPr..lvl9pPr><a:defRPr>，严格遵循 ECMA-376 XSD 顺序
    # （defPPr?, lvl1pPr..lvl9pPr, extLst?），避免乱序导致 PowerPoint 打开报错，且确保任意层级列表均继承正确配色
    tx_body = ph._element.find(f"{{{NS_P}}}txBody")
    if tx_body is not None:
        lst_style = tx_body.find(f"{{{NS_A}}}lstStyle")
        if lst_style is None:
            lst_style = etree.Element(f"{{{NS_A}}}lstStyle")
            tx_body.insert(1, lst_style)
        # 保留 defPPr（若存在）与 extLst（若存在），清空全部旧 lvl1pPr..lvl9pPr 后按 1..9 严格顺序重建
        def_ppr = lst_style.find(f"{{{NS_A}}}defPPr")
        ext_lst = lst_style.find(f"{{{NS_A}}}extLst")
        for child in list(lst_style):
            lst_style.remove(child)
        if def_ppr is not None:
            lst_style.append(def_ppr)

        algn_map = {PP_ALIGN.LEFT: "l", PP_ALIGN.CENTER: "ctr", PP_ALIGN.RIGHT: "r"}
        size_deltas = {1: 0, 2: -2, 3: -3, 4: -4, 5: -4, 6: -4, 7: -4, 8: -4, 9: -4}
        for lvl_idx in range(1, 10):
            lvl_el = etree.SubElement(lst_style, f"{{{NS_A}}}lvl{lvl_idx}pPr", algn=algn_map.get(align, "l"))
            sz_pt = max(10, font_size + size_deltas[lvl_idx])
            def_rpr = etree.SubElement(
                lvl_el,
                f"{{{NS_A}}}defRPr",
                sz=str(int(round(sz_pt * 100))),
                b="1" if (bold and lvl_idx == 1) else "0",
            )
            solid = etree.SubElement(def_rpr, f"{{{NS_A}}}solidFill")
            etree.SubElement(solid, f"{{{NS_A}}}srgbClr", val=color_hex.lstrip("#").upper())
            etree.SubElement(def_rpr, f"{{{NS_A}}}latin", typeface=FONT_MAIN)
            etree.SubElement(def_rpr, f"{{{NS_A}}}ea", typeface=FONT_MAIN)

        if ext_lst is not None:
            lst_style.append(ext_lst)

    # 2. 同步设置现有段落属性
    if ph.has_text_frame and ph.text_frame.paragraphs:
        p = ph.text_frame.paragraphs[0]
        p.alignment = align
        p.font.name = FONT_MAIN
        p.font.size = Pt(font_size)
        p.font.bold = bold
        p.font.color.rgb = _rgb(color_hex)


def _decorate_content_layout_chrome(layout: Any, ctx: RenderContext) -> None:
    sk = ctx.active_skin
    _set_layout_solid_bg(layout, sk.canvas_bg)
    if ctx.motif_overlay and ctx.motif_overlay.exists():
        # 若为 16:9 全屏程序纹样则铺满，若为自定义单图灵魂符号（如专属植物/建筑线稿）则等比安放于左下角清晰可见（绝不拉伸变形）
        with Image.open(ctx.motif_overlay) as m_im:
            mw, mh = m_im.size
        if mw >= 1600 and abs((mw / max(1, mh)) - (16 / 9)) < 0.08:
            _add_layout_picture(layout, ctx.motif_overlay, 0.0, 0.0, 13.333, 7.5, name="MotifOverlay", insert_at_bottom=True)
        else:
            _add_layout_picture_fit(layout, ctx.motif_overlay, 0.15, 4.35, 3.6, 2.75, name="CustomMotifCorner", insert_at_bottom=True)
    wm_img = ctx.watermark_white if sk.is_dark else ctx.watermark_logo
    if wm_img and wm_img.exists():
        _add_layout_picture_fit(layout, wm_img, 10.55, 4.65, 3.6, 3.6, name="Watermark", insert_at_bottom=True)

    _add_layout_rect(layout, 0, 0, 13.333, sk.top_bar_height, sk.highlight_primary if sk.is_dark else ctx.colors["primary"], name="TopBar")
    if sk.double_top_rule:
        _add_layout_rect(layout, 0, sk.top_bar_height + 0.025, 13.333, 0.018, sk.gold_rule_hex, name="GovGoldRule")
    _add_layout_brand_header(layout, ctx, left=0.75, top=0.22, height=0.40, compact=True)
    _add_layout_rect(layout, 0.75, 0.74, 11.83, 0.01, sk.line_muted, name="HeaderRule")
    _add_layout_rect(layout, 0.75, 6.95, 11.83, 0.01, sk.line_muted, name="FooterRule")
    _add_layout_text(layout, 0.75, 7.04, 7.6, 0.26, f"{ctx.full_org_display}  ·  Official Presentation Template", font_size=9, color_hex=sk.text_muted)


def _configure_section_layout(layout: Any, ctx: RenderContext, name: str, bg_img: Optional[Path]) -> None:
    _set_layout_name(layout, name)
    if bg_img and bg_img.exists():
        _set_layout_image_bg(layout, bg_img)
    else:
        _set_layout_solid_bg(layout, ctx.colors["primary"])

    if ctx.watermark_white and ctx.watermark_white.exists():
        _add_layout_picture_fit(layout, ctx.watermark_white, -0.6, -0.6, 3.2, 3.2, name="WhiteWatermark", insert_at_bottom=True)

    _add_layout_rect(layout, 0.90, 3.55, 0.95, 0.05, ctx.colors["accent"], name="SectionAccentLine")
    _clear_layout_placeholders(layout, keep_indices=(0, 1))
    for ph in layout.placeholders:
        if ph.placeholder_format.idx == 0:
            # 宽度收紧至 5.2 英寸，确保所有白色主标题都稳稳落在左侧纯净深色区域，绝不压到右侧建筑上
            _style_placeholder(ph, 0.90, 3.82, 5.20, 1.35, font_size=34, color_hex="#FFFFFF", bold=True)
        elif ph.placeholder_format.idx == 1:
            _style_placeholder(ph, 0.90, 5.30, 5.20, 0.55, font_size=12, color_hex="#CBD5E1", bold=False)


def setup_master_layouts(ctx: RenderContext) -> None:
    """一次性改造 Presentation 底层的 11 个原生 Slide Layouts。"""
    sk = ctx.active_skin
    layouts = ctx.prs.slide_layouts

    # 0. 01_封面页
    l_cover = layouts[IDX_COVER]
    _set_layout_name(l_cover, "01_封面页")
    if ctx.cover_bg and ctx.cover_bg.exists():
        _set_layout_image_bg(l_cover, ctx.cover_bg)
    else:
        _set_layout_solid_bg(l_cover, sk.canvas_bg)
    _add_layout_rect(l_cover, 0, 0, 13.333, max(0.06, sk.top_bar_height), sk.highlight_primary if sk.is_dark else ctx.colors["primary"], name="CoverTopBar")
    if sk.double_top_rule:
        _add_layout_rect(l_cover, 0, max(0.06, sk.top_bar_height) + 0.025, 13.333, 0.02, sk.gold_rule_hex, name="CoverGovGoldRule")
    _add_layout_brand_header(l_cover, ctx, left=0.85, top=0.72, height=0.92, compact=False)
    if ctx.sub_org_name:
        _add_layout_text(l_cover, 0.85, 1.76, 5.4, 0.30, ctx.sub_org_name, font_size=12, color_hex=sk.highlight_secondary, bold=True)
    _add_layout_rect(l_cover, 0.85, 2.46, 0.75, 0.05, sk.highlight_accent, name="CoverAccentLine")
    if ctx.motto:
        _add_layout_text(l_cover, 1.74, 2.34, 4.4, 0.30, ctx.motto, font_size=11, color_hex=sk.highlight_primary, bold=True)
    _add_layout_rect(l_cover, 0.85, 6.08, 5.2, 0.012, sk.line_muted, name="CoverMetaRule")
    _clear_layout_placeholders(l_cover, keep_indices=(0, 1))
    for ph in l_cover.placeholders:
        if ph.placeholder_format.idx == 0:
            _style_placeholder(ph, 0.85, 2.74, 6.5, 1.55, font_size=38, color_hex=sk.text_primary, bold=True)
        elif ph.placeholder_format.idx == 1:
            _style_placeholder(ph, 0.85, 4.48, 5.8, 0.65, font_size=14, color_hex=sk.text_muted)

    # 1. 02_标准正文页
    l_std = layouts[IDX_CONTENT_STANDARD]
    _set_layout_name(l_std, "02_标准正文页")
    _decorate_content_layout_chrome(l_std, ctx)
    _clear_layout_placeholders(l_std, keep_indices=(0, 1))
    for ph in l_std.placeholders:
        if ph.placeholder_format.idx == 0:
            _style_placeholder(ph, 0.75, 0.92, 11.83, 0.56, font_size=24, color_hex=sk.text_primary, bold=True)
        elif ph.placeholder_format.idx == 1:
            _style_placeholder(ph, 0.75, 1.78, 11.83, 4.88, font_size=15, color_hex=sk.text_body)

    # 2/6/8. 三套不同风景背景的章节过渡页母版
    sec_bgs = ctx.section_bgs or []
    bg_a = sec_bgs[0] if len(sec_bgs) >= 1 else ctx.cover_bg
    bg_b = sec_bgs[1] if len(sec_bgs) >= 2 else bg_a
    bg_c = sec_bgs[2] if len(sec_bgs) >= 3 else (ctx.ending_bg or bg_b)

    _configure_section_layout(layouts[IDX_SECTION_A], ctx, "03_章节页_风景A", bg_a)
    _configure_section_layout(layouts[IDX_SECTION_B], ctx, "07_章节页_风景B", bg_b)
    _configure_section_layout(layouts[IDX_SECTION_C], ctx, "09_章节页_风景C", bg_c)

    # 3. 04_双栏正文页
    l_two = layouts[IDX_CONTENT_TWO_COL]
    _set_layout_name(l_two, "04_双栏正文页")
    _decorate_content_layout_chrome(l_two, ctx)
    _add_layout_rect(l_two, 6.66, 1.85, 0.012, 4.80, LINE_MUTED, name="MidRule")
    _clear_layout_placeholders(l_two, keep_indices=(0, 1, 2))
    for ph in l_two.placeholders:
        if ph.placeholder_format.idx == 0:
            _style_placeholder(ph, 0.75, 0.92, 11.83, 0.56, font_size=24, color_hex=sk.text_primary, bold=True)
        elif ph.placeholder_format.idx == 1:
            _style_placeholder(ph, 0.75, 1.85, 5.55, 4.80, font_size=14, color_hex=sk.text_body)
        elif ph.placeholder_format.idx == 2:
            _style_placeholder(ph, 7.03, 1.85, 5.55, 4.80, font_size=14, color_hex=sk.text_body)

    # 4. 05_对比正文页
    l_cmp = layouts[IDX_CONTENT_COMPARE]
    _set_layout_name(l_cmp, "05_对比正文页")
    _decorate_content_layout_chrome(l_cmp, ctx)
    _add_layout_rect(l_cmp, 0.75, 1.80, 5.55, 0.035, ctx.colors["primary"], name="CmpLeftBar")
    _add_layout_rect(l_cmp, 7.03, 1.80, 5.55, 0.035, ctx.colors["accent"], name="CmpRightBar")
    _clear_layout_placeholders(l_cmp, keep_indices=(0, 1, 2, 3, 4))
    for ph in l_cmp.placeholders:
        idx = ph.placeholder_format.idx
        if idx == 0:
            _style_placeholder(ph, 0.75, 0.92, 11.83, 0.56, font_size=24, color_hex=sk.text_primary, bold=True)
        elif idx == 1:
            _style_placeholder(ph, 0.75, 1.92, 5.55, 0.42, font_size=16, color_hex=ctx.colors["primary"], bold=True)
        elif idx == 2:
            _style_placeholder(ph, 0.75, 2.45, 5.55, 4.20, font_size=13, color_hex=sk.text_body)
        elif idx == 3:
            _style_placeholder(ph, 7.03, 1.92, 5.55, 0.42, font_size=16, color_hex=ctx.colors["accent"], bold=True)
        elif idx == 4:
            _style_placeholder(ph, 7.03, 2.45, 5.55, 4.20, font_size=13, color_hex=sk.text_body)

    # 5. 06_自由图文正文页
    l_free = layouts[IDX_CONTENT_FREE]
    _set_layout_name(l_free, "06_自由图文正文页")
    _decorate_content_layout_chrome(l_free, ctx)
    _clear_layout_placeholders(l_free, keep_indices=())

    # 7. 08_图文混排正文页
    l_cap = layouts[IDX_CONTENT_CAPTION]
    _set_layout_name(l_cap, "08_图文混排正文页")
    _decorate_content_layout_chrome(l_cap, ctx)
    _clear_layout_placeholders(l_cap, keep_indices=(0, 1, 2))
    for ph in l_cap.placeholders:
        idx = ph.placeholder_format.idx
        if idx == 0:
            _style_placeholder(ph, 0.75, 0.92, 11.83, 0.56, font_size=24, color_hex=sk.text_primary, bold=True)
        elif idx == 1:
            _style_placeholder(ph, 6.20, 1.85, 6.38, 4.80, font_size=13, color_hex=ctx.active_skin.text_muted)
        elif idx == 2:
            _style_placeholder(ph, 0.75, 1.85, 5.05, 4.80, font_size=13, color_hex=sk.text_body)

    # 9. 10_致谢封底页
    l_end = layouts[IDX_ENDING]
    _set_layout_name(l_end, "10_致谢封底页")
    end_bg = ctx.ending_bg or ctx.cover_bg
    if end_bg and end_bg.exists():
        _set_layout_image_bg(l_end, end_bg)
    else:
        _set_layout_solid_bg(l_end, sk.canvas_bg)
    _add_layout_rect(l_end, 0, 0, 13.333, max(0.06, sk.top_bar_height), sk.highlight_primary if sk.is_dark else ctx.colors["primary"], name="EndTopBar")
    if sk.double_top_rule:
        _add_layout_rect(l_end, 0, max(0.06, sk.top_bar_height) + 0.025, 13.333, 0.02, sk.gold_rule_hex, name="EndGovGoldRule")
    _add_layout_brand_header(l_end, ctx, left=0.85, top=1.40, height=0.95, compact=False)
    _add_layout_rect(l_end, 0.85, 4.65, 1.15, 0.045, sk.highlight_accent, name="EndAccentLine")
    _clear_layout_placeholders(l_end, keep_indices=())

    # 10. 11_纯净空白页
    l_blank = layouts[IDX_BLANK]
    _set_layout_name(l_blank, "11_纯净空白页")
    _set_layout_solid_bg(l_blank, sk.canvas_bg)
    _clear_layout_placeholders(l_blank, keep_indices=())


def _decorate_cinematic_content_chrome(layout: Any, ctx: RenderContext, pal: Any) -> None:
    """电影风格统一正文母版装饰：极简画布底色 + 左上品牌微标 + 极细标尺线 + 底部机构/校训页脚（全部锁死在母版层）。"""
    _set_layout_solid_bg(layout, pal.bg)

    # 左上极简眉标（微缩校徽 + 机构名，克制不抢主标题）
    cursor_x = 0.72
    if ctx.clean_logo and ctx.clean_logo.exists():
        lw, _ = _add_layout_picture_fit(layout, ctx.clean_logo, cursor_x, 0.34, 0.34, 0.30, name="CineHeaderLogo")
        cursor_x += lw + 0.12
    _add_layout_text(
        layout,
        cursor_x,
        0.38,
        6.5,
        0.24,
        f"{ctx.full_org_display}   /   {ctx.org_name_en}",
        font_size=9,
        color_hex=pal.text_muted,
        bold=False,
    )
    # 顶部极细标尺线
    _add_layout_rect(layout, 0.72, 0.78, 11.89, 0.012, pal.rule, name="CineTopRule")

    # 底部极细标尺线 + 机构/校训页脚
    _add_layout_rect(layout, 0.72, 6.72, 11.89, 0.012, pal.rule, name="CineFooterRule")
    tagline = ctx.motto if ctx.motto else ctx.org_name_en
    _add_layout_text(
        layout,
        0.72,
        6.85,
        8.5,
        0.24,
        f"{ctx.org_name}   |   {tagline}",
        font_size=8.5,
        color_hex=pal.text_muted,
    )


def setup_cinematic_master_layouts(
    ctx: RenderContext,
    pal: Any,
    cover_bg: Optional[Path] = None,
    section_bg: Optional[Path] = None,
) -> None:
    """
    为电影风格（style: 'cinematic'）注入完整的原生 Slide Layouts：
    - 用户在 PowerPoint / WPS 中直接按 Ctrl+M 或点击「新建幻灯片」，将自动生成带当前电影色彩基调、
      极简品牌眉标、极细标尺线与高对比度字体的统一正文页（Layout 1: 02_电影标准正文页）。
    - 点击「新建幻灯片 ▾」还可选双栏正文页、对比正文页、自由正文页、沉浸章节页、图文混排页、纯净画布页。
    """
    layouts = ctx.prs.slide_layouts

    # 0. 01_电影海报封面（Layout 0）
    l_cover = layouts[IDX_COVER]
    _set_layout_name(l_cover, "01_电影海报封面")
    if cover_bg and cover_bg.exists():
        _set_layout_image_bg(l_cover, cover_bg)
    else:
        _set_layout_solid_bg(l_cover, pal.bg)
    _clear_layout_placeholders(l_cover, keep_indices=(0, 1))
    for ph in l_cover.placeholders:
        if ph.placeholder_format.idx == 0:
            _style_placeholder(ph, 1.8, 2.95, 9.733, 1.35, font_size=38, color_hex=pal.text_main, bold=True, align=PP_ALIGN.CENTER)
        elif ph.placeholder_format.idx == 1:
            _style_placeholder(ph, 2.2, 4.55, 8.933, 0.55, font_size=13, color_hex=pal.text_body, align=PP_ALIGN.CENTER)

    # 1. 02_电影标准正文页（Layout 1 — PowerPoint 默认「新建幻灯片」主力版式！）
    l_std = layouts[IDX_CONTENT_STANDARD]
    _set_layout_name(l_std, "02_电影标准正文页")
    _decorate_cinematic_content_chrome(l_std, ctx, pal)
    _clear_layout_placeholders(l_std, keep_indices=(0, 1))
    for ph in l_std.placeholders:
        if ph.placeholder_format.idx == 0:
            _style_placeholder(ph, 0.72, 1.02, 11.89, 0.65, font_size=26, color_hex=pal.text_main, bold=True)
        elif ph.placeholder_format.idx == 1:
            _style_placeholder(ph, 0.72, 1.92, 11.89, 4.52, font_size=14, color_hex=pal.text_body)

    # 2. 03_电影沉浸章节页（Layout 2）
    l_sec = layouts[IDX_SECTION_A]
    _set_layout_name(l_sec, "03_电影沉浸章节页")
    if section_bg and section_bg.exists():
        _set_layout_image_bg(l_sec, section_bg)
    else:
        _set_layout_solid_bg(l_sec, pal.bg)
    _add_layout_rect(l_sec, 0.72, 6.72, 4.2, 0.012, pal.rule, name="CineSecFooterRule")
    _clear_layout_placeholders(l_sec, keep_indices=(0, 1))
    for ph in l_sec.placeholders:
        if ph.placeholder_format.idx == 0:
            _style_placeholder(ph, 0.72, 2.15, 5.4, 1.20, font_size=30, color_hex=pal.text_main, bold=True)
        elif ph.placeholder_format.idx == 1:
            _style_placeholder(ph, 0.72, 3.50, 5.2, 1.65, font_size=13, color_hex=pal.text_body)

    # 3. 04_电影双栏正文页（Layout 3）
    l_two = layouts[IDX_CONTENT_TWO_COL]
    _set_layout_name(l_two, "04_电影双栏正文页")
    _decorate_cinematic_content_chrome(l_two, ctx, pal)
    _add_layout_rect(l_two, 6.66, 1.96, 0.012, 4.46, pal.rule, name="CineMidRule")
    _clear_layout_placeholders(l_two, keep_indices=(0, 1, 2))
    for ph in l_two.placeholders:
        if ph.placeholder_format.idx == 0:
            _style_placeholder(ph, 0.72, 1.02, 11.89, 0.65, font_size=26, color_hex=pal.text_main, bold=True)
        elif ph.placeholder_format.idx == 1:
            _style_placeholder(ph, 0.72, 1.96, 5.58, 4.48, font_size=13, color_hex=pal.text_body)
        elif ph.placeholder_format.idx == 2:
            _style_placeholder(ph, 7.03, 1.96, 5.58, 4.48, font_size=13, color_hex=pal.text_body)

    # 4. 05_电影对比正文页（Layout 4）
    l_cmp = layouts[IDX_CONTENT_COMPARE]
    _set_layout_name(l_cmp, "05_电影对比正文页")
    _decorate_cinematic_content_chrome(l_cmp, ctx, pal)
    _add_layout_rect(l_cmp, 0.72, 1.88, 5.58, 0.025, pal.text_main, name="CineCmpLeftRule")
    _add_layout_rect(l_cmp, 7.03, 1.88, 5.58, 0.025, pal.text_muted, name="CineCmpRightRule")
    _clear_layout_placeholders(l_cmp, keep_indices=(0, 1, 2, 3, 4))
    for ph in l_cmp.placeholders:
        idx = ph.placeholder_format.idx
        if idx == 0:
            _style_placeholder(ph, 0.72, 1.02, 11.89, 0.65, font_size=26, color_hex=pal.text_main, bold=True)
        elif idx == 1:
            _style_placeholder(ph, 0.72, 2.02, 5.58, 0.42, font_size=16, color_hex=pal.text_main, bold=True)
        elif idx == 2:
            _style_placeholder(ph, 0.72, 2.54, 5.58, 3.90, font_size=13, color_hex=pal.text_body)
        elif idx == 3:
            _style_placeholder(ph, 7.03, 2.02, 5.58, 0.42, font_size=16, color_hex=pal.text_main, bold=True)
        elif idx == 4:
            _style_placeholder(ph, 7.03, 2.54, 5.58, 3.90, font_size=13, color_hex=pal.text_body)

    # 5. 06_电影自由正文页（Layout 5 — 保留标题与眉标页脚，下方全开放）
    l_free = layouts[IDX_CONTENT_FREE]
    _set_layout_name(l_free, "06_电影自由正文页")
    _decorate_cinematic_content_chrome(l_free, ctx, pal)
    _clear_layout_placeholders(l_free, keep_indices=(0,))
    for ph in l_free.placeholders:
        if ph.placeholder_format.idx == 0:
            _style_placeholder(ph, 0.72, 1.02, 11.89, 0.65, font_size=26, color_hex=pal.text_main, bold=True)

    # 6. 07_电影纯色画布页（Layout 6 — 供全出血摄影大片页使用，底色已设为 pal.bg）
    l_canvas = layouts[6]
    _set_layout_name(l_canvas, "07_电影纯色画布页")
    _set_layout_solid_bg(l_canvas, pal.bg)
    _clear_layout_placeholders(l_canvas, keep_indices=())

    # 7. 08_电影图文混排页（Layout 7）
    l_cap = layouts[IDX_CONTENT_CAPTION]
    _set_layout_name(l_cap, "08_电影图文混排页")
    _decorate_cinematic_content_chrome(l_cap, ctx, pal)
    _clear_layout_placeholders(l_cap, keep_indices=(0, 1, 2))
    for ph in l_cap.placeholders:
        idx = ph.placeholder_format.idx
        if idx == 0:
            _style_placeholder(ph, 0.72, 1.02, 11.89, 0.65, font_size=26, color_hex=pal.text_main, bold=True)
        elif idx == 1:
            _style_placeholder(ph, 6.20, 1.92, 6.41, 4.52, font_size=13, color_hex=pal.text_muted)
        elif idx == 2:
            _style_placeholder(ph, 0.72, 1.92, 5.10, 4.52, font_size=13, color_hex=pal.text_body)

    # 其余备用版式（8/9/10）也统一刷上电影主题底色，避免新建时出现白底
    for extra_idx, extra_name in [(8, "09_电影备用画布A"), (9, "10_电影备用画布B"), (10, "11_电影纯净空白页")]:
        if extra_idx < len(layouts):
            _set_layout_name(layouts[extra_idx], extra_name)
            _set_layout_solid_bg(layouts[extra_idx], pal.bg)
            _clear_layout_placeholders(layouts[extra_idx], keep_indices=())

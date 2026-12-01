"""
共享极简编辑风绘制原语与页眉/页脚母版骨架。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from color_engine import hex_to_rgb
from layouts.scenarios import ScenarioPack, get_scenario
from layouts.skins import StyleSkin, get_skin
from ooxml_effects import set_line_alpha

FONT_MAIN = "Noto Sans SC"
CANVAS_LIGHT = "#FAFBFD"
LINE_MUTED = "#D9E1EC"
TEXT_MUTED = "#475569"
TOTAL_SLIDES = 17


@dataclass
class RenderContext:
    prs: Presentation
    org_name: str
    org_name_en: str
    colors: Dict[str, str]
    skin: Optional[StyleSkin] = None
    scenario: Optional[ScenarioPack] = None
    topic: str = ""
    sub_org_name: str = ""
    motto: str = ""
    report_date: str = ""
    contact_email: str = ""
    website: str = ""
    clean_logo: Optional[Path] = None
    clean_secondary_logo: Optional[Path] = None
    clean_wordmark: Optional[Path] = None
    clean_lockup: Optional[Path] = None
    watermark_logo: Optional[Path] = None
    watermark_white: Optional[Path] = None
    motif_overlay: Optional[Path] = None
    cover_bg: Optional[Path] = None
    section_bgs: List[Path] = field(default_factory=list)
    ending_bg: Optional[Path] = None
    gallery_photos: List[Path] = field(default_factory=list)

    def __post_init__(self) -> None:
        if self.skin is None:
            self.skin = get_skin("academic", self.colors)
        if self.scenario is None:
            self.scenario = get_scenario("general", self.topic)

    @property
    def active_skin(self) -> StyleSkin:
        assert self.skin is not None
        return self.skin

    @property
    def active_scenario(self) -> ScenarioPack:
        assert self.scenario is not None
        return self.scenario

    @property
    def full_org_display(self) -> str:
        return f"{self.org_name} · {self.sub_org_name}" if self.sub_org_name else self.org_name


def rgb(hex_color: str) -> RGBColor:
    return RGBColor(*hex_to_rgb(hex_color))


def set_solid_bg(slide: Any, hex_color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_color)


def add_full_bg(slide: Any, prs: Presentation, img_path: Path) -> None:
    slide.shapes.add_picture(str(img_path), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)


def add_hairline(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    color_hex: str,
) -> Any:
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    bar.fill.solid()
    bar.fill.fore_color.rgb = rgb(color_hex)
    bar.line.fill.background()
    return bar


def add_text(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_size: int = 14,
    color_hex: str = "#162032",
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    line_spacing: float = 1.32,
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = v_anchor
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)

    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = align
        p.line_spacing = line_spacing
        p.font.name = FONT_MAIN
        p.font.size = Pt(font_size)
        p.font.bold = bold
        p.font.color.rgb = rgb(color_hex)
    return tb


def add_picture_fit(slide: Any, img_path: Path, left: float, top: float, max_w: float, max_h: float) -> Tuple[float, float]:
    with Image.open(img_path) as im:
        iw, ih = im.size
    aspect = iw / max(1, ih)
    h = max_h
    w = h * aspect
    if w > max_w:
        w = max_w
        h = w / aspect
    y_offset = (max_h - h) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(left), Inches(top + y_offset), width=Inches(w), height=Inches(h))
    return w, h


def add_brand_header(
    slide: Any,
    ctx: RenderContext,
    left: float,
    top: float,
    height: float,
    compact: bool = False,
) -> None:
    """三级无框品牌标识（支持双 Logo 联名）：官方组合图 > 校徽+公开书法校名 > 校徽+文字兜底，右侧自动衔接联名院徽/实验室 Logo。"""
    has_sec = bool(ctx.clean_secondary_logo and ctx.clean_secondary_logo.exists())
    max_primary_w = (3.2 if has_sec else 3.8) if compact else (4.4 if has_sec else 5.8)

    cursor_x = left
    if ctx.clean_lockup and ctx.clean_lockup.exists():
        w_used, _ = add_picture_fit(slide, ctx.clean_lockup, cursor_x, top, max_w=max_primary_w, max_h=height)
        cursor_x += w_used
    else:
        if ctx.clean_logo and ctx.clean_logo.exists():
            lw, _ = add_picture_fit(slide, ctx.clean_logo, cursor_x, top, max_w=height * 1.4, max_h=height)
            cursor_x += lw + (0.14 if compact else 0.20)

        if ctx.clean_wordmark and ctx.clean_wordmark.exists():
            if ctx.clean_logo and ctx.clean_logo.exists() and not compact:
                add_hairline(slide, cursor_x - 0.10, top + height * 0.14, 0.015, height * 0.72, LINE_MUTED)
            wm_h = height * (0.76 if compact else 0.72)
            wm_top = top + (height - wm_h) / 2.0
            wm_w, _ = add_picture_fit(
                slide, ctx.clean_wordmark, cursor_x, wm_top, max_w=max(1.4, max_primary_w - (cursor_x - left)), max_h=wm_h
            )
            cursor_x += wm_w
        else:
            if compact:
                add_text(slide, cursor_x, top + height * 0.15, 3.2, height * 0.7, ctx.full_org_display, font_size=10, color_hex=ctx.active_skin.text_muted, bold=True)
                cursor_x += 2.6
            else:
                if ctx.clean_logo and ctx.clean_logo.exists():
                    add_hairline(slide, cursor_x - 0.10, top + height * 0.14, 0.015, height * 0.72, LINE_MUTED)
                add_text(slide, cursor_x, top + height * 0.10, 3.8, 0.38, ctx.full_org_display, font_size=17, color_hex=ctx.active_skin.highlight_primary, bold=True)
                add_text(slide, cursor_x, top + height * 0.56, 3.8, 0.26, ctx.org_name_en, font_size=9, color_hex=ctx.active_skin.text_muted)
                cursor_x += 3.6

    # 右侧自动衔接联名第二 Logo（院徽 / 实验室 / 合作单位）
    if has_sec and ctx.clean_secondary_logo is not None:
        gap = 0.16 if compact else 0.24
        add_hairline(slide, cursor_x + gap * 0.48, top + height * 0.16, 0.015, height * 0.68, LINE_MUTED)
        sec_h = height * (0.86 if compact else 0.88)
        add_picture_fit(slide, ctx.clean_secondary_logo, cursor_x + gap, top + (height - sec_h) / 2.0, max_w=sec_h * 1.4, max_h=sec_h)


def add_editorial_frame(
    slide: Any,
    ctx: RenderContext,
    section_label: str,
    title: str,
    subtitle: str,
    page_num: int,
) -> None:
    """
    基于母版 06_自由图文正文页 的内页标题/页码填充（自动适配当前 StyleSkin 亮/暗配色）。
    """
    sk = ctx.active_skin
    add_text(
        slide,
        8.2,
        0.31,
        4.38,
        0.28,
        section_label.upper(),
        font_size=9,
        color_hex=sk.highlight_secondary,
        bold=True,
        align=PP_ALIGN.RIGHT,
    )
    add_text(slide, 0.75, 0.92, 11.83, 0.48, title, font_size=24, color_hex=sk.text_primary, bold=True)
    add_text(slide, 0.75, 1.44, 11.2, 0.30, subtitle, font_size=11, color_hex=sk.text_muted)
    add_text(
        slide,
        11.4,
        7.04,
        1.18,
        0.26,
        f"{page_num:02d} / {TOTAL_SLIDES:02d}",
        font_size=10,
        color_hex=sk.highlight_primary,
        bold=True,
        align=PP_ALIGN.RIGHT,
    )


def add_outlined_box(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_hex: str = "#F1F5F9",
    border_hex: str = "#CBD5E1",
) -> Any:
    box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    box.fill.solid()
    box.fill.fore_color.rgb = rgb(fill_hex)
    set_line_alpha(box, border_hex, width_pt=0.85, alpha_pct=100)
    return box


def add_module_panel(
    slide: Any,
    ctx: RenderContext,
    left: float,
    top: float,
    width: float,
    height: float,
    accent_top_hex: Optional[str] = None,
) -> Any:
    """
    清晰克制的正文模块容器：
    利用 surface_bg 与 canvas_bg 的柔和色差 + 清晰 0.85pt 边界线 + 可选顶部主题细色条，
    让所有正文板块在亮色/暗黑/政务皮肤下都边界清晰、结构分明且不显臃肿。
    """
    sk = ctx.active_skin
    panel = add_outlined_box(slide, left, top, width, height, fill_hex=sk.surface_bg, border_hex=sk.line_muted)
    if accent_top_hex:
        add_hairline(slide, left, top, width, 0.045, accent_top_hex)
    return panel

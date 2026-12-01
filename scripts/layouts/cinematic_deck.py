"""
电影级全出血画册风布局引擎（style: "cinematic" — 与 17 页标准风格完全并列）
支持 6 种内置通用色彩基调（cinematic_tone）：
- auto     : 根据当前机构主色自动压暗生成专属深邃电影基调
- obsidian : 曜石纯黑（经典暗黑大片）
- navy     : 深海午夜蓝（高校/海洋/科研发布会）
- forest   : 幽林松墨绿（环保/生态/生命科学）
- crimson  : 深邃暗绛红（政务/文化/庆典）
- ivory    : 宣纸亮白画册风（白天投影仪同样高级的亮色电影画册）

10 页电影大片级构图节奏：
  01. 居中电影海报封面 (Hero Centered)
  02. 全出血沉浸左文右景 (Full-Bleed Editorial)
  03. 纯色左栏超大数字 KPI + 右侧 60% 全出血大图 (Split Big Numbers)
  04. 左侧文字 + 极简无竖线横线参数表 + 右侧暗融/羽化大图 (Minimal Spec Lines)
  05. 左侧 58% 全出血大图 + 右侧 42% 单色原生柱状图 (Left Photo + Right Mono Chart)
  06. 全出血大图 + 左侧要点 + 底部实心圆环百分比徽章 (Circle KPI Badges)
  07. 全出血大图 + 右对齐编年/业务要点流 (Right-Aligned Overlay)
  08. 左栏（带极简细框胶囊标）+ 右侧双竖图画廊 (Dual Vertical Editorial Gallery)
  09. 窄左栏 + 65% 满幅震撼实景特写 (Narrow Text + Wide Visual)
  10. 电影海报级居中致谢封底 (Cinematic Ending)
"""

from __future__ import annotations

import colorsys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional

from PIL import Image
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from color_engine import hex_to_rgb, rgb_to_hex
from image_processor import crop_to_aspect
from layouts.primitives import FONT_MAIN, RenderContext, add_picture_fit
from ooxml_effects import set_corner_radius, set_line_alpha


@dataclass(frozen=True)
class CinematicPalette:
    name: str
    is_dark: bool
    bg: str             # 主画布底色 & 羽化基底色
    text_main: str      # 主标题与大数字色
    text_body: str      # 正文段落色
    text_muted: str     # 页脚与辅助说明色
    rule: str           # 极细 0.5pt 标尺线色
    badge_bg: str       # 百分比圆形徽章底色
    badge_fg: str       # 百分比圆形徽章文字色
    chart_s1: str       # 原生柱状图系列 1（克制主色/纯白）
    chart_s2: str       # 原生柱状图系列 2（克制次色/银灰）


def get_cinematic_palette(tone: str, org_colors: Dict[str, str]) -> CinematicPalette:
    if tone == "ivory":
        return CinematicPalette(
            name="ivory",
            is_dark=False,
            bg="#F6F4EF",
            text_main="#14171D",
            text_body="#374151",
            text_muted="#5B6472",
            rule="#C9C3B8",
            badge_bg=org_colors["primary"],
            badge_fg="#FFFFFF",
            chart_s1=org_colors["primary"],
            chart_s2="#9CA3AF",
        )
    if tone == "navy":
        return CinematicPalette(
            name="navy",
            is_dark=True,
            bg="#0A1628",
            text_main="#FFFFFF",
            text_body="#D6E0EE",
            text_muted="#94A8C4",
            rule="#243857",
            badge_bg="#FFFFFF",
            badge_fg="#0A1628",
            chart_s1="#E2ECFA",
            chart_s2="#5C799E",
        )
    if tone == "forest":
        return CinematicPalette(
            name="forest",
            is_dark=True,
            bg="#0A1D16",
            text_main="#FFFFFF",
            text_body="#D0E3DA",
            text_muted="#8EB0A0",
            rule="#1F3E32",
            badge_bg="#FFFFFF",
            badge_fg="#0A1D16",
            chart_s1="#DCF2E8",
            chart_s2="#548270",
        )
    if tone == "crimson":
        return CinematicPalette(
            name="crimson",
            is_dark=True,
            bg="#1D0B0F",
            text_main="#FFFFFF",
            text_body="#EAD9DC",
            text_muted="#B8989F",
            rule="#47232B",
            badge_bg="#FFFFFF",
            badge_fg="#1D0B0F",
            chart_s1="#F5E6E8",
            chart_s2="#8C5963",
        )
    if tone == "auto":
        # 自动基于机构主色派生极深邃的电影暗室色调（L=0.09, S=0.45）
        r, g, b = (c / 255.0 for c in hex_to_rgb(org_colors["primary"]))
        h, _, s = colorsys.rgb_to_hls(r, g, b)
        dr, dg, db = colorsys.hls_to_rgb(h, 0.09, min(0.48, max(0.22, s * 0.72)))
        rr, rg, rb = colorsys.hls_to_rgb(h, 0.24, min(0.35, s * 0.55))
        s2r, s2g, s2b = colorsys.hls_to_rgb(h, 0.48, min(0.32, s * 0.50))
        bg_hex = rgb_to_hex((round(dr * 255), round(dg * 255), round(db * 255)))
        rule_hex = rgb_to_hex((round(rr * 255), round(rg * 255), round(rb * 255)))
        s2_hex = rgb_to_hex((round(s2r * 255), round(s2g * 255), round(s2b * 255)))
        return CinematicPalette(
            name="auto",
            is_dark=True,
            bg=bg_hex,
            text_main="#FFFFFF",
            text_body="#D8E0EA",
            text_muted="#9BA9BC",
            rule=rule_hex,
            badge_bg="#FFFFFF",
            badge_fg=bg_hex,
            chart_s1="#F1F5F9",
            chart_s2=s2_hex,
        )

    # 默认 obsidian 曜石纯黑
    return CinematicPalette(
        name="obsidian",
        is_dark=True,
        bg="#0B0D10",
        text_main="#FFFFFF",
        text_body="#D1D5DB",
        text_muted="#9CA3AF",
        rule="#374151",
        badge_bg="#FFFFFF",
        badge_fg="#0B0D10",
        chart_s1="#FFFFFF",
        chart_s2="#6B7280",
    )


def _rgb(hex_c: str) -> RGBColor:
    return RGBColor(*hex_to_rgb(hex_c))


def _set_bg(slide: Any, hex_c: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(hex_c)


def _add_rect(slide: Any, l: float, t: float, w: float, h: float, hex_c: str) -> Any:
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = _rgb(hex_c)
    sh.line.fill.background()
    return sh


def _add_text(
    slide: Any,
    l: float,
    t: float,
    w: float,
    h: float,
    text: str,
    size: float = 13,
    color: str = "#D1D5DB",
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    line_spacing: float = 1.35,
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = v_anchor
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = align
        p.line_spacing = line_spacing
        p.font.name = FONT_MAIN
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = _rgb(color)
    return tb


def _make_cinematic_photo(
    src_path: Path,
    out_path: Path,
    pal: CinematicPalette,
    mode: str = "vignette",
    size: tuple[int, int] = (1920, 1080),
) -> Path:
    """将全出血实景图平滑融入当前电影基调色 pal.bg（支持任意深色基调或亮白宣纸基调）。"""
    w, h = size
    base = crop_to_aspect(src_path, target_size=size).convert("RGBA")
    br, bg, bb = hex_to_rgb(pal.bg)

    if mode == "vignette":
        line = Image.new("RGBA", (1, h))
        px = []
        for y in range(h):
            t = y / max(1, h - 1)
            edge = abs(t - 0.5) * 2.0
            # 亮白模式下中间更通透、上下柔和白雾；深色模式下经典上下电影暗角
            if pal.is_dark:
                alpha = int(105 + 140 * (edge**1.5))
            else:
                alpha = int(175 + 75 * (edge**1.4))
            px.append((br, bg, bb, min(248, alpha)))
        line.putdata(px)
        overlay = line.resize((w, h), Image.Resampling.BILINEAR)
    elif mode == "fade_left":
        line = Image.new("RGBA", (w, 1))
        px = []
        for x in range(w):
            t = x / max(1, w - 1)
            if t <= 0.34:
                alpha = 248 if not pal.is_dark else 238
            elif t >= 0.72:
                alpha = 18 if not pal.is_dark else 38
            else:
                u = (t - 0.34) / 0.38
                smooth = u * u * (3 - 2 * u)
                hi = 248 if not pal.is_dark else 238
                lo = 18 if not pal.is_dark else 38
                alpha = int(hi * (1 - smooth) + lo * smooth)
            px.append((br, bg, bb, alpha))
        line.putdata(px)
        overlay = line.resize((w, h), Image.Resampling.BILINEAR)
    elif mode == "fade_right":
        line = Image.new("RGBA", (w, 1))
        px = []
        for x in range(w):
            t = x / max(1, w - 1)
            if t <= 0.30:
                alpha = 18 if not pal.is_dark else 36
            elif t >= 0.66:
                alpha = 248 if not pal.is_dark else 238
            else:
                u = (t - 0.30) / 0.36
                smooth = u * u * (3 - 2 * u)
                lo = 18 if not pal.is_dark else 36
                hi = 248 if not pal.is_dark else 238
                alpha = int(lo * (1 - smooth) + hi * smooth)
            px.append((br, bg, bb, alpha))
        line.putdata(px)
        overlay = line.resize((w, h), Image.Resampling.BILINEAR)
    else:
        overlay = Image.new("RGBA", (w, h), (br, bg, bb, 24))

    composed = Image.alpha_composite(base, overlay).convert("RGB")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    composed.save(out_path, quality=94)
    return out_path


def _add_cinematic_footer(slide: Any, ctx: RenderContext, pal: CinematicPalette, rule_width: float = 4.2) -> None:
    _add_rect(slide, 0.72, 6.72, rule_width, 0.012, pal.rule)
    cursor_x = 0.72
    if ctx.clean_logo and ctx.clean_logo.exists():
        lw, _ = add_picture_fit(slide, ctx.clean_logo, cursor_x, 6.84, max_w=0.32, max_h=0.28)
        cursor_x += lw + 0.10
    tagline = ctx.motto if ctx.motto else ctx.org_name_en
    _add_text(slide, cursor_x, 6.86, 5.8, 0.24, f"{ctx.org_name}   |   {tagline}", size=8.5, color=pal.text_muted)


def _add_centered_brand(slide: Any, ctx: RenderContext, pal: CinematicPalette, top: float, height: float = 0.85) -> None:
    if ctx.clean_wordmark and ctx.clean_wordmark.exists():
        with Image.open(ctx.clean_wordmark) as im:
            wm_ratio = im.width / max(1, im.height)
        wm_h = height * 0.78
        wm_w = min(3.8, wm_h * wm_ratio)
        logo_w = height if (ctx.clean_logo and ctx.clean_logo.exists()) else 0.0
        gap = 0.24 if logo_w > 0 else 0.0
        total_w = logo_w + gap + wm_w
        start_x = (13.333 - total_w) / 2.0
        if ctx.clean_logo and ctx.clean_logo.exists():
            add_picture_fit(slide, ctx.clean_logo, start_x, top, max_w=height * 1.2, max_h=height)
        add_picture_fit(slide, ctx.clean_wordmark, start_x + logo_w + gap, top + (height - wm_h) / 2.0, max_w=wm_w, max_h=wm_h)
    elif ctx.clean_logo and ctx.clean_logo.exists():
        add_picture_fit(slide, ctx.clean_logo, (13.333 - height) / 2.0, top, max_w=height * 1.2, max_h=height)
    else:
        _add_text(slide, 2.0, top, 9.333, height, ctx.org_name, size=36, color=pal.text_main, bold=True, align=PP_ALIGN.CENTER)


def build_cinematic_deck(
    ctx: RenderContext,
    raw_photos: List[Path],
    output_path: Path,
    tone: str = "auto",
) -> None:
    """构建 10 页电影级全出血画册风 PPT（支持 6 种色彩基调）。"""
    prs = ctx.prs
    blank = prs.slide_layouts[6]
    sc = ctx.active_scenario
    pal = get_cinematic_palette(tone, ctx.colors)

    def pick(idx: int) -> Optional[Path]:
        return raw_photos[idx % len(raw_photos)] if raw_photos else None

    with tempfile.TemporaryDirectory(prefix="cinematic_") as tmp:
        td = Path(tmp)

        # 01. 居中电影海报封面
        s1 = prs.slides.add_slide(blank)
        _set_bg(s1, pal.bg)
        p0 = pick(0)
        if p0:
            bg1 = _make_cinematic_photo(p0, td / "s1.jpg", pal, mode="vignette")
            s1.shapes.add_picture(str(bg1), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_centered_brand(s1, ctx, pal, top=1.65, height=0.92)
        _add_text(s1, 1.8, 2.95, 9.733, 1.35, sc.cover_title, size=38, color=pal.text_main, bold=True, align=PP_ALIGN.CENTER, line_spacing=1.22)
        motto_line = f'"{ctx.motto}"' if ctx.motto else f'"{ctx.org_name_en}"'
        _add_text(s1, 2.2, 4.55, 8.933, 0.42, motto_line, size=12, color=pal.text_body, align=PP_ALIGN.CENTER)
        _add_text(s1, 2.2, 5.08, 8.933, 0.55, f"{ctx.full_org_display}   ·   {sc.cover_meta_prefix}   ·   2026.12", size=10.5, color=pal.text_muted, align=PP_ALIGN.CENTER)

        # 02. 全出血左文右景沉浸页
        s2 = prs.slides.add_slide(blank)
        _set_bg(s2, pal.bg)
        p1 = pick(1)
        if p1:
            bg2 = _make_cinematic_photo(p1, td / "s2.jpg", pal, mode="fade_left")
            s2.shapes.add_picture(str(bg2), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s2, 0.72, 2.05, 5.4, 0.65, f'"{sc.sec1_title}"', size=24, color=pal.text_main, bold=True)
        _add_text(
            s2, 0.72, 2.88, 5.2, 2.30,
            "以极具呼吸感的全出血实景大图作为叙事背景，彻底抛弃繁杂的装饰线条与色块盒子。\n\n"
            "左侧平滑融入主题基调保证文字极高可读性，右侧完整保留标志性建筑与光影纵深，呈现电影发布会级的沉浸体验。",
            size=13, color=pal.text_body, line_spacing=1.60,
        )
        _add_cinematic_footer(s2, ctx, pal)

        # 03. 左栏超大数字 KPI + 右侧 60% 全出血大图
        s3 = prs.slides.add_slide(blank)
        _set_bg(s3, pal.bg)
        p2 = pick(2)
        if p2:
            rp = td / "s3_right.jpg"
            crop_to_aspect(p2, target_size=(1152, 1080)).save(rp, quality=94)
            s3.shapes.add_picture(str(rp), Inches(5.333), Inches(0), width=Inches(8.0), height=Inches(7.5))

        _add_text(s3, 0.72, 1.05, 4.1, 0.45, "MISSION & KEY SCALE", size=17, color=pal.text_main, bold=True)
        _add_text(s3, 0.72, 1.65, 4.1, 1.35, "聚焦核心学科与业务使命，以硬核量化成果定义行业标杆。左侧极简留白与右侧满幅高清实景形成极强视觉张力。", size=11.5, color=pal.text_muted, line_spacing=1.55)
        _add_text(s3, 0.72, 3.35, 2.2, 0.72, "200+", size=44, color=pal.text_main, bold=True)
        _add_text(s3, 2.65, 3.66, 1.8, 0.34, "projects", size=11, color=pal.text_muted)
        _add_text(s3, 0.72, 4.12, 4.0, 0.30, "CORE RESEARCH & DELIVERABLES", size=9.5, color=pal.text_body)

        _add_text(s3, 0.72, 4.78, 2.4, 0.72, "6000", size=44, color=pal.text_main, bold=True)
        _add_text(s3, 2.78, 5.08, 1.8, 0.34, "samples", size=11, color=pal.text_muted)
        _add_text(s3, 0.72, 5.55, 4.0, 0.30, "HIGH-PRECISION DATASET COVERAGE", size=9.5, color=pal.text_body)
        _add_cinematic_footer(s3, ctx, pal, rule_width=4.0)

        # 04. 左侧文字 + 极简无竖线横线参数表 + 右侧羽化大图
        s4 = prs.slides.add_slide(blank)
        _set_bg(s4, pal.bg)
        p3 = pick(3)
        if p3:
            bg4 = _make_cinematic_photo(p3, td / "s4.jpg", pal, mode="fade_left")
            s4.shapes.add_picture(str(bg4), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s4, 0.72, 1.45, 5.8, 0.45, f"{ctx.org_name}  |  SYSTEM ARCHITECTURE", size=17, color=pal.text_main, bold=True)
        _add_text(s4, 0.72, 2.05, 5.6, 1.60, "将复杂的系统参数或实验对照精炼为极简的三行横线规格表（仅保留极细水平线、零竖线、零背景色块），保持极高辨识度与专业高级感。", size=12, color=pal.text_body, line_spacing=1.55)
        specs = [
            ("PHASE-01", "底层架构搭建与多源标准数据接入，效率提升 3.2x"),
            ("PHASE-02", "核心算法模型验证与跨场景鲁棒性评估，达标率 96.8%"),
            ("PHASE-03", "全流程自动化质检闭环与规模化推广部署"),
        ]
        for idx, (code, desc) in enumerate(specs):
            y = 4.15 + idx * 0.64
            _add_rect(s4, 0.72, y, 5.8, 0.012, pal.rule)
            _add_text(s4, 0.72, y + 0.16, 1.4, 0.34, code, size=10.5, color=pal.text_main, bold=True)
            _add_text(s4, 2.15, y + 0.16, 4.35, 0.34, desc, size=10.5, color=pal.text_body, align=PP_ALIGN.RIGHT)
        _add_rect(s4, 0.72, 4.15 + 3 * 0.64, 5.8, 0.012, pal.rule)
        _add_cinematic_footer(s4, ctx, pal, rule_width=5.8)

        # 05. 左侧 58% 全出血大图 + 右侧 42% 单色原生柱状图
        s5 = prs.slides.add_slide(blank)
        _set_bg(s5, pal.bg)
        if p0:
            lp = td / "s5_left.jpg"
            crop_to_aspect(p0, target_size=(1114, 1080)).save(lp, quality=94)
            s5.shapes.add_picture(str(lp), Inches(0), Inches(0), width=Inches(7.733), height=Inches(7.5))

        _add_text(s5, 8.28, 1.00, 4.35, 0.45, "QUANTITATIVE PERFORMANCE", size=17, color=pal.text_main, bold=True)
        _add_text(s5, 8.28, 1.58, 4.35, 1.45, "极简单色原生柱状图：告别五颜六色的默认图表配色，让量化趋势与左侧实景大片融为统一的画册级高级审美。", size=11.5, color=pal.text_muted, line_spacing=1.55)

        chart_data = CategoryChartData()
        chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
        chart_data.add_series("本项方案", (4.3, 4.8, 5.1, 5.8))
        chart_data.add_series("行业基线", (2.4, 2.8, 3.0, 3.2))
        chart_shape = s5.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(8.18), Inches(3.45), Inches(4.55), Inches(3.25), chart_data)
        chart = chart_shape.chart
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = FONT_MAIN
        chart.legend.font.size = Pt(9.5)
        chart.legend.font.color.rgb = _rgb(pal.text_muted)
        chart.series[0].format.fill.solid()
        chart.series[0].format.fill.fore_color.rgb = _rgb(pal.chart_s1)
        chart.series[1].format.fill.solid()
        chart.series[1].format.fill.fore_color.rgb = _rgb(pal.chart_s2)
        _add_cinematic_footer(s5, ctx, pal, rule_width=4.0)

        # 06. 全出血大图 + 左侧要点 + 底部实心圆环百分比徽章
        s6 = prs.slides.add_slide(blank)
        _set_bg(s6, pal.bg)
        if p1:
            bg6 = _make_cinematic_photo(p1, td / "s6.jpg", pal, mode="fade_left")
            s6.shapes.add_picture(str(bg6), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s6, 0.72, 1.25, 5.8, 0.50, f'"{sc.sec2_title}"', size=21, color=pal.text_main, bold=True)
        bullets = (
            "•  阶段突破一：建立标准化数据采集与多模态特征分析体系\n"
            "•  阶段突破二：核心算法在多场景盲测中取得显著领先表现\n"
            "•  阶段突破三：打通从理论模型到工程落地的高效交付链路\n"
            "•  阶段突破四：形成可复用的标准规范与开源技术沉淀"
        )
        _add_text(s6, 0.72, 2.02, 5.6, 2.45, bullets, size=12, color=pal.text_body, line_spacing=1.65)

        for idx, (pct, lbl) in enumerate([("35.1%", "核心效率\n净提升幅度"), (">96%", "综合指标\n高标准达成")]):
            cx = 0.72 + idx * 2.55
            circ = s6.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx), Inches(4.85), Inches(0.95), Inches(0.95))
            circ.fill.solid()
            circ.fill.fore_color.rgb = _rgb(pal.badge_bg)
            circ.line.fill.background()
            _add_text(s6, cx, 5.14, 0.95, 0.40, pct, size=14, color=pal.badge_fg, bold=True, align=PP_ALIGN.CENTER)
            _add_text(s6, cx + 1.10, 5.04, 1.35, 0.65, lbl, size=10.5, color=pal.text_body, line_spacing=1.35)
        _add_cinematic_footer(s6, ctx, pal)

        # 07. 全出血大图 + 右对齐编年要点流
        s7 = prs.slides.add_slide(blank)
        _set_bg(s7, pal.bg)
        if p2:
            bg7 = _make_cinematic_photo(p2, td / "s7.jpg", pal, mode="fade_right")
            s7.shapes.add_picture(str(bg7), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s7, 6.8, 0.95, 5.8, 0.48, "MILESTONES & IMPACT", size=20, color=pal.text_main, bold=True, align=PP_ALIGN.RIGHT)
        r_items = [
            ("- 01  核心立项与基础调研", "明确关键科学问题与边界条件，构建完整基准评测体系。"),
            ("- 02  关键技术与原型突破", "完成核心模块设计，在典型验证集上大幅超越传统基线。"),
            ("- 03  多维试点与数据闭环", "开展跨区域实证观测与反馈调优，验证方案强鲁棒性。"),
            ("- 04  成果沉淀与规模推广", "形成高质量学术论文与标准化工具链，赋能行业长远发展。"),
        ]
        for idx, (head, body) in enumerate(r_items):
            y = 1.78 + idx * 1.15
            _add_text(s7, 6.8, y, 5.8, 0.34, head, size=12.5, color=pal.text_main, bold=True, align=PP_ALIGN.RIGHT)
            _add_text(s7, 6.8, y + 0.36, 5.8, 0.65, body, size=10.5, color=pal.text_body, align=PP_ALIGN.RIGHT, line_spacing=1.40)
        _add_cinematic_footer(s7, ctx, pal)

        # 08. 左栏（极简细框胶囊）+ 右侧双竖图画廊
        s8 = prs.slides.add_slide(blank)
        _set_bg(s8, pal.bg)
        _add_text(s8, 0.72, 1.15, 3.6, 0.45, "CORE VISION", size=18, color=pal.text_main, bold=True)
        _add_text(s8, 0.72, 1.78, 3.5, 2.65, "右侧采用杂志画册最经典的双竖版大片并排构图，左侧保持大面积呼吸留白与极简细线胶囊标签，高级感不言自明。", size=12, color=pal.text_body, line_spacing=1.60)
        pill = s8.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.72), Inches(5.78), Inches(2.85), Inches(0.38))
        set_corner_radius(pill, 0.12)
        pill.fill.background()
        set_line_alpha(pill, pal.text_muted, width_pt=0.75, alpha_pct=85)
        _add_text(s8, 0.82, 5.85, 2.65, 0.24, f"{ctx.org_name} · {ctx.sub_org_name or 'Official'}", size=9, color=pal.text_body, align=PP_ALIGN.CENTER)

        for g_idx, (gx, src_p) in enumerate([(4.75, p0), (8.82, p3)]):
            if src_p:
                vp = td / f"s8_v{g_idx}.jpg"
                crop_to_aspect(src_p, target_size=(760, 1120)).save(vp, quality=94)
                s8.shapes.add_picture(str(vp), Inches(gx), Inches(0.72), width=Inches(3.78), height=Inches(5.78))
        _add_cinematic_footer(s8, ctx, pal, rule_width=11.88)

        # 09. 窄左栏 + 右侧 65% 满幅震撼实景特写
        s9 = prs.slides.add_slide(blank)
        _set_bg(s9, pal.bg)
        if p3:
            wp = td / "s9_wide.jpg"
            crop_to_aspect(p3, target_size=(1280, 1080)).save(wp, quality=94)
            s9.shapes.add_picture(str(wp), Inches(4.533), Inches(0), width=Inches(8.80), height=Inches(7.5))

        _add_text(s9, 0.72, 1.35, 3.3, 0.80, "KEY\nACHIEVEMENTS", size=22, color=pal.text_main, bold=True, line_spacing=1.15)
        _add_text(s9, 0.72, 2.45, 3.3, 3.40, "以极窄的留白左栏衬托右侧 65% 满幅震撼实景，适合用于展示实验装置特写、地标建筑近景、核心产品硬件或高光成果瞬间。", size=11.5, color=pal.text_body, line_spacing=1.60)
        _add_cinematic_footer(s9, ctx, pal, rule_width=3.3)

        # 10. 电影海报级居中致谢封底
        s10 = prs.slides.add_slide(blank)
        _set_bg(s10, pal.bg)
        p_end = pick(3) or p0
        if p_end:
            bg10 = _make_cinematic_photo(p_end, td / "s10.jpg", pal, mode="vignette")
            s10.shapes.add_picture(str(bg10), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_centered_brand(s10, ctx, pal, top=2.35, height=0.95)
        _add_text(s10, 2.0, 3.65, 9.333, 0.55, sc.ending_subtitle, size=15, color=pal.text_main, bold=False, align=PP_ALIGN.CENTER)
        _add_text(
            s10, 2.4, 6.35, 8.533, 0.55,
            f"{ctx.full_org_display}  |  {ctx.org_name_en}\n{ctx.motto}" if ctx.motto else f"{ctx.full_org_display}  |  {ctx.org_name_en}",
            size=9.5, color=pal.text_muted, align=PP_ALIGN.CENTER, line_spacing=1.45,
        )

    prs.save(str(output_path))

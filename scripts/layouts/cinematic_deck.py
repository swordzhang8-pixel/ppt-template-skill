"""
电影级暗黑画册风布局引擎（style: "cinematic"）
完全独立于常规 17 页皮肤，保留上一版全部设置不受影响。
视觉语言：
- 极致克制的纯黑(#0B0D10) / 炭黑(#12151B) / 纯白(#FFFFFF) / 银灰(#A1A8B3) 单色体系
- 全出血高清实景大图 + 丝滑暗角/单侧黑渐变融合，彻底告别顶部大横条与廉价卡片盒子
- 标志性左下角极简 0.5pt 细线页脚（纯白校徽/校名 | 机构理念）
- 10 页电影大片级构图节奏：
  01. 居中电影海报封面 (Hero Centered)
  02. 全出血沉浸左文右景 (Full-Bleed Editorial)
  03. 纯黑左栏超大白字 KPI + 右侧 60% 全出血大图 (Split Big Numbers)
  04. 左侧文字 + 极简无竖线横线参数表 + 右侧暗融大图 (Minimal Spec Lines)
  05. 左侧 58% 全出血大图 + 右侧 42% 纯黑单色原生柱状图 (Left Photo + Right Mono Chart)
  06. 全出血大图 + 左侧要点 + 底部纯白圆环百分比徽章 (Circle KPI Badges)
  07. 全出血暗角大图 + 右对齐编年/业务要点流 (Right-Aligned Overlay)
  08. 纯黑左栏（带极简细框胶囊标）+ 右侧双竖图画廊 (Dual Vertical Editorial Gallery)
  09. 窄纯黑左栏 + 65% 满幅震撼实景特写 (Narrow Text + Wide Visual)
  10. 电影海报级居中致谢封底 (Cinematic Ending)
"""

from __future__ import annotations

import tempfile
from pathlib import Path
from typing import Any, List, Optional

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from image_processor import crop_to_aspect
from layouts.primitives import FONT_MAIN, RenderContext, add_picture_fit
from ooxml_effects import set_corner_radius, set_line_alpha

DARK_BG = "#0B0D10"
DARK_PANEL = "#12151B"
WHITE = "#FFFFFF"
SILVER = "#D1D5DB"
MUTED = "#9CA3AF"
RULE_DARK = "#374151"


def _rgb(hex_c: str) -> RGBColor:
    v = hex_c.lstrip("#")
    return RGBColor(int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16))


def _set_dark_bg(slide: Any, hex_c: str = DARK_BG) -> None:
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
    color: str = SILVER,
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
    mode: str = "vignette",
    size: tuple[int, int] = (1920, 1080),
) -> Path:
    """
    为电影级画册风定制全出血暗调照片：
    - vignette   : 上下暗角 + 轻微整体压暗（适合居中海报封面/封底）
    - fade_left  : 左侧平滑纯黑遮罩（适合全出血左文右景）
    - fade_right : 右侧平滑纯黑遮罩（适合左景右文编年流）
    - crisp      : 保留高清通透原貌，仅微压 10% 曝光增强电影感
    """
    w, h = size
    base = crop_to_aspect(src_path, target_size=size).convert("RGBA")
    overlay = Image.new("RGBA", (w, h), (0, 0, 0, 0))

    if mode == "vignette":
        # 上下暗角 + 中部适度 38% 暗幕，保证居中纯白字极致锐利
        line = Image.new("RGBA", (1, h))
        px = []
        for y in range(h):
            t = y / max(1, h - 1)
            edge = abs(t - 0.5) * 2.0  # 0 at center, 1 at top/bottom
            alpha = int(95 + 145 * (edge**1.6))
            px.append((8, 10, 14, min(245, alpha)))
        line.putdata(px)
        overlay = line.resize((w, h), Image.Resampling.BILINEAR)
    elif mode == "fade_left":
        line = Image.new("RGBA", (w, 1))
        px = []
        for x in range(w):
            t = x / max(1, w - 1)
            if t <= 0.32:
                alpha = 235
            elif t >= 0.72:
                alpha = 38
            else:
                u = (t - 0.32) / 0.40
                smooth = u * u * (3 - 2 * u)
                alpha = int(235 * (1 - smooth) + 38 * smooth)
            px.append((11, 13, 16, alpha))
        line.putdata(px)
        overlay = line.resize((w, h), Image.Resampling.BILINEAR)
    elif mode == "fade_right":
        line = Image.new("RGBA", (w, 1))
        px = []
        for x in range(w):
            t = x / max(1, w - 1)
            if t <= 0.30:
                alpha = 35
            elif t >= 0.68:
                alpha = 235
            else:
                u = (t - 0.30) / 0.38
                smooth = u * u * (3 - 2 * u)
                alpha = int(35 * (1 - smooth) + 235 * smooth)
            px.append((11, 13, 16, alpha))
        line.putdata(px)
        overlay = line.resize((w, h), Image.Resampling.BILINEAR)
    else:
        overlay = Image.new("RGBA", (w, h), (10, 12, 16, 28))

    composed = Image.alpha_composite(base, overlay).convert("RGB")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    composed.save(out_path, quality=94)
    return out_path


def _add_cinematic_footer(slide: Any, ctx: RenderContext, rule_width: float = 4.2) -> None:
    """SpaceX 风格标志性极简左下角细线页脚：极细 0.5pt 灰线 + 纯白微缩校徽/名 | 一句话理念。"""
    _add_rect(slide, 0.72, 6.72, rule_width, 0.012, RULE_DARK)
    cursor_x = 0.72
    if ctx.clean_logo and ctx.clean_logo.exists():
        lw, _ = add_picture_fit(slide, ctx.clean_logo, cursor_x, 6.84, max_w=0.32, max_h=0.28)
        cursor_x += lw + 0.10
    tagline = ctx.motto if ctx.motto else ctx.org_name_en
    _add_text(
        slide,
        cursor_x,
        6.86,
        5.8,
        0.24,
        f"{ctx.org_name}   |   {tagline}",
        size=8.5,
        color=MUTED,
        bold=False,
    )


def _add_centered_brand(slide: Any, ctx: RenderContext, top: float, height: float = 0.85) -> None:
    """居中纯白品牌标识（用于电影海报封面与封底）。"""
    if ctx.clean_wordmark and ctx.clean_wordmark.exists():
        # 居中显示校徽 + 书法校名
        from PIL import Image as PILImage
        with PILImage.open(ctx.clean_wordmark) as im:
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
        _add_text(slide, 2.0, top, 9.333, height, ctx.org_name, size=36, color=WHITE, bold=True, align=PP_ALIGN.CENTER)


def build_cinematic_deck(ctx: RenderContext, raw_photos: List[Path], output_path: Path) -> None:
    """构建 10 页电影级暗黑画册风 PPT（保留原生 16:9 与 theme1.xml 注入兼容）。"""
    prs = ctx.prs
    blank = prs.slide_layouts[6]
    sc = ctx.active_scenario

    def pick(idx: int) -> Optional[Path]:
        return raw_photos[idx % len(raw_photos)] if raw_photos else None

    with tempfile.TemporaryDirectory(prefix="cinematic_") as tmp:
        td = Path(tmp)

        # ==============================================================
        # 01. 电影海报居中封面 (Hero Centered)
        # ==============================================================
        s1 = prs.slides.add_slide(blank)
        _set_dark_bg(s1)
        p0 = pick(0)
        if p0:
            bg1 = _make_cinematic_photo(p0, td / "s1.jpg", mode="vignette")
            s1.shapes.add_picture(str(bg1), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_centered_brand(s1, ctx, top=1.65, height=0.92)
        _add_text(
            s1,
            1.8,
            2.95,
            9.733,
            1.35,
            sc.cover_title,
            size=38,
            color=WHITE,
            bold=True,
            align=PP_ALIGN.CENTER,
            line_spacing=1.22,
        )
        motto_line = f'"{ctx.motto}"' if ctx.motto else f'"{ctx.org_name_en}"'
        _add_text(s1, 2.2, 4.55, 8.933, 0.42, motto_line, size=12, color=SILVER, align=PP_ALIGN.CENTER)
        _add_text(
            s1,
            2.2,
            5.08,
            8.933,
            0.55,
            f"{ctx.full_org_display}   ·   {sc.cover_meta_prefix}   ·   2026.12",
            size=10.5,
            color=MUTED,
            align=PP_ALIGN.CENTER,
        )

        # ==============================================================
        # 02. 全出血左文右景沉浸页 (Immersive Hero Statement)
        # ==============================================================
        s2 = prs.slides.add_slide(blank)
        _set_dark_bg(s2)
        p1 = pick(1)
        if p1:
            bg2 = _make_cinematic_photo(p1, td / "s2.jpg", mode="fade_left")
            s2.shapes.add_picture(str(bg2), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s2, 0.72, 2.05, 5.4, 0.65, f'"{sc.sec1_title}"', size=24, color=WHITE, bold=True)
        _add_text(
            s2,
            0.72,
            2.88,
            5.2,
            2.30,
            "以极具呼吸感的全出血实景大图作为叙事背景，彻底抛弃繁杂的装饰线条与色块盒子。\n\n"
            "左侧通过平滑暗色渐变保证纯白文字极高的可读性，右侧完整保留标志性建筑与光影纵深，呈现电影发布会级的沉浸体验。",
            size=13,
            color=SILVER,
            line_spacing=1.60,
        )
        _add_cinematic_footer(s2, ctx)

        # ==============================================================
        # 03. 纯黑左栏超大白字 KPI + 右侧 60% 全出血大图 (Split Big Numbers)
        # ==============================================================
        s3 = prs.slides.add_slide(blank)
        _set_dark_bg(s3)
        p2 = pick(2)
        if p2:
            right_img = crop_to_aspect(p2, target_size=(1152, 1080))
            rp = td / "s3_right.jpg"
            right_img.save(rp, quality=94)
            s3.shapes.add_picture(str(rp), Inches(5.333), Inches(0), width=Inches(8.0), height=Inches(7.5))

        _add_text(s3, 0.72, 1.05, 4.1, 0.45, "MISSION & KEY SCALE", size=17, color=WHITE, bold=True)
        _add_text(
            s3,
            0.72,
            1.65,
            4.1,
            1.35,
            "聚焦核心学科与业务使命，以硬核量化成果定义行业标杆。左侧纯黑留白与右侧满幅高清实景形成极强视觉张力。",
            size=11.5,
            color=MUTED,
            line_spacing=1.55,
        )
        # 超大极简白字数字（零边框、零花哨底色）
        _add_text(s3, 0.72, 3.35, 2.2, 0.72, "200+", size=44, color=WHITE, bold=True)
        _add_text(s3, 2.65, 3.66, 1.8, 0.34, "projects", size=11, color=MUTED)
        _add_text(s3, 0.72, 4.12, 4.0, 0.30, "CORE RESEARCH & DELIVERABLES", size=9.5, color=SILVER)

        _add_text(s3, 0.72, 4.78, 2.4, 0.72, "6000", size=44, color=WHITE, bold=True)
        _add_text(s3, 2.78, 5.08, 1.8, 0.34, "samples", size=11, color=MUTED)
        _add_text(s3, 0.72, 5.55, 4.0, 0.30, "HIGH-PRECISION DATASET COVERAGE", size=9.5, color=SILVER)
        _add_cinematic_footer(s3, ctx, rule_width=4.0)

        # ==============================================================
        # 04. 左侧文字 + 极简无竖线横线参数表 + 右侧暗融大图
        # ==============================================================
        s4 = prs.slides.add_slide(blank)
        _set_dark_bg(s4)
        p3 = pick(3)
        if p3:
            bg4 = _make_cinematic_photo(p3, td / "s4.jpg", mode="fade_left")
            s4.shapes.add_picture(str(bg4), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s4, 0.72, 1.45, 5.8, 0.45, f"{ctx.org_name}  |  SYSTEM ARCHITECTURE", size=17, color=WHITE, bold=True)
        _add_text(
            s4,
            0.72,
            2.05,
            5.6,
            1.60,
            "将复杂的系统参数或实验对照精炼为极简的三行横线规格表（仅保留极细水平灰线、零竖线、零背景色块），在深邃光影背景下依然保持极高辨识度与科技高级感。",
            size=12,
            color=SILVER,
            line_spacing=1.55,
        )
        specs = [
            ("PHASE-01", "底层架构搭建与多源标准数据接入，效率提升 3.2x"),
            ("PHASE-02", "核心算法模型验证与跨场景鲁棒性评估，达标率 96.8%"),
            ("PHASE-03", "全流程自动化质检闭环与规模化推广部署"),
        ]
        for idx, (code, desc) in enumerate(specs):
            y = 4.15 + idx * 0.64
            _add_rect(s4, 0.72, y, 5.8, 0.012, RULE_DARK)
            _add_text(s4, 0.72, y + 0.16, 1.4, 0.34, code, size=10.5, color=WHITE, bold=True)
            _add_text(s4, 2.15, y + 0.16, 4.35, 0.34, desc, size=10.5, color=SILVER, align=PP_ALIGN.RIGHT)
        _add_rect(s4, 0.72, 4.15 + 3 * 0.64, 5.8, 0.012, RULE_DARK)
        _add_cinematic_footer(s4, ctx, rule_width=5.8)

        # ==============================================================
        # 05. 左侧 58% 全出血大图 + 右侧 42% 纯黑单色原生柱状图
        # ==============================================================
        s5 = prs.slides.add_slide(blank)
        _set_dark_bg(s5)
        if p0:
            left_img = crop_to_aspect(p0, target_size=(1114, 1080))
            lp = td / "s5_left.jpg"
            left_img.save(lp, quality=94)
            s5.shapes.add_picture(str(lp), Inches(0), Inches(0), width=Inches(7.733), height=Inches(7.5))

        _add_text(s5, 8.28, 1.00, 4.35, 0.45, "QUANTITATIVE PERFORMANCE", size=17, color=WHITE, bold=True)
        _add_text(
            s5,
            8.28,
            1.58,
            4.35,
            1.45,
            "极简纯白与银灰单色柱状图：告别五颜六色的默认图表配色，让量化趋势与左侧实景大片融为统一的电影级高级审美。",
            size=11.5,
            color=MUTED,
            line_spacing=1.55,
        )

        chart_data = CategoryChartData()
        chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
        chart_data.add_series("本项方案", (4.3, 4.8, 5.1, 5.8))
        chart_data.add_series("行业基线", (2.4, 2.8, 3.0, 3.2))
        chart_shape = s5.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(8.18), Inches(3.45), Inches(4.55), Inches(3.25), chart_data
        )
        chart = chart_shape.chart
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = FONT_MAIN
        chart.legend.font.size = Pt(9.5)
        chart.legend.font.color.rgb = _rgb(MUTED)
        chart.series[0].format.fill.solid()
        chart.series[0].format.fill.fore_color.rgb = _rgb(WHITE)
        chart.series[1].format.fill.solid()
        chart.series[1].format.fill.fore_color.rgb = _rgb("#6B7280")
        _add_cinematic_footer(s5, ctx, rule_width=4.0)

        # ==============================================================
        # 06. 全出血大图 + 左侧要点 + 底部纯白圆环百分比徽章
        # ==============================================================
        s6 = prs.slides.add_slide(blank)
        _set_dark_bg(s6)
        if p1:
            bg6 = _make_cinematic_photo(p1, td / "s6.jpg", mode="fade_left")
            s6.shapes.add_picture(str(bg6), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s6, 0.72, 1.25, 5.8, 0.50, f'"{sc.sec2_title}"', size=21, color=WHITE, bold=True)
        bullets = (
            "•  阶段突破一：建立标准化数据采集与多模态特征分析体系\n"
            "•  阶段突破二：核心算法在多场景盲测中取得显著领先表现\n"
            "•  阶段突破三：打通从理论模型到工程落地的高效交付链路\n"
            "•  阶段突破四：形成可复用的标准规范与开源技术沉淀"
        )
        _add_text(s6, 0.72, 2.02, 5.6, 2.45, bullets, size=12, color=SILVER, line_spacing=1.65)

        # 两个标志性纯白实心圆形数字徽章（黑字白圆，极强焦点！）
        for idx, (pct, lbl) in enumerate([("35.1%", "核心效率\n净提升幅度"), (">96%", "综合指标\n高标准达成")]):
            cx = 0.72 + idx * 2.55
            circ = s6.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx), Inches(4.85), Inches(0.95), Inches(0.95))
            circ.fill.solid()
            circ.fill.fore_color.rgb = _rgb(WHITE)
            circ.line.fill.background()
            _add_text(s6, cx, 5.14, 0.95, 0.40, pct, size=14, color=DARK_BG, bold=True, align=PP_ALIGN.CENTER)
            _add_text(s6, cx + 1.10, 5.04, 1.35, 0.65, lbl, size=10.5, color=SILVER, line_spacing=1.35)
        _add_cinematic_footer(s6, ctx)

        # ==============================================================
        # 07. 全出血暗角大图 + 右对齐悬浮编年/要点流 (Right-Aligned Overlay)
        # ==============================================================
        s7 = prs.slides.add_slide(blank)
        _set_dark_bg(s7)
        if p2:
            bg7 = _make_cinematic_photo(p2, td / "s7.jpg", mode="fade_right")
            s7.shapes.add_picture(str(bg7), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s7, 6.8, 0.95, 5.8, 0.48, "MILESTONES & IMPACT", size=20, color=WHITE, bold=True, align=PP_ALIGN.RIGHT)
        r_items = [
            ("- 01  核心立项与基础调研", "明确关键科学问题与边界条件，构建完整基准评测体系。"),
            ("- 02  关键技术与原型突破", "完成核心模块设计，在典型验证集上大幅超越传统基线。"),
            ("- 03  多维试点与数据闭环", "开展跨区域实证观测与反馈调优，验证方案强鲁棒性。"),
            ("- 04  成果沉淀与规模推广", "形成高质量学术论文与标准化工具链，赋能行业长远发展。"),
        ]
        for idx, (head, body) in enumerate(r_items):
            y = 1.78 + idx * 1.15
            _add_text(s7, 6.8, y, 5.8, 0.34, head, size=12.5, color=WHITE, bold=True, align=PP_ALIGN.RIGHT)
            _add_text(s7, 6.8, y + 0.36, 5.8, 0.65, body, size=10.5, color=SILVER, align=PP_ALIGN.RIGHT, line_spacing=1.40)
        _add_cinematic_footer(s7, ctx)

        # ==============================================================
        # 08. 纯黑左栏（带极简细框胶囊）+ 右侧双竖图画廊 (Dual Vertical Gallery)
        # ==============================================================
        s8 = prs.slides.add_slide(blank)
        _set_dark_bg(s8)
        _add_text(s8, 0.72, 1.15, 3.6, 0.45, "CORE VISION", size=18, color=WHITE, bold=True)
        _add_text(
            s8,
            0.72,
            1.78,
            3.5,
            2.65,
            "右侧采用杂志画册最经典的双竖版大片并排构图，左侧保持大面积炭黑呼吸留白与极简细线胶囊标签，高级感不言自明。",
            size=12,
            color=SILVER,
            line_spacing=1.60,
        )
        pill = s8.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.72), Inches(5.78), Inches(2.85), Inches(0.38))
        set_corner_radius(pill, 0.12)
        pill.fill.background()
        set_line_alpha(pill, MUTED, width_pt=0.75, alpha_pct=80)
        _add_text(s8, 0.82, 5.85, 2.65, 0.24, f"{ctx.org_name} · {ctx.sub_org_name or 'Official'}", size=9, color=SILVER, align=PP_ALIGN.CENTER)

        # 右侧 2 张修长竖图大片
        for g_idx, (gx, src_p) in enumerate([(4.75, p0), (8.82, p3)]):
            if src_p:
                v_img = crop_to_aspect(src_p, target_size=(760, 1120))
                vp = td / f"s8_v{g_idx}.jpg"
                v_img.save(vp, quality=94)
                s8.shapes.add_picture(str(vp), Inches(gx), Inches(0.72), width=Inches(3.78), height=Inches(5.78))
        _add_cinematic_footer(s8, ctx, rule_width=11.88)

        # ==============================================================
        # 09. 窄纯黑左栏 + 右侧 65% 满幅震撼实景特写
        # ==============================================================
        s9 = prs.slides.add_slide(blank)
        _set_dark_bg(s9)
        if p3:
            w_img = crop_to_aspect(p3, target_size=(1280, 1080))
            wp = td / "s9_wide.jpg"
            w_img.save(wp, quality=94)
            s9.shapes.add_picture(str(wp), Inches(4.533), Inches(0), width=Inches(8.80), height=Inches(7.5))

        _add_text(s9, 0.72, 1.35, 3.3, 0.80, "KEY\nACHIEVEMENTS", size=22, color=WHITE, bold=True, line_spacing=1.15)
        _add_text(
            s9,
            0.72,
            2.45,
            3.3,
            3.40,
            "以极窄的纯黑左栏衬托右侧 65% 满幅震撼实景，适合用于展示实验装置特写、地标建筑近景、核心产品硬件或高光成果瞬间。",
            size=11.5,
            color=SILVER,
            line_spacing=1.60,
        )
        _add_cinematic_footer(s9, ctx, rule_width=3.3)

        # ==============================================================
        # 10. 电影海报级居中致谢封底 (Cinematic Ending)
        # ==============================================================
        s10 = prs.slides.add_slide(blank)
        _set_dark_bg(s10)
        p_end = pick(3) or p0
        if p_end:
            bg10 = _make_cinematic_photo(p_end, td / "s10.jpg", mode="vignette")
            s10.shapes.add_picture(str(bg10), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_centered_brand(s10, ctx, top=2.35, height=0.95)
        _add_text(
            s10,
            2.0,
            3.65,
            9.333,
            0.55,
            sc.ending_subtitle,
            size=15,
            color=WHITE,
            bold=False,
            align=PP_ALIGN.CENTER,
        )
        _add_text(
            s10,
            2.4,
            6.35,
            8.533,
            0.55,
            f"{ctx.full_org_display}  |  {ctx.org_name_en}\n{ctx.motto}" if ctx.motto else f"{ctx.full_org_display}  |  {ctx.org_name_en}",
            size=9.5,
            color=MUTED,
            align=PP_ALIGN.CENTER,
            line_spacing=1.45,
        )

    prs.save(str(output_path))

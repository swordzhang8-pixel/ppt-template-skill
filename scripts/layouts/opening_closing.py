"""
板块一（引导与过渡：封面 / 目录 / 章节页）与 板块四（金句总结 / 致谢封底）
全部基于 master_layouts.py 注入的专属 Slide Layouts 构建，背景与校徽锁死在母版层。
"""

from __future__ import annotations

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from layouts.master_layouts import (
    IDX_BLANK,
    IDX_COVER,
    IDX_ENDING,
    IDX_SECTION_A,
    IDX_SECTION_B,
    IDX_SECTION_C,
)
from layouts.primitives import (
    CANVAS_LIGHT,
    FONT_MAIN,
    LINE_MUTED,
    TEXT_MUTED,
    RenderContext,
    add_brand_header,
    add_hairline,
    add_text,
    rgb,
    set_solid_bg,
)

SECTION_LAYOUT_INDICES = (IDX_SECTION_A, IDX_SECTION_B, IDX_SECTION_C)


def _fill_placeholder_styled(
    ph: object,
    text: str,
    font_size: int,
    color_hex: str,
    bold: bool = False,
    line_spacing: float = 1.22,
) -> None:
    """显式填充占位符文本并锁定字体、字号与高对比度颜色，防止被主题默认 dk1 覆盖。"""
    tf = ph.text_frame  # type: ignore[attr-defined]
    tf.clear()
    tf.word_wrap = True
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = line
        p.line_spacing = line_spacing
        p.font.name = FONT_MAIN
        p.font.size = Pt(font_size)
        p.font.bold = bold
        p.font.color.rgb = rgb(color_hex)


def build_cover_slide(ctx: RenderContext) -> None:
    """01. 封面页（继承 01_封面页 母版，自动适配风格皮肤与汇报场景）"""
    sk = ctx.active_skin
    sc = ctx.active_scenario
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[IDX_COVER])
    if s.placeholders:
        for ph in s.placeholders:
            if ph.placeholder_format.idx == 0:
                _fill_placeholder_styled(
                    ph,
                    sc.cover_title,
                    font_size=36,
                    color_hex=sk.text_primary,
                    bold=True,
                )
            elif ph.placeholder_format.idx == 1:
                _fill_placeholder_styled(
                    ph,
                    sc.cover_subtitle,
                    font_size=14,
                    color_hex=sk.text_muted,
                    bold=False,
                    line_spacing=1.45,
                )
    dept_text = ctx.sub_org_name if ctx.sub_org_name else "部门或学院：XXX"
    meta_text = "   /   ".join(value for value in (sc.cover_meta_prefix, dept_text, ctx.report_date) if value)
    add_text(s, 0.85, 6.26, 6.2, 0.32, meta_text, font_size=11.5, color_hex=sk.text_primary)


def build_toc_slide(ctx: RenderContext) -> None:
    """02. 目录页（TOC - 自动适配亮色/暗黑皮肤与汇报场景目录）"""
    sk = ctx.active_skin
    sc = ctx.active_scenario
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[IDX_BLANK])
    set_solid_bg(s, sk.canvas_bg)
    wm = ctx.watermark_white if sk.is_dark else ctx.watermark_logo
    if wm and wm.exists():
        s.shapes.add_picture(str(wm), Inches(-0.9), Inches(4.5), height=Inches(4.0))
    add_hairline(s, 0, 0, 13.333, sk.top_bar_height, sk.highlight_primary if sk.is_dark else ctx.colors["primary"])
    if sk.double_top_rule:
        add_hairline(s, 0, sk.top_bar_height + 0.025, 13.333, 0.018, sk.gold_rule_hex)
    add_brand_header(s, ctx, left=0.85, top=0.58, height=0.58, compact=True)

    add_text(s, 0.85, 2.25, 3.6, 0.32, "CONTENTS", font_size=11, color_hex=sk.highlight_accent, bold=True)
    add_text(s, 0.85, 2.62, 3.6, 0.80, "汇报目录", font_size=38, color_hex=sk.text_primary, bold=True)
    add_hairline(s, 0.85, 3.58, 0.72, 0.045, sk.highlight_primary)
    add_text(s, 0.85, 3.85, 3.4, 0.90, f"{ctx.full_org_display}\n核心议程与结构导航", font_size=13, color_hex=sk.text_muted, line_spacing=1.5)

    for idx, (num, cn, en) in enumerate(sc.toc_items):
        y = 1.38 + idx * 1.32
        add_hairline(s, 5.15, y, 7.35, 0.012, sk.highlight_primary if idx == 0 else sk.line_muted)
        add_text(s, 5.15, y + 0.24, 1.0, 0.65, num, font_size=30, color_hex=sk.highlight_primary if idx == 0 else sk.text_muted, bold=True)
        add_text(s, 6.28, y + 0.24, 6.1, 0.42, cn, font_size=20, color_hex=sk.text_primary, bold=True)
        add_text(s, 6.28, y + 0.70, 6.1, 0.30, en, font_size=11, color_hex=sk.text_muted)
    add_hairline(s, 5.15, 1.38 + len(sc.toc_items) * 1.32, 7.35, 0.012, sk.line_muted)


def build_section_slide(
    ctx: RenderContext,
    part_num: str = "01",
    title: str = "第一章：项目背景与核心目标",
    subtitle: str = "PART 01  ·  BACKGROUND & STRATEGIC OBJECTIVES",
    bg_index: int = 0,
) -> None:
    """章节过渡页（深色背景采用克制浅冰白大数字 + 纯白主标题 + 细强调色短线，彻底消除撞色突兀感）"""
    layout_idx = SECTION_LAYOUT_INDICES[bg_index % len(SECTION_LAYOUT_INDICES)]
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[layout_idx])

    # 巨幅数字改用柔和高级的浅冰白（#E2E8F0），不再用高饱和红/强调色砸在深底上
    add_text(s, 0.88, 1.58, 3.8, 1.75, part_num, font_size=102, color_hex="#E2E8F0", bold=True)

    # 若标题较长且含中文冒号，自动优雅断行，保证稳稳落在左侧 5.2 英寸深色纯净区内
    display_title = title.replace("：", "\n", 1) if ("：" in title and len(title) > 9) else title

    filled_title = False
    filled_sub = False
    for ph in s.placeholders:
        if ph.placeholder_format.idx == 0:
            _fill_placeholder_styled(ph, display_title, font_size=34, color_hex="#FFFFFF", bold=True, line_spacing=1.22)
            filled_title = True
        elif ph.placeholder_format.idx == 1:
            _fill_placeholder_styled(ph, subtitle, font_size=12, color_hex="#CBD5E1", bold=False)
            filled_sub = True

    if not filled_title:
        add_text(s, 0.90, 3.82, 5.20, 1.35, display_title, font_size=34, color_hex="#FFFFFF", bold=True, line_spacing=1.22)
    if not filled_sub:
        add_text(s, 0.90, 5.30, 5.20, 0.55, subtitle, font_size=12, color_hex="#CBD5E1")


def build_quote_slide(ctx: RenderContext) -> None:
    """16. 重点强调 / 金句总结页（Key Takeaway）"""
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[IDX_BLANK])
    set_solid_bg(s, ctx.colors["primary"])
    if ctx.watermark_white and ctx.watermark_white.exists():
        s.shapes.add_picture(str(ctx.watermark_white), Inches(9.8), Inches(4.0), height=Inches(4.3))

    add_hairline(s, 5.95, 1.95, 1.43, 0.045, ctx.colors["accent"])
    add_text(
        s,
        1.65,
        2.55,
        10.03,
        2.15,
        "以严谨的专业精神与持续的技术创新，\n推动高质量成果落地与长远价值沉淀。",
        font_size=36,
        color_hex="#FFFFFF",
        bold=True,
        align=PP_ALIGN.CENTER,
        line_spacing=1.40,
    )
    sign_off = f"—  {ctx.full_org_display}  ·  {ctx.motto}" if ctx.motto else f"—  {ctx.full_org_display}"
    add_text(s, 1.65, 5.15, 10.03, 0.42, sign_off, font_size=14, color_hex="#E2E8F0", align=PP_ALIGN.CENTER)


def build_ending_slide(ctx: RenderContext) -> None:
    """17. 致谢封底 / Q&A 页（继承 10_致谢封底页 母版，自动适配风格皮肤与场景致谢语）"""
    sk = ctx.active_skin
    sc = ctx.active_scenario
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[IDX_ENDING])
    add_text(s, 0.85, 2.85, 6.2, 0.90, "THANK YOU", font_size=48, color_hex=sk.highlight_primary, bold=True)
    sub_thanks = f"{ctx.motto}  ·  {sc.ending_subtitle}" if ctx.motto else sc.ending_subtitle
    add_text(s, 0.85, 3.85, 6.2, 0.55, sub_thanks, font_size=17, color_hex=sk.text_primary)
    add_text(
        s,
        0.85,
        5.05,
        6.0,
        0.90,
        f"{ctx.full_org_display}  |  {ctx.org_name_en}\n{'   ·   '.join(v for v in (ctx.contact_email, ctx.website) if v)}",
        font_size=12,
        color_hex=sk.text_muted,
        line_spacing=1.55,
    )

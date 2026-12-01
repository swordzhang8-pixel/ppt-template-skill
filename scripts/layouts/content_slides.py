"""
板块二：4 页常规正文排版（保持无框极简编辑风）
- 04. 三栏并列页 (3-Column Pillars)
- 05. 二乘二网格页 (2x2 Grid)
- 06. 左文右图 / 成果画廊页 (Split Image & Text)
- 07. 团队 / 专家人物介绍页 (Team & Profile)
"""

from __future__ import annotations

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

from ooxml_effects import set_line_alpha
from layouts.primitives import (
    LINE_MUTED,
    TEXT_MUTED,
    RenderContext,
    add_editorial_frame,
    add_hairline,
    add_module_panel,
    add_outlined_box,
    add_text,
    rgb,
)


def build_three_pillars_slide(ctx: RenderContext) -> None:
    """04. 三栏并列阐述页"""
    sk = ctx.active_skin
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        "01 / 常规正文 · 三栏并列",
        "通过三大核心支柱协同发力，实现高质量与高效率的双重突破",
        "适用于三大核心论点、三项关键亮点或三大工作抓手并列阐述",
        4,
    )
    pillars = [
        ("01", "顶层目标清晰聚焦", "围绕核心业务与科研痛点建立量化评估基准，避免资源分散，确保每一项关键投入都直击核心瓶颈。", sk.highlight_primary),
        ("02", "技术路径稳健复用", "底层采用模块化与标准化数据契约，机构专属色板已写入 theme1.xml，后续扩展几乎零维护成本。", sk.highlight_secondary),
        ("03", "落地效果闭环验证", "建立自动化质检与多维度数据反馈机制，持续迭代打磨交付品质，保障成果可稳定复制与推广。", sk.highlight_accent),
    ]
    for i, (num, head, body, bar_c) in enumerate(pillars):
        x = 0.75 + i * 4.04
        add_module_panel(s, ctx, x, 2.02, 3.74, 4.62, accent_top_hex=bar_c)
        add_text(s, x + 0.28, 2.30, 1.2, 0.55, num, font_size=30, color_hex=bar_c, bold=True)
        add_text(s, x + 0.28, 2.98, 3.18, 0.45, head, font_size=18, color_hex=sk.text_primary, bold=True)
        add_hairline(s, x + 0.28, 3.48, 0.55, 0.025, sk.line_muted)
        add_text(s, x + 0.28, 3.70, 3.18, 2.60, body, font_size=13, color_hex=sk.text_body, line_spacing=1.6)


def build_two_by_two_grid_slide(ctx: RenderContext) -> None:
    """05. 二乘二四宫格核心要点页"""
    sk = ctx.active_skin
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        "02 / 常规正文 · 四宫格总览",
        "四大核心模块构成完整的全链路闭环体系",
        "经典 2×2 模块化网格排版：适合呈现四大业务板块、四项核心举措或四维评价指标",
        5,
    )

    quads = [
        ("01", "体系化顶层设计", "建立覆盖全周期的规范标准与制度保障，明确各环节权责边界与协同机制。", sk.highlight_primary),
        ("02", "数字化底座支撑", "依托统一数据接口与自动化渲染工具链，显著降低重复性手工操作成本。", sk.highlight_secondary),
        ("03", "场景化深度融合", "面向教学答辩、科研立项、政务汇报等典型场景提供开箱即用的针对性方案。", sk.highlight_accent),
        ("04", "常态化效能评估", "构建可量化、可追踪的指标监控体系，以真实反馈驱动下一阶段迭代优化。", sk.highlight_primary),
    ]
    positions = [(0.75, 2.02), (6.82, 2.02), (0.75, 4.44), (6.82, 4.44)]
    for (num, head, desc, c), (x, y) in zip(quads, positions):
        add_module_panel(s, ctx, x, y, 5.76, 2.20, accent_top_hex=c)
        add_text(s, x + 0.26, y + 0.24, 0.70, 0.42, num, font_size=22, color_hex=c, bold=True)
        add_text(s, x + 0.96, y + 0.28, 4.50, 0.38, head, font_size=17, color_hex=sk.text_primary, bold=True)
        add_text(s, x + 0.26, y + 0.84, 5.24, 1.15, desc, font_size=13, color_hex=sk.text_body, line_spacing=1.55)


def build_image_gallery_slide(ctx: RenderContext) -> None:
    """06. 左文右图 / 成果画廊页"""
    sk = ctx.active_skin
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        "03 / 常规正文 · 图文混排",
        "标志性成果与实景案例集中呈现，直观体现建设成效",
        "左侧结构化文字解读，右侧 1 主图 + 2 副图的现代画廊式多图占位布局",
        6,
    )
    bullets = [
        ("核心成果亮点", "提炼最具说服力的阶段性突破，配合右侧高清实景或系统截图形成强视觉印证。"),
        ("关键技术指标", "支持直接列出对比数据或实验参数，文字区与图片区保持黄金 45% : 55% 视觉比例。"),
        ("应用推广价值", "清晰阐明该成果在学院、单位或行业内的落地范围与后续示范效应。"),
    ]
    for idx, (b_title, b_desc) in enumerate(bullets):
        by = 2.15 + idx * 1.48
        add_hairline(s, 0.75, by, 5.10, 0.012, sk.highlight_primary if idx == 0 else sk.line_muted)
        add_text(s, 0.75, by + 0.16, 5.10, 0.36, f"0{idx+1}  {b_title}", font_size=15, color_hex=sk.highlight_primary, bold=True)
        add_text(s, 0.75, by + 0.56, 5.10, 0.76, b_desc, font_size=12.5, color_hex=sk.text_body, line_spacing=1.45)

    slots = [
        (6.30, 2.15, 6.28, 2.55, "【主图占位区：核心架构图 / 标志性实景大图】", 13),
        (6.30, 4.92, 3.02, 1.65, "【副图 1：细节特写】", 11),
        (9.56, 4.92, 3.02, 1.65, "【副图 2：现场/对比】", 11),
    ]
    for idx, (sx, sy, sw, sh, placeholder, fsize) in enumerate(slots):
        if idx < len(ctx.gallery_photos) and ctx.gallery_photos[idx].exists():
            s.shapes.add_picture(str(ctx.gallery_photos[idx]), Inches(sx), Inches(sy), width=Inches(sw), height=Inches(sh))
        else:
            add_outlined_box(s, sx, sy, sw, sh, fill_hex=sk.surface_bg, border_hex=sk.line_muted)
            add_text(s, sx, sy + sh * 0.40, sw, 0.40, placeholder, font_size=fsize, color_hex=sk.text_muted, align=PP_ALIGN.CENTER)


def build_team_profile_slide(ctx: RenderContext) -> None:
    """07. 团队 / 专家 / 答辩人学术成果页（按场景自动切换内容形态）"""
    sk = ctx.active_skin
    sc = ctx.active_scenario
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        sc.team_slide_tag,
        sc.team_slide_title,
        sc.team_slide_subtitle,
        7,
    )
    accents = [sk.highlight_primary, sk.highlight_secondary, sk.highlight_primary, sk.highlight_accent]
    is_defense = sc.name == "defense"
    for i, (name, role, bio) in enumerate(sc.team_cards[:4]):
        accent_c = accents[i % len(accents)]
        x = 0.75 + i * 3.01
        add_module_panel(s, ctx, x, 2.02, 2.78, 4.62, accent_top_hex=accent_c)
        if is_defense:
            # 答辩学术成果模式：用大号序号徽章替代人物头像
            badge = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.95), Inches(2.35), Inches(0.88), Inches(0.88))
            badge.fill.solid()
            badge.fill.fore_color.rgb = rgb(ctx.colors["primary"] if i % 2 == 0 else ctx.colors["secondary"])
            badge.line.fill.background()
            add_text(s, x + 0.95, 2.55, 0.88, 0.48, f"0{i+1}", font_size=22, color_hex="#FFFFFF", bold=True, align=PP_ALIGN.CENTER)
            y_name = 3.48
        else:
            avatar = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.72), Inches(2.28), Inches(1.34), Inches(1.34))
            avatar.fill.solid()
            avatar.fill.fore_color.rgb = rgb(sk.surface_alt_bg)
            set_line_alpha(avatar, accent_c, width_pt=1.5, alpha_pct=85)
            add_text(s, x + 0.72, 2.78, 1.34, 0.36, "头像占位", font_size=11, color_hex=sk.text_muted, align=PP_ALIGN.CENTER)
            y_name = 3.82

        add_text(s, x + 0.14, y_name, 2.50, 0.38, name, font_size=16.5, color_hex=sk.text_primary, bold=True, align=PP_ALIGN.CENTER)
        add_text(s, x + 0.14, y_name + 0.40, 2.50, 0.30, role, font_size=11, color_hex=accent_c, bold=True, align=PP_ALIGN.CENTER)
        add_hairline(s, x + 1.09, y_name + 0.78, 0.60, 0.025, sk.line_muted)
        add_text(s, x + 0.18, y_name + 0.98, 2.42, 1.65, bio, font_size=11.5, color_hex=sk.text_body, align=PP_ALIGN.CENTER, line_spacing=1.5)

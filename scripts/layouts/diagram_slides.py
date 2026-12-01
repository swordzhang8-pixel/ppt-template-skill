"""
板块三（6 大核心逻辑图示库）+ 板块四（KPI 与原生柱状图）
全部采用无框克制编辑风 + 原生可编辑 PowerPoint 形状/表格/图表：
- 08. SWOT / 四象限矩阵分析页
- 09. 步骤流程图 / 箭头递进页 (Chevron Process)
- 10. 横向时间轴 / 发展历程页 (Timeline)
- 11. 金字塔 / 层级架构图页 (Pyramid Hierarchy)
- 12. 中心发散 / 生态闭环图页 (Hub & Spoke)
- 13. 标准专业三线数据表格页 (Native Editable Table)
- 14. KPI 核心指标 + 原生可编辑柱状图页 (Native Chart)
"""

from __future__ import annotations

from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from ooxml_effects import set_line_alpha, set_solid_alpha_fill
from layouts.primitives import (
    CANVAS_LIGHT,
    FONT_MAIN,
    LINE_MUTED,
    TEXT_MUTED,
    RenderContext,
    add_editorial_frame,
    add_hairline,
    add_module_panel,
    add_text,
    rgb,
)


def build_swot_matrix_slide(ctx: RenderContext, page_num: int = 9) -> None:
    """SWOT / 四象限矩阵分析页"""
    sk = ctx.active_skin
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        "05 / 逻辑图示 · SWOT 四象限分析",
        "系统评估内外部关键要素，明确扬长避短的战略切入点",
        "经典四象限矩阵：可自由改为 SWOT 分析、重要-紧急四象限或竞品定位矩阵",
        page_num,
    )
    items = [
        ("S", "Strengths · 核心优势", "• 具备深厚的学科/业务积淀与高水平专家团队\n• 底层数据资源完备，试点场景需求明确\n• 拥有自主可控的核心方法与工具链", ctx.colors["primary"], 0.75, 2.02),
        ("W", "Weaknesses · 现存短板", "• 跨部门数据孤岛尚未完全打通，协同成本偏高\n• 既有手工流程耗时长，标准化程度有待提升\n• 复合型实施人才储备仍需进一步加强", "#475569", 6.82, 2.02),
        ("O", "Opportunities · 外部机遇", "• 国家及行业政策大力鼓励数字化与智能化升级\n• 新一代 AI Agent 与自动化技术快速成熟落地\n• 兄弟单位及行业示范效应带来广阔推广空间", ctx.colors["secondary"], 0.75, 4.46),
        ("T", "Threats · 潜在挑战", "• 外部技术迭代周期加快，方案需保持前瞻兼容\n• 数据安全、版权合规与隐私保护要求日益严格\n• 资源投入与预期产出周期之间存在阶段性压力", ctx.colors["accent"], 6.82, 4.46),
    ]
    for letter, heading, body, color_c, x, y in items:
        add_module_panel(s, ctx, x, y, 5.76, 2.22, accent_top_hex=sk.highlight_primary if sk.is_dark else color_c)
        badge = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x + 0.22), Inches(y + 0.26), Inches(0.62), Inches(0.62))
        badge.fill.solid()
        badge.fill.fore_color.rgb = rgb(color_c)
        badge.line.fill.background()
        add_text(s, x + 0.22, y + 0.34, 0.62, 0.46, letter, font_size=24, color_hex="#FFFFFF", bold=True, align=PP_ALIGN.CENTER)

        add_text(s, x + 1.00, y + 0.24, 4.55, 0.34, heading, font_size=15, color_hex=sk.text_primary, bold=True)
        add_text(s, x + 1.00, y + 0.64, 4.55, 1.42, body, font_size=12, color_hex=sk.text_body, line_spacing=1.42)


def build_process_flow_slide(ctx: RenderContext, page_num: int = 10) -> None:
    """步骤流程图 / 箭头递进页 (Chevron Process)"""
    sk = ctx.active_skin
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        "06 / 逻辑图示 · 步骤流程图",
        "四步闭环标准化流程，保障从输入到高质量交付的全程可控",
        "适用于实验方法论、业务审批流、系统处理管道与项目实施步骤展示",
        page_num,
    )
    steps = [
        ("STEP 01", "需求界定与数据采集", "明确核心目标与边界条件，汇集多源异构原始资料并完成清洗去噪。", ctx.colors["primary"]),
        ("STEP 02", "模型构建与方案设计", "结合领域知识与算法引擎进行结构化建模，形成可量化验证的方案。", ctx.colors["secondary"]),
        ("STEP 03", "自动化执行与渲染", "通过确定性脚本与标准接口自动执行核心任务，消除人工操作误差。", ctx.colors["primary"]),
        ("STEP 04", "多维质检与闭环反馈", "依据验收指标开展自动化检查与专家评审，将反馈沉淀至下一轮迭代。", ctx.colors["accent"]),
    ]
    for i, (tag, title, desc, fill_c) in enumerate(steps):
        x = 0.75 + i * 2.98
        chev = s.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(x), Inches(2.15), Inches(2.86), Inches(0.82))
        chev.fill.solid()
        chev.fill.fore_color.rgb = rgb(fill_c)
        chev.line.fill.background()
        add_text(s, x + 0.20, 2.38, 2.40, 0.38, tag, font_size=15, color_hex="#FFFFFF", bold=True, align=PP_ALIGN.CENTER)

        add_module_panel(s, ctx, x + 0.04, 3.16, 2.76, 3.40, accent_top_hex=sk.highlight_primary if sk.is_dark else fill_c)
        add_text(s, x + 0.22, 3.40, 2.40, 0.45, title, font_size=15.5, color_hex=sk.text_primary, bold=True)
        add_hairline(s, x + 0.22, 3.92, 0.50, 0.025, sk.line_muted)
        add_text(s, x + 0.22, 4.12, 2.40, 2.20, desc, font_size=12.5, color_hex=sk.text_body, line_spacing=1.55)


def build_timeline_slide(ctx: RenderContext, page_num: int = 11) -> None:
    """横向时间轴 / 发展历程页"""
    sk = ctx.active_skin
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        "07 / 逻辑图示 · 横向时间轴",
        "四阶段稳步推进计划，确保项目按期高质量落地",
        "适用于科研进度汇报、年度工作规划、单位发展史与项目里程碑展示",
        page_num,
    )
    add_hairline(s, 0.75, 3.10, 11.83, 0.02, sk.line_muted)

    milestones = [
        ("2026 Q1", "需求调研与立项", "完成现状摸底、核心指标定义与总体方案评审，明确工作边界。", sk.highlight_primary),
        ("2026 Q2", "核心研发与构建", "攻克底层关键技术模块，跑通端到端原型并完成内部评审。", sk.highlight_secondary),
        ("2026 Q3", "试点验证与调优", "在典型场景开展小规模试点，基于真实数据反馈持续打磨细节。", sk.highlight_primary),
        ("2026 Q4", "全面推广与沉淀", "形成标准化规范与可复用资产，实现跨部门规模化应用。", sk.highlight_accent),
    ]
    for i, (tag, m_title, m_desc, node_c) in enumerate(milestones):
        x = 0.75 + i * 3.01
        add_hairline(s, x, 3.08, 0.90, 0.055, node_c)
        dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(2.96), Inches(0.28), Inches(0.28))
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(node_c)
        set_line_alpha(dot, sk.canvas_bg, width_pt=2.5, alpha_pct=100)

        add_text(s, x, 2.52, 2.7, 0.30, tag, font_size=12, color_hex=node_c, bold=True)
        add_module_panel(s, ctx, x, 3.42, 2.78, 3.16, accent_top_hex=node_c)
        add_text(s, x + 0.22, 3.66, 2.34, 0.45, m_title, font_size=16.5, color_hex=sk.text_primary, bold=True)
        add_hairline(s, x + 0.22, 4.18, 0.48, 0.025, sk.line_muted)
        add_text(s, x + 0.22, 4.38, 2.34, 1.98, m_desc, font_size=12.5, color_hex=sk.text_body, line_spacing=1.55)


def build_pyramid_hierarchy_slide(ctx: RenderContext, page_num: int = 12) -> None:
    """金字塔 / 层级架构图页"""
    sk = ctx.active_skin
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        "08 / 逻辑图示 · 层级架构图",
        "自底向上四层稳固架构，支撑核心目标高效达成",
        "适用于技术架构分层、战略金字塔、能力成熟度模型与马斯洛层级分析",
        page_num,
    )
    layers = [
        ("顶层愿景", "战略目标与价值引领", "明确长期发展方向与核心竞争力指标，统领全局资源配置。", ctx.colors["accent"], 2.3),
        ("应用服务", "多场景业务赋能层", "面向教学、科研、管理等核心场景输出敏捷可复用的应用工具。", ctx.colors["secondary"], 3.4),
        ("核心引擎", "算法模型与规则中台", "封装领域知识、自动化引擎与标准化校验机制，保障输出品质。", ctx.colors["primary"], 4.5),
        ("基础设施", "数据底座与合规保障", "夯实算力、开源数据资产、安全审计与规范标准等基础支撑。", "#334155", 5.6),
    ]
    center_x = 3.60
    for i, (short_lbl, full_title, desc, color_c, width) in enumerate(layers):
        y = 2.08 + i * 1.12
        bar = s.shapes.add_shape(MSO_SHAPE.TRAPEZOID, Inches(center_x - width / 2), Inches(y), Inches(width), Inches(0.92))
        bar.fill.solid()
        bar.fill.fore_color.rgb = rgb(color_c)
        bar.line.fill.background()
        add_text(s, center_x - width / 2, y + 0.28, width, 0.40, short_lbl, font_size=15, color_hex="#FFFFFF", bold=True, align=PP_ALIGN.CENTER)

        line_start = center_x + width / 2 + 0.15
        add_hairline(s, line_start, y + 0.45, 7.15 - line_start, 0.015, sk.line_muted)
        dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(7.15), Inches(y + 0.39), Inches(0.12), Inches(0.12))
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(sk.highlight_primary if sk.is_dark else color_c)
        dot.line.fill.background()

        add_text(s, 7.45, y + 0.06, 5.10, 0.34, f"L{4-i}  {full_title}", font_size=15, color_hex=sk.text_primary, bold=True)
        add_text(s, 7.45, y + 0.42, 5.10, 0.52, desc, font_size=12, color_hex=sk.text_body, line_spacing=1.35)


def build_hub_spoke_slide(ctx: RenderContext, page_num: int = 13) -> None:
    """中心发散 / 生态闭环图页 (Hub & Spoke)"""
    sk = ctx.active_skin
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        "09 / 逻辑图示 · 中心辐射与生态",
        "以核心能力平台为枢纽，向四大关键维度全面协同赋能",
        "适用于核心赋能架构、生态闭环（PDCA）、多端协同与中心发散逻辑表达",
        page_num,
    )
    cx, cy = 6.66, 4.35
    ring = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 1.55), Inches(cy - 1.55), Inches(3.10), Inches(3.10))
    set_solid_alpha_fill(ring, sk.highlight_primary, alpha_pct=10 if sk.is_dark else 6)
    set_line_alpha(ring, sk.highlight_primary, width_pt=1.0, alpha_pct=35)

    hub = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 1.10), Inches(cy - 1.10), Inches(2.20), Inches(2.20))
    hub.fill.solid()
    hub.fill.fore_color.rgb = rgb(ctx.colors["primary"])
    hub.line.fill.background()
    add_text(
        s,
        cx - 0.95,
        cy - 0.50,
        1.90,
        1.00,
        "核心枢纽\nCORE HUB",
        font_size=17,
        color_hex="#FFFFFF",
        bold=True,
        align=PP_ALIGN.CENTER,
        v_anchor=MSO_ANCHOR.MIDDLE,
    )

    spokes = [
        ("01  数据驱动", "汇集多维数据资产，建立统一指标口径与实时洞察能力。", sk.highlight_primary, 0.75, 2.25, PP_ALIGN.LEFT, 4.45, 2.95),
        ("02  技术赋能", "引入前沿自动化与 AI 辅助工具，大幅提升核心生产效率。", sk.highlight_secondary, 8.95, 2.25, PP_ALIGN.LEFT, 8.20, 2.95),
        ("03  机制协同", "打通跨部门协作流程，形成权责明晰的高效联动闭环。", sk.highlight_secondary, 0.75, 4.85, PP_ALIGN.LEFT, 4.45, 5.50),
        ("04  价值沉淀", "将最佳实践固化为标准规范与可复用模板，持续放大产出。", sk.highlight_accent, 8.95, 4.85, PP_ALIGN.LEFT, 8.20, 5.50),
    ]
    for title, desc, c, x, y, align, line_x, line_y in spokes:
        add_module_panel(s, ctx, x, y, 3.62, 1.82, accent_top_hex=c)
        add_text(s, x + 0.22, y + 0.24, 3.18, 0.36, title, font_size=15.5, color_hex=sk.text_primary, bold=True, align=align)
        add_text(s, x + 0.22, y + 0.68, 3.18, 0.96, desc, font_size=12, color_hex=sk.text_body, align=align, line_spacing=1.45)
        add_hairline(s, line_x, line_y, 0.65, 0.015, sk.line_muted)


def build_executive_table_slide(ctx: RenderContext, page_num: int = 14) -> None:
    """标准专业三线数据表格页（按场景自动切换为消融实验对比表 / 业务考核表 / 基金指标表）"""
    sk = ctx.active_skin
    sc = ctx.active_scenario
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        "10 / 逻辑图示 · 专业数据表格",
        sc.table_title,
        "PowerPoint 原生可编辑表格：已套用主色表头、极简斑马纹与重点方案高亮行",
        page_num,
    )
    data = sc.table_data
    rows, cols = len(data), len(data[0])
    tbl_shape = s.shapes.add_table(rows, cols, Inches(0.75), Inches(2.05), Inches(11.83), Inches(4.45))
    table = tbl_shape.table

    col_widths = [2.60, 2.20, 2.20, 2.20, 2.63]
    for idx, w in enumerate(col_widths):
        table.columns[idx].width = Inches(w)

    for r_idx, row_vals in enumerate(data):
        for c_idx, val in enumerate(row_vals):
            cell = table.cell(r_idx, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.14)
            cell.margin_right = Inches(0.12)
            cell.margin_top = Inches(0.08)
            cell.margin_bottom = Inches(0.08)

            cell.fill.solid()
            if r_idx == 0:
                cell.fill.fore_color.rgb = rgb(ctx.colors["primary"])
            elif c_idx == 3:
                cell.fill.fore_color.rgb = rgb("#1B2A47" if sk.is_dark else ctx.colors["bg_light"])
            elif r_idx % 2 == 0:
                cell.fill.fore_color.rgb = rgb(sk.surface_alt_bg)
            else:
                cell.fill.fore_color.rgb = rgb(sk.surface_bg if sk.is_dark else "#FFFFFF")

            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.alignment = PP_ALIGN.LEFT if c_idx in (0, 4) else PP_ALIGN.CENTER
            p.font.name = FONT_MAIN
            p.font.size = Pt(12.5 if r_idx == 0 else 12)
            p.font.bold = r_idx == 0 or c_idx in (0, 3)
            if r_idx == 0:
                p.font.color.rgb = rgb("#FFFFFF")
            elif c_idx == 3:
                p.font.color.rgb = rgb(sk.highlight_primary)
            else:
                p.font.color.rgb = rgb(sk.text_primary if c_idx == 0 else sk.text_body)


def build_kpi_chart_slide(ctx: RenderContext, page_num: int = 15) -> None:
    """KPI 核心指标 + 原生可编辑柱状图页"""
    sk = ctx.active_skin
    s = ctx.prs.slides.add_slide(ctx.prs.slide_layouts[5])
    add_editorial_frame(
        s,
        ctx,
        "11 / 数据可视化 · KPI 与柱状图",
        "核心指标连续四个季度稳步攀升，综合效率提升 3.2 倍",
        "PowerPoint 原生可编辑柱状图：右键「编辑数据」即可替换为你的真实业务数据",
        page_num,
    )
    delta_hex = "#4ADE80" if sk.is_dark else "#15803D"
    kpis = [
        ("98.6%", "任务高质量达成率", "+12.4% 同比", sk.highlight_primary),
        ("3.2x", "综合处理效率提升", "显著优于基线", sk.highlight_secondary),
        ("120+", "已覆盖典型应用场景", "持续扩展中", sk.highlight_accent),
    ]
    for i, (val, label, delta, bar_c) in enumerate(kpis):
        x = 0.75 + i * 4.10
        add_hairline(s, x, 2.00, 3.60, 0.035, bar_c)
        add_text(s, x, 2.14, 2.25, 0.72, val, font_size=38, color_hex=bar_c, bold=True)
        add_text(s, x + 2.25, 2.38, 1.35, 0.32, delta, font_size=10, color_hex=delta_hex, bold=True, align=PP_ALIGN.RIGHT)
        add_text(s, x, 2.92, 3.60, 0.34, label, font_size=12.5, color_hex=sk.text_muted)

    chart_data = CategoryChartData()
    chart_data.categories = ["Q1 季度", "Q2 季度", "Q3 季度", "Q4 季度"]
    chart_data.add_series("本单位指标", (68.5, 79.2, 88.4, 96.8))
    chart_data.add_series("行业基准线", (60.0, 64.5, 68.0, 72.0))

    chart_shape = s.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.75),
        Inches(3.52),
        Inches(11.83),
        Inches(3.18),
        chart_data,
    )
    chart = chart_shape.chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.TOP
    chart.legend.include_in_layout = False
    chart.legend.font.name = FONT_MAIN
    chart.legend.font.size = Pt(11)
    chart.legend.font.color.rgb = rgb(sk.text_body)
    chart.series[0].format.fill.solid()
    chart.series[0].format.fill.fore_color.rgb = rgb(sk.highlight_primary)
    chart.series[1].format.fill.solid()
    chart.series[1].format.fill.fore_color.rgb = rgb(sk.highlight_accent)

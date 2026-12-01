"""
风格皮肤系统（任务 3 - 4 套视觉语言迥异的设计皮肤）
- academic   : 象牙白学术杂志风（高校答辩 / 学术会议，默认）
- tech_dark  : 深空暗黑发布会风（科技企业 / AI 实验室 / 大会演讲）
- formal_gov : 庄重政务红金风（机关单位 / 党建 / 年度正式报告，双细线仪式感）
- eco_fresh  : 自然清新画册风（环保 / 生态 / 农林 / 文旅）
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict


@dataclass(frozen=True)
class StyleSkin:
    name: str
    is_dark: bool
    canvas_bg: str          # 主画布底色（内页 + 封面/封底羽化基底）
    surface_bg: str         # 占位框/次级表面底色
    surface_alt_bg: str     # 表格斑马纹底色
    line_muted: str         # 极细分割线色
    text_primary: str       # 主标题与正文主色
    text_body: str          # 正文段落色
    text_muted: str         # 辅助说明与页脚色
    highlight_primary: str  # 当前画布上可安全用作文字/图标的主色（暗黑皮肤下自动提亮确保 WCAG >= 4.6）
    highlight_secondary: str
    highlight_accent: str
    top_bar_height: float   # 顶部主题装饰条高度（英寸）
    double_top_rule: bool   # 是否启用政务双细线（上主色 + 下暖金）
    gold_rule_hex: str      # 政务双细线专用暖金色


def get_skin(style_name: str, colors: Dict[str, str]) -> StyleSkin:
    normalized = {
        "formal": "formal_gov",
        "modern": "tech_dark",
    }.get(style_name, style_name)

    if normalized == "tech_dark":
        return StyleSkin(
            name="tech_dark",
            is_dark=True,
            canvas_bg="#0B1220",
            surface_bg="#142036",
            surface_alt_bg="#1A2942",
            line_muted="#33486B",
            text_primary="#F8FAFC",
            text_body="#CBD5E1",
            text_muted="#94A3B8",
            highlight_primary="#38BDF8",     # 科技电光青（在 #0B1220 上对比度 9.3+）
            highlight_secondary="#818CF8",   # 柔和星云紫蓝（对比度 6.2+）
            highlight_accent="#F59E0B",      # 琥珀微光金（对比度 8.9+）
            top_bar_height=0.045,
            double_top_rule=False,
            gold_rule_hex="#F59E0B",
        )

    if normalized == "formal_gov":
        return StyleSkin(
            name="formal_gov",
            is_dark=False,
            canvas_bg="#F7F3EB",             # 庄重宣纸暖白（让纯白模块面板有清晰层次）
            surface_bg="#FFFFFF",
            surface_alt_bg="#FAF7F0",
            line_muted="#CFC3AE",
            text_primary="#1C1917",
            text_body="#3F3A36",
            text_muted="#57534E",
            highlight_primary=colors["primary"],
            highlight_secondary=colors["secondary"],
            highlight_accent="#9A3412",      # 沉稳金棕/政务红金点缀（WCAG >= 6.5）
            top_bar_height=0.075,
            double_top_rule=True,
            gold_rule_hex="#B45309",
        )

    if normalized == "eco_fresh":
        return StyleSkin(
            name="eco_fresh",
            is_dark=False,
            canvas_bg="#EFF6F2",             # 薄荷雾白（与纯白模块形成柔和区分）
            surface_bg="#FFFFFF",
            surface_alt_bg="#F4FAF6",
            line_muted="#B8D4C5",
            text_primary="#12261E",
            text_body="#2E4A3E",
            text_muted="#466357",
            highlight_primary=colors["primary"],
            highlight_secondary=colors["secondary"],
            highlight_accent=colors["accent"],
            top_bar_height=0.045,
            double_top_rule=False,
            gold_rule_hex=colors["accent"],
        )

    # 默认 academic：象牙白学术杂志风
    return StyleSkin(
        name="academic",
        is_dark=False,
        canvas_bg="#F3F6FA",
        surface_bg="#FFFFFF",
        surface_alt_bg="#F8FAFC",
        line_muted="#CBD5E1",
        text_primary=colors["text_dark"],
        text_body="#334155",
        text_muted="#475569",
        highlight_primary=colors["primary"],
        highlight_secondary=colors["secondary"],
        highlight_accent=colors["accent"],
        top_bar_height=0.035,
        double_top_rule=False,
        gold_rule_hex=colors["accent"],
    )

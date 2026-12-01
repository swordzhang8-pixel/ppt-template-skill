"""
色彩决策引擎（分组 D）
负责：
1. 机构性质 -> 默认行业主色映射
2. 校徽主色提取（过滤黑白灰，待接入 colorthief / K-Means）
3. 主色明度/彩度收敛与衍生色板生成
4. WCAG 2.1 文字与背景对比度校验
"""

from __future__ import annotations

import colorsys
from typing import Dict, Tuple

INDUSTRY_PRIMARY_COLORS: Dict[str, str] = {
    "university": "#1B3B6F",  # 学术深蓝
    "government": "#B81C22",  # 政务正红
    "eco": "#1E6F43",         # 生态环保绿
    "tech": "#0F4C81",        # 现代科技蓝
    "medical": "#0D7C7B",     # 医疗青蓝
    "enterprise": "#243B53",  # 商务深灰蓝
    "general": "#2B4C7E",     # 通用沉稳蓝
}


def hex_to_rgb(hex_color: str) -> Tuple[int, int, int]:
    value = hex_color.lstrip("#")
    return tuple(int(value[i : i + 2], 16) for i in (0, 2, 4))  # type: ignore[return-value]


def rgb_to_hex(rgb: Tuple[int, int, int]) -> str:
    return "#{:02X}{:02X}{:02X}".format(*rgb)


def relative_luminance(hex_color: str) -> float:
    """计算 WCAG 2.1 相对亮度。"""
    r, g, b = (c / 255.0 for c in hex_to_rgb(hex_color))
    def linearize(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * linearize(r) + 0.7152 * linearize(g) + 0.0722 * linearize(b)


def contrast_ratio(hex_a: str, hex_b: str) -> float:
    """计算两色 WCAG 对比度（范围 1.0 ~ 21.0，正文推荐 >= 4.5）。"""
    l1, l2 = relative_luminance(hex_a), relative_luminance(hex_b)
    lighter, darker = max(l1, l2), min(l1, l2)
    return (lighter + 0.05) / (darker + 0.05)


def derive_palette(primary_hex: str, source: str = "industry_rule") -> Dict[str, str]:
    """根据主色调派生协调的 PPT 五色调色板。"""
    r, g, b = (c / 255.0 for c in hex_to_rgb(primary_hex))
    h, l, s = colorsys.rgb_to_hls(r, g, b)

    # 限制主色明度/彩度，避免过于刺眼
    clamped_l = max(0.22, min(0.42, l))
    clamped_s = max(0.30, min(0.75, s))

    def hls_to_hex(hv: float, lv: float, sv: float) -> str:
        rr, gg, bb = colorsys.hls_to_rgb(hv % 1.0, lv, sv)
        return rgb_to_hex((round(rr * 255), round(gg * 255), round(bb * 255)))

    primary = hls_to_hex(h, clamped_l, clamped_s)
    secondary = hls_to_hex(h, min(0.55, clamped_l + 0.14), max(0.25, clamped_s - 0.08))
    accent = hls_to_hex((h + 0.12) % 1.0, 0.52, min(0.80, clamped_s + 0.10))
    bg_light = hls_to_hex(h, 0.96, 0.12)
    text_dark = hls_to_hex(h, 0.14, 0.20)

    return {
        "primary": primary,
        "secondary": secondary,
        "accent": accent,
        "bg_light": bg_light,
        "text_dark": text_dark,
        "source": source,
    }


def extract_logo_primary_color(logo_path: str) -> str:
    """TODO(分组 D): 使用 colorthief / Pillow 提取校徽主色并过滤黑白灰。"""
    raise NotImplementedError("分组 D 待实现：校徽主色提取")


if __name__ == "__main__":
    sample = derive_palette(INDUSTRY_PRIMARY_COLORS["eco"], source="industry_rule")
    print("Eco Palette:", sample)
    print("Text/BG Contrast:", round(contrast_ratio(sample["text_dark"], sample["bg_light"]), 2))

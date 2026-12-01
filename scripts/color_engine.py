"""
色彩决策引擎（分组 D）
参考借鉴：
- op7418/guizang-ppt-skill 的主色明度/彩度收敛设计规范
- WCAG 2.1 相对亮度与对比度标准

功能：
1. 三级配色优先级：官方 VI 色 > 校徽图像主色提取 > 机构性质行业映射
2. 纯 Pillow 实现校徽主色提取（自动忽略透明像素、纯白/纯黑及低饱和度灰色）
3. 主色明度/彩度安全收敛，派生协调的 5 色 + 完整 6 Accent 主题色板
4. 自动校验并修正文字与背景的 WCAG 对比度（确保正文 >= 7.0，大字 >= 4.5）
"""

from __future__ import annotations

import argparse
import colorsys
import json
from collections import Counter
from pathlib import Path
from typing import Dict, Optional, Tuple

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
    if len(value) != 6:
        raise ValueError(f"Invalid HEX color: {hex_color}")
    return (int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def rgb_to_hex(rgb: Tuple[int, int, int]) -> str:
    return "#{:02X}{:02X}{:02X}".format(
        max(0, min(255, int(rgb[0]))),
        max(0, min(255, int(rgb[1]))),
        max(0, min(255, int(rgb[2]))),
    )


def relative_luminance(hex_color: str) -> float:
    """计算 WCAG 2.1 相对亮度。"""
    r, g, b = (c / 255.0 for c in hex_to_rgb(hex_color))

    def linearize(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    return 0.2126 * linearize(r) + 0.7152 * linearize(g) + 0.0722 * linearize(b)


def contrast_ratio(hex_a: str, hex_b: str) -> float:
    """计算两色 WCAG 对比度（范围 1.0 ~ 21.0）。"""
    l1, l2 = relative_luminance(hex_a), relative_luminance(hex_b)
    lighter, darker = max(l1, l2), min(l1, l2)
    return (lighter + 0.05) / (darker + 0.05)


def _hls_to_hex(h: float, l: float, s: float) -> str:
    r, g, b = colorsys.hls_to_rgb(h % 1.0, max(0.0, min(1.0, l)), max(0.0, min(1.0, s)))
    return rgb_to_hex((round(r * 255), round(g * 255), round(b * 255)))


def extract_logo_primary_color(logo_path: str | Path) -> Optional[str]:
    """
    使用 Pillow 从校徽/Logo 图像中提取最具代表性的品牌主色。
    自动过滤：
    - 透明像素 (alpha < 128)
    - 接近纯白 (L > 0.90) 或接近纯黑 (L < 0.08)
    - 低饱和度灰色 (S < 0.18)
    若整个 Logo 均为黑白灰，则返回 None 交由行业规则兜底。
    """
    from PIL import Image

    path = Path(logo_path)
    if not path.exists():
        return None

    img = Image.open(path).convert("RGBA")
    img.thumbnail((160, 160), Image.Resampling.LANCZOS)

    quantized_counts: Counter[Tuple[int, int, int]] = Counter()
    for r, g, b, a in img.getdata():
        if a < 128:
            continue
        # 粗量化到 16 阶，减少抗锯齿噪点干扰
        qr, qg, qb = (r // 16) * 16 + 8, (g // 16) * 16 + 8, (b // 16) * 16 + 8
        h, l, s = colorsys.rgb_to_hls(qr / 255.0, qg / 255.0, qb / 255.0)
        if l > 0.90 or l < 0.08 or s < 0.18:
            continue
        quantized_counts[(qr, qg, qb)] += 1

    if not quantized_counts:
        return None

    # 综合像素频次与饱和度选出最鲜明且占比高的品牌主色
    best_rgb = max(
        quantized_counts.items(),
        key=lambda item: item[1] * (0.5 + colorsys.rgb_to_hls(*(c / 255.0 for c in item[0]))[2]),
    )[0]
    return rgb_to_hex(best_rgb)


def derive_palette(primary_hex: str, source: str = "industry_rule") -> Dict[str, str]:
    """
    将任意输入主色收敛到 PPT 设计安全区间（避免过亮刺眼或过暗发灰），
    并自动派生协调的 5 色主体色板，保证文字/背景 WCAG 对比度达标。
    """
    r, g, b = (c / 255.0 for c in hex_to_rgb(primary_hex))
    h, l, s = colorsys.rgb_to_hls(r, g, b)

    # 明度与彩度收敛（借鉴 guizang-ppt-skill 设计收敛理念）
    clamped_l = max(0.20, min(0.40, l))
    clamped_s = max(0.32, min(0.76, s))

    primary = _hls_to_hex(h, clamped_l, clamped_s)
    secondary = _hls_to_hex((h + 0.03) % 1.0, min(0.54, clamped_l + 0.14), max(0.26, clamped_s - 0.08))
    # 强调色采用类比暖偏/互补偏移，提升图表与标签区分度
    accent = _hls_to_hex((h + 0.14) % 1.0, 0.50, min(0.82, clamped_s + 0.10))
    bg_light = _hls_to_hex(h, 0.97, 0.10)
    text_dark = _hls_to_hex(h, 0.13, 0.22)

    # WCAG 对比度兜底校验：正文与浅色背景对比度必须 >= 7.0
    if contrast_ratio(text_dark, bg_light) < 7.0:
        text_dark = "#141A24"

    # 主色与纯白文字的对比度校验（封面/强调页白字需 >= 4.5）
    while contrast_ratio(primary, "#FFFFFF") < 4.5 and clamped_l > 0.14:
        clamped_l -= 0.02
        primary = _hls_to_hex(h, clamped_l, clamped_s)

    return {
        "primary": primary,
        "secondary": secondary,
        "accent": accent,
        "bg_light": bg_light,
        "text_dark": text_dark,
        "source": source,
    }


def resolve_colors(
    org_type: str = "general",
    official_vi_hex: Optional[str] = None,
    logo_path: Optional[str | Path] = None,
) -> Dict[str, str]:
    """
    三级优先级自动决策配色：
    1. 官方 VI 标准色 (vi_official)
    2. 校徽主色提取 (logo_extracted)
    3. 机构性质映射 (industry_rule)
    """
    if official_vi_hex:
        return derive_palette(official_vi_hex, source="vi_official")

    if logo_path:
        extracted = extract_logo_primary_color(logo_path)
        if extracted:
            return derive_palette(extracted, source="logo_extracted")

    fallback_hex = INDUSTRY_PRIMARY_COLORS.get(org_type, INDUSTRY_PRIMARY_COLORS["general"])
    return derive_palette(fallback_hex, source="industry_rule")


def main() -> None:
    parser = argparse.ArgumentParser(description="Resolve harmonious PPT color palette.")
    parser.add_argument("--org-type", default="general", choices=list(INDUSTRY_PRIMARY_COLORS.keys()))
    parser.add_argument("--vi-color", default=None, help="Official VI primary HEX color (e.g. #1B3B6F)")
    parser.add_argument("--logo", default=None, help="Optional logo image path for color extraction")
    args = parser.parse_args()

    palette = resolve_colors(org_type=args.org_type, official_vi_hex=args.vi_color, logo_path=args.logo)
    palette_info = {
        "palette": palette,
        "wcag_text_on_bg": round(contrast_ratio(palette["text_dark"], palette["bg_light"]), 2),
        "wcag_white_on_primary": round(contrast_ratio("#FFFFFF", palette["primary"]), 2),
    }
    print(json.dumps(palette_info, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()

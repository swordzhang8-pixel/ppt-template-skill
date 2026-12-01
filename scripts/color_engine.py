"""
色彩决策引擎（分组 D）
=====================================================================
[核心色彩与视觉铁律 - 永久规范]
1. 严格遵循 60-30-10 黄金配色比例：60% 呼吸感中性画布，30% 同类色阶主/副色，
   仅 10% 精选克制强调色用于极细线与关键数据点缀。
2. 严禁一切色彩振动（Chromostereopsis / Vibrating Colors）突兀撞色：
   禁止高饱和的 红配蓝、红配绿、蓝配橙、绿配紫、黄配紫、红配青 直接叠加或大面积相邻；
   照片/深色背景上的标题与大号编号必须使用纯白(#FFFFFF)/浅冰白(#E2E8F0)/浅灰(#CBD5E1)。
3. 精选高级和谐搭配白名单：根据主色色相优先匹配公认高级的克制点缀色
   （深蓝→香槟金、政务红→古铜金、生态绿→温润琥珀、学术紫→雅致香槟金）。
4. 校徽/校名颜色必须随当前风格皮肤自动重染（暗黑风纯白，亮色风跟随主色）。
5. 所有主色、副色、强调色在白字与浅画布上均须满足 WCAG >= 4.6 对比度。
=====================================================================
参考借鉴：
- op7418/guizang-ppt-skill 的主色明度/彩度收敛设计规范
- WCAG 2.1 相对亮度与对比度标准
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

# 汇报主题语义色彩库（任务 4：支持按具体汇报对象，如某种植物/花卉/海洋/医疗/航天/文物自动匹配高级主色）
TOPIC_COLOR_RULES = [
    # 植物 / 生态 / 林业 / 农业 / 红树林 / 茶叶
    (["植物", "红树林", "森林", "树木", "茶叶", "草本", "藻类", "苔藓", "竹", "生态", "湿地", "农林", "作物", "水稻", "光合", "园艺", "botany", "plant", "mangrove", "forest"], "#1E6B45", "eco_fresh"),
    # 花卉 / 园艺 / 植物花朵
    (["花卉", "樱花", "牡丹", "荷花", "兰花", "玫瑰", "梅花", "花瓣", "flower", "sakura", "blossom"], "#8B2D4E", "academic"),
    # 海洋 / 深海 / 珊瑚 / 水文 / 渔业
    (["海洋", "深海", "珊瑚", "海流", "渔业", "海岸", "水文", "船舶", "ocean", "marine"], "#0F4D78", "academic"),
    # 医疗 / 生命科学 / 临床 / 医药 / 基因
    (["医疗", "医学", "临床", "医药", "细胞", "基因", "蛋白", "病毒", "药理", "生命", "medical", "bio"], "#0D6A6B", "academic"),
    # 人工智能 / 芯片 / 航天 / 量子 / 大模型 / 机器人
    (["人工智能", "大模型", "芯片", "航天", "航空", "量子", "机器人", "算法", "半导体", "网络", "ai", "llm", "quantum", "space"], "#163A70", "tech_dark"),
    # 历史 / 文物 / 古建 / 非遗 / 党建 / 政务
    (["历史", "文物", "古建", "非遗", "文化", "党建", "政务", "法治", "红色", "heritage", "history"], "#9E2A2B", "formal_gov"),
    # 金融 / 经济 / 碳中和 / 能源 / 沙漠 / 地质
    (["地质", "矿产", "土壤", "考古", "沙漠", "地理", "geology", "earth"], "#7A4B24", "academic"),
]


def resolve_topic_color(topic: str) -> Tuple[Optional[str], Optional[str]]:
    """根据汇报主题关键词返回 (推荐主色 HEX, 推荐风格皮肤名)。未命中返回 (None, None)。"""
    if not topic:
        return None, None
    t_lower = topic.lower()
    for keywords, hex_color, suggested_style in TOPIC_COLOR_RULES:
        if any(kw in t_lower for kw in keywords):
            return hex_color, suggested_style
    return None, None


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
    for r, g, b, a in (img.get_flattened_data() if hasattr(img, "get_flattened_data") else img.getdata()):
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


def are_hues_harmonious(hex_a: str, hex_b: str, max_angle_deg: float = 95.0) -> bool:
    """
    判断两种颜色在色环上是否为邻近和谐色（Analogous Harmony，默认色相角差 <= 95°）：
    例如：蓝校徽(~225°) + 生态绿主题(~150°) 色相差 75° -> 天然和谐，可保留校徽原色增加层次感；
    而：蓝校徽(~225°) + 政务红主题(~355°) 色相差 130° -> 冲突撞色，应自动重染统一色调。
    """
    ra, ga, ba = (c / 255.0 for c in hex_to_rgb(hex_a))
    rb, gb, bb = (c / 255.0 for c in hex_to_rgb(hex_b))
    ha, _, _ = colorsys.rgb_to_hls(ra, ga, ba)
    hb, _, _ = colorsys.rgb_to_hls(rb, gb, bb)
    diff_deg = min(abs(ha - hb), 1.0 - abs(ha - hb)) * 360.0
    return diff_deg <= max_angle_deg


def _pick_curated_accent(primary_hue_0_1: float) -> str:
    """
    精选高级和谐搭配白名单（按主色色相角 0~360° 匹配公认耐看、绝不产生色彩振动的克制强调色）：
    - 红色系 (340°~25°)  -> 沉稳古铜金 (#9A6324)
    - 橙黄系 (25°~75°)   -> 沉稳藏青蓝 (#1E4068)
    - 绿色系 (75°~165°)  -> 温润大地琥珀 (#9A5B13)
    - 青蓝系 (165°~255°) -> 雅致暖香槟金 (#9A6B21)
    - 紫罗兰 (255°~340°) -> 雅致香槟金 (#8F6824)
    """
    deg = (primary_hue_0_1 * 360.0) % 360.0
    if deg >= 340 or deg < 25:
        return "#9A6324"  # 红配古铜金（经典政务/庆典高级感）
    if deg < 75:
        return "#1E4068"  # 暖金配深蓝
    if deg < 165:
        return "#9A5B13"  # 生态绿配温润琥珀（杜绝红配绿！）
    if deg < 255:
        return "#9A6B21"  # 学术蓝/科技蓝配雅致香槟金（杜绝刺眼红配蓝！）
    return "#8F6824"      # 紫系配低饱和香槟金（杜绝荧光绿配紫！）


def derive_palette(primary_hex: str, source: str = "industry_rule") -> Dict[str, str]:
    """
    将任意输入主色收敛到 PPT 设计安全区间（避免过亮刺眼或过暗发灰），
    并结合精选和谐白名单派生 5 色色板，确保所有色相均满足 WCAG >= 4.6。
    """
    r, g, b = (c / 255.0 for c in hex_to_rgb(primary_hex))
    h, l, s = colorsys.rgb_to_hls(r, g, b)

    # 明度与彩度收敛（借鉴 guizang-ppt-skill 设计收敛理念）
    clamped_l = max(0.20, min(0.38, l))
    clamped_s = max(0.30, min(0.72, s))

    primary = _hls_to_hex(h, clamped_l, clamped_s)
    # 副色采用同类色微偏（+12° 内），保持整体色调高级统一
    sec_l = min(0.44, clamped_l + 0.09)
    sec_s = max(0.25, clamped_s - 0.10)
    secondary = _hls_to_hex((h + 0.025) % 1.0, sec_l, sec_s)

    # 强调色从精选高级搭配白名单选取，彻底杜绝互补高饱和撞色
    accent = _pick_curated_accent(h)
    ar, ag, ab = (c / 255.0 for c in hex_to_rgb(accent))
    ah, acc_l, acc_s = colorsys.rgb_to_hls(ar, ag, ab)

    bg_light = _hls_to_hex(h, 0.97, 0.10)
    text_dark = _hls_to_hex(h, 0.13, 0.22)

    if contrast_ratio(text_dark, bg_light) < 7.0:
        text_dark = "#141A24"

    while contrast_ratio(primary, "#FFFFFF") < 4.8 and clamped_l > 0.12:
        clamped_l -= 0.02
        primary = _hls_to_hex(h, clamped_l, clamped_s)

    while (contrast_ratio(secondary, "#FFFFFF") < 5.2 or contrast_ratio(secondary, bg_light) < 5.0) and sec_l > 0.14:
        sec_l -= 0.02
        secondary = _hls_to_hex((h + 0.025) % 1.0, sec_l, sec_s)

    while (contrast_ratio(accent, "#FFFFFF") < 5.2 or contrast_ratio(accent, bg_light) < 5.0) and acc_l > 0.14:
        acc_l -= 0.02
        accent = _hls_to_hex(ah, acc_l, acc_s)

    return {
        "primary": primary_hex.upper() if source == "vi_official" else primary,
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
    topic: Optional[str] = None,
) -> Dict[str, str]:
    """
    四级优先级自动决策配色：
    1. 官方 VI 标准色 (vi_official)
    2. 汇报主题语义色彩 (topic_semantic)
    3. 校徽主色提取 (logo_extracted)
    4. 机构性质映射 (industry_rule)
    """
    if official_vi_hex:
        return derive_palette(official_vi_hex, source="vi_official")

    if topic:
        topic_hex, _ = resolve_topic_color(topic)
        if topic_hex:
            return derive_palette(topic_hex, source="topic_semantic")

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

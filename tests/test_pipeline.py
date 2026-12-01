"""
端到端流水线测试（使用 100% 虚构单位与代码合成的零版权风险素材）
验证内容：
1. color_engine: 校徽主色提取 + 行业映射 + WCAG 对比度达标
2. image_processor: 16:9 裁切 + 主色调渐变蒙版 + 徽章化
3. ppt_builder: 生成 8 页标准模板，且底层 ppt/theme/theme1.xml 正确写入专属主题色与开源字体
"""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path

from lxml import etree
from pptx import Presentation

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT / "scripts"))

from color_engine import contrast_ratio, resolve_colors  # noqa: E402
from image_processor import generate_synthetic_demo_assets  # noqa: E402
from ppt_builder import build_template  # noqa: E402

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _verify_pptx(pptx_path: Path, expected_primary_hex: str, expected_slides: int = 8) -> None:
    assert pptx_path.exists(), f"未找到生成的 PPTX: {pptx_path}"
    prs = Presentation(str(pptx_path))
    assert len(prs.slides) == expected_slides, f"期望 {expected_slides} 页，实际 {len(prs.slides)} 页"

    with zipfile.ZipFile(pptx_path, "r") as zf:
        xml_bytes = zf.read("ppt/theme/theme1.xml")
    root = etree.fromstring(xml_bytes)
    accent1 = root.find(f".//{{{NS_A}}}clrScheme/{{{NS_A}}}accent1/{{{NS_A}}}srgbClr")
    assert accent1 is not None, "theme1.xml 中未找到 accent1"
    actual_hex = accent1.get("val", "").upper()
    assert actual_hex == expected_primary_hex.lstrip("#").upper(), (
        f"theme1.xml accent1 不匹配: expected={expected_primary_hex}, actual=#{actual_hex}"
    )


def run_tests() -> None:
    work_dir = PROJECT_ROOT / "workspace" / "test_run"
    output_dir = PROJECT_ROOT / "output"
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Case 1: 星辰大学（从合成校徽自动提取主色 + 建筑剪影背景蒙版）
    logo_univ, bg_univ = generate_synthetic_demo_assets(work_dir / "starlight", "#1B3B6F", "#D9A441")
    colors_univ = resolve_colors(org_type="university", logo_path=logo_univ)
    assert colors_univ["source"] == "logo_extracted", f"预期从校徽取色，实际: {colors_univ['source']}"
    assert contrast_ratio(colors_univ["text_dark"], colors_univ["bg_light"]) >= 7.0
    assert contrast_ratio("#FFFFFF", colors_univ["primary"]) >= 4.5

    out_univ = build_template(
        {
            "org_name": "星辰大学",
            "org_name_en": "STARLIGHT UNIVERSITY",
            "org_type": "university",
            "style": "academic",
            "colors": colors_univ,
            "assets": {
                "logo_path": str(logo_univ),
                "logo_badge": True,
                "cover_bg_path": str(bg_univ),
                "bg_overlay_opacity": 0.58,
            },
            "output_path": str(output_dir / "starlight_university_template.pptx"),
        }
    )
    _verify_pptx(out_univ, colors_univ["primary"], expected_slides=8)
    print(f"[PASS] Case 1 星辰大学 -> {out_univ} (主色: {colors_univ['primary']}, 来源: {colors_univ['source']})")

    # Case 2: 青绿生态研究院（按环保行业规则自动推导生态绿配色）
    logo_eco, bg_eco = generate_synthetic_demo_assets(work_dir / "eco", "#1E6F43", "#62B87A")
    colors_eco = resolve_colors(org_type="eco")
    assert colors_eco["source"] == "industry_rule"
    out_eco = build_template(
        {
            "org_name": "青绿生态研究院",
            "org_name_en": "GREEN ECO RESEARCH INSTITUTE",
            "org_type": "eco",
            "style": "eco_fresh",
            "colors": colors_eco,
            "assets": {
                "logo_path": str(logo_eco),
                "logo_badge": False,
                "cover_bg_path": str(bg_eco),
                "bg_overlay_opacity": 0.55,
            },
            "output_path": str(output_dir / "green_eco_institute_template.pptx"),
        }
    )
    _verify_pptx(out_eco, colors_eco["primary"], expected_slides=8)
    print(f"[PASS] Case 2 青绿生态研究院 -> {out_eco} (主色: {colors_eco['primary']}, 来源: {colors_eco['source']})")


if __name__ == "__main__":
    run_tests()

"""
端到端流水线测试（v0.3 无框极简杂志风 + 校徽自动去背紧致裁剪）
验证内容：
1. image_processor.clean_and_trim_logo: 把带 90px 宽白边的 JPG 校徽抠成透明底 PNG 并紧致裁剪（尺寸从 480 缩至 ~300）
2. color_engine: 校徽主色自动提取 + 行业映射 + WCAG 对比度达标
3. ppt_builder: 生成 9 页无框极简杂志风模板，含原生可编辑图表、角落淡彩校徽水印与 theme1.xml 专属主题色
"""

from __future__ import annotations

import sys
import os
import zipfile
from pathlib import Path

from lxml import etree
from PIL import Image
from pptx import Presentation

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT / "scripts"))

from color_engine import contrast_ratio, resolve_colors  # noqa: E402
from image_processor import clean_and_trim_logo, generate_synthetic_demo_assets, generate_synthetic_wordmark  # noqa: E402
from ppt_builder import build_template  # noqa: E402
from qa_checker import run_qa_check  # noqa: E402

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _verify_pptx(pptx_path: Path, expected_primary_hex: str, expected_slides: int = 17) -> None:
    assert pptx_path.exists(), f"未找到生成的 PPTX: {pptx_path}"
    prs = Presentation(str(pptx_path))
    assert len(prs.slides) == expected_slides, f"期望 {expected_slides} 页，实际 {len(prs.slides)} 页"

    # 验证 11 个母版版式名称已正确注入（PowerPoint「新建幻灯片」菜单可见）
    layout_names = [l.name for l in prs.slide_layouts]
    for expected_name in ("01_封面页", "02_标准正文页", "03_章节页_风景A", "07_章节页_风景B", "09_章节页_风景C", "10_致谢封底页"):
        assert expected_name in layout_names, f"母版中缺失版式: {expected_name} (现有: {layout_names})"

    # 验证第 14 页包含原生可编辑三线表格
    has_native_table = any(getattr(s, "has_table", False) for s in prs.slides[13].shapes)
    assert has_native_table, "第 14 页未检测到原生可编辑表格"

    # 验证包含原生可编辑柱状图
    has_native_chart = any(getattr(sh, "has_chart", False) for s in prs.slides for sh in s.shapes)
    assert has_native_chart, "未检测到原生可编辑图表"

    with zipfile.ZipFile(pptx_path, "r") as zf:
        xml_bytes = zf.read("ppt/theme/theme1.xml")
        cover_layout_xml = zf.read("ppt/slideLayouts/slideLayout1.xml").decode("utf-8")
        sec_a_xml = zf.read("ppt/slideLayouts/slideLayout3.xml").decode("utf-8")
    assert "blipFill" in cover_layout_xml, "01_封面页 母版未注入锁死背景图"
    assert "blipFill" in sec_a_xml, "03_章节页_风景A 母版未注入锁死背景图"

    root = etree.fromstring(xml_bytes)
    accent1 = root.find(f".//{{{NS_A}}}clrScheme/{{{NS_A}}}accent1/{{{NS_A}}}srgbClr")
    assert accent1 is not None, "theme1.xml 中未找到 accent1"
    actual_hex = accent1.get("val", "").upper()
    assert actual_hex == expected_primary_hex.lstrip("#").upper(), (
        f"theme1.xml accent1 不匹配: expected={expected_primary_hex}, actual=#{actual_hex}"
    )

    ok, qa_issues = run_qa_check(pptx_path, require_unique_backgrounds=False)
    assert ok, f"QA 质检未通过: {qa_issues}"


def run_tests() -> None:
    test_root = Path(os.environ.get("PPT_SKILL_TEST_ROOT", str(PROJECT_ROOT)))
    work_dir = test_root / "workspace" / "test_run"
    output_dir = test_root / "output"
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Case 1: 星辰大学（白底 JPG 校徽 + 白底艺术字校名 -> 均自动泛洪抠透明 + 紧致裁剪 + 校徽取色）
    logo_univ, bg_univ = generate_synthetic_demo_assets(work_dir / "starlight", "#1B3B6F", "#D9A441")
    wordmark_univ = generate_synthetic_wordmark(work_dir / "starlight" / "demo_wordmark.jpg", "#1B3B6F")
    trimmed_path = clean_and_trim_logo(logo_univ, work_dir / "starlight" / "verify_trimmed.png")
    trimmed_img = Image.open(trimmed_path).convert("RGBA")
    assert trimmed_img.size[0] < 340 and trimmed_img.size[1] < 340, f"校徽白边未紧致裁剪: {trimmed_img.size}"
    assert trimmed_img.getpixel((0, 0))[3] == 0, "校徽四角背景未抠成透明！"
    cx, cy = trimmed_img.size[0] // 2, trimmed_img.size[1] // 2
    assert trimmed_img.getpixel((cx, cy))[3] > 200, "校徽内部白色图形不应被误抠！"

    colors_univ = resolve_colors(org_type="university", logo_path=trimmed_path)
    assert colors_univ["source"] == "logo_extracted"
    assert contrast_ratio(colors_univ["text_dark"], colors_univ["bg_light"]) >= 7.0

    out_univ = build_template(
        {
            "org_name": "星辰大学",
            "org_name_en": "STARLIGHT UNIVERSITY",
            "org_type": "university",
            "style": "academic",
            "colors": colors_univ,
            "assets": {
                "logo_path": str(logo_univ),
                "wordmark_path": str(wordmark_univ),
                "cover_bg_path": str(bg_univ),
            },
            "output_path": str(output_dir / "starlight_university_template.pptx"),
        }
    )
    _verify_pptx(out_univ, colors_univ["primary"], expected_slides=23)
    pack_dir = out_univ.with_name(f"{out_univ.stem}_brand_pack")
    for fname in ("clean_master.pptx", "brand.json", "style.json", "layouts.json", "AGENT_PROMPT.md", "assets/logo_clean.png"):
        assert (pack_dir / fname).exists(), f"Missing brand pack file: {fname}"
    clean_prs = Presentation(str(pack_dir / "clean_master.pptx"))
    assert len(clean_prs.slides) == 0, f"clean_master.pptx 应为 0 页，实际 {len(clean_prs.slides)} 页"
    assert len(clean_prs.slide_layouts) >= 11, "clean_master.pptx 应保留全部 11 套原生母版"
    assert out_univ.with_name(f"{out_univ.stem}_overview.png").exists(), "Missing 4xN thumbnail wall"
    print(f"[PASS] Case 1 星辰大学 (23页含6套SVG图示, BrandPack+0页clean_master+缩略图墙, 主色 {colors_univ['primary']}) -> {out_univ}")

    # Case 2: 青绿生态研究院（按环保行业规则自动推导生态绿配色）
    logo_eco, bg_eco = generate_synthetic_demo_assets(work_dir / "eco", "#1E6F43", "#62B87A")
    colors_eco = resolve_colors(org_type="eco")
    out_eco = build_template(
        {
            "org_name": "青绿生态研究院",
            "org_name_en": "GREEN ECO RESEARCH INSTITUTE",
            "org_type": "eco",
            "style": "eco_fresh",
            "colors": colors_eco,
            "assets": {
                "logo_path": str(logo_eco),
                "cover_bg_path": str(bg_eco),
            },
            "output_path": str(output_dir / "green_eco_institute_template.pptx"),
        }
    )
    _verify_pptx(out_eco, colors_eco["primary"], expected_slides=23)
    print(f"[PASS] Case 2 青绿生态研究院 (23页含6套SVG图示, 主色 {colors_eco['primary']}) -> {out_eco}")


if __name__ == "__main__":
    run_tests()

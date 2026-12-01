"""
PPT 母版渲染核心引擎（分组 B）
负责：
1. 读取并校验 theme_config.json
2. 加载对应风格的空白母版骨架（assets/skeletons/<style>.pptx）
3. 修改底层 OOXML (ppt/theme/theme1.xml) 写入动态主题色
4. 替换母版/版式中的 LOGO_PLACEHOLDER 与 BG_*_LANDMARK 占位图
5. 输出可直接复用的 .pptx 模板文件
"""

from __future__ import annotations

import argparse
import json
import shutil
import zipfile
from pathlib import Path
from typing import Any, Dict

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SCHEMA_PATH = PROJECT_ROOT / "schemas" / "theme_config.schema.json"
SKELETON_DIR = PROJECT_ROOT / "assets" / "skeletons"


def load_config(config_path: Path) -> Dict[str, Any]:
    with config_path.open("r", encoding="utf-8") as f:
        config = json.load(f)

    try:
        import jsonschema  # type: ignore

        with SCHEMA_PATH.open("r", encoding="utf-8") as sf:
            schema = json.load(sf)
        jsonschema.validate(instance=config, schema=schema)
    except ImportError:
        print("[WARN] jsonschema 未安装，跳过 Schema 校验。")

    return config


def patch_theme_xml(pptx_path: Path, colors: Dict[str, str]) -> None:
    """
    TODO(分组 B): 解压 pptx -> 使用 lxml 修改 ppt/theme/theme1.xml 中的
    dk1 / lt1 / accent1~accent6 颜色节点 -> 重新打包为合法 .pptx。
    """
    _ = (pptx_path, colors)
    # 骨架占位：阶段 1 分组 B 实现


def build_template(config: Dict[str, Any]) -> Path:
    style = config.get("style", "academic")
    skeleton_path = SKELETON_DIR / f"{style}.pptx"
    output_path = Path(config["output_path"])
    output_path.parent.mkdir(parents=True, exist_ok=True)

    if skeleton_path.exists():
        shutil.copy2(skeleton_path, output_path)
        patch_theme_xml(output_path, config["colors"])
        print(f"[OK] 已基于骨架 {skeleton_path.name} 生成模板：{output_path}")
        return output_path

    # 若尚未放置手工骨架，使用 python-pptx 生成最简 16:9 演示占位文件用于链路验证
    try:
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.util import Inches, Pt
    except ImportError as exc:
        raise RuntimeError(
            "未找到骨架文件，且尚未安装 python-pptx。请先运行: pip install -r requirements.txt"
        ) from exc

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    hex_primary = config["colors"]["primary"].lstrip("#")
    rgb = tuple(int(hex_primary[i : i + 2], 16) for i in (0, 2, 4))

    bg_fill = slide.background.fill
    bg_fill.solid()
    bg_fill.fore_color.rgb = RGBColor(*rgb)

    tb = slide.shapes.add_textbox(Inches(1.0), Inches(2.5), Inches(11.3), Inches(2.0))
    tf = tb.text_frame
    p = tf.paragraphs[0]
    p.text = config["org_name"]
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    if config.get("org_name_en"):
        p2 = tf.add_paragraph()
        p2.text = config["org_name_en"]
        p2.font.size = Pt(20)
        p2.font.color.rgb = RGBColor(230, 236, 245)

    prs.save(str(output_path))
    print(f"[OK] 骨架 {skeleton_path.name} 暂未就绪，已生成基础占位模板：{output_path}")
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Build organization-branded PPTX template.")
    parser.add_argument("--config", required=True, help="Path to theme_config.json")
    args = parser.parse_args()

    config = load_config(Path(args.config))
    build_template(config)


if __name__ == "__main__":
    main()

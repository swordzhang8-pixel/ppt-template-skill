"""
4×N 全景缩略图总览墙生成器（v2.0）
- 优先路径：若系统已安装 LibreOffice (soffice) + PyMuPDF (fitz)，渲染每页真实像素预览图后拼接为高清全景墙；
- 零依赖回退路径：若未安装 LibreOffice，直接读取 .pptx 内嵌图片、背景色与几何形状结构，使用 Pillow 绘制高颜值结构化缩略图总览墙，保证在任何环境中 100% 一键出图！
"""

from __future__ import annotations

import argparse
import io
import math
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any, List, Optional, Tuple

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from color_engine import hex_to_rgb


def _render_via_libreoffice(pptx_path: Path, tmp_dir: Path, thumb_size: Tuple[int, int]) -> Optional[List[Image.Image]]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    try:
        import fitz  # type: ignore
    except ImportError:
        return None

    pdf_out = tmp_dir / f"{pptx_path.stem}.pdf"
    subprocess.run(
        [soffice, "-env:UserInstallation=" + (tmp_dir.resolve() / ".lo-profile").as_uri(), "--headless", "--convert-to", "pdf", "--outdir", str(tmp_dir), str(pptx_path)],
        check=True,
        timeout=60,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    if not pdf_out.exists():
        return None
    doc = fitz.open(str(pdf_out))
    imgs: List[Image.Image] = []
    for page in doc:
        pix = page.get_pixmap(dpi=110)
        im = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
        imgs.append(im.resize(thumb_size, Image.Resampling.LANCZOS))
    doc.close()
    return imgs


def _extract_layout_bg_rgb(slide: Any) -> Tuple[int, int, int]:
    """尝试读取 slide 或其 slideLayout 的纯色背景。"""
    for target in (slide._element, slide.slide_layout._element):
        nodes = target.xpath(".//*[local-name()='bg']//*[local-name()='srgbClr']")
        if nodes:
            val = nodes[0].get("val")
            if val and len(val) == 6:
                return hex_to_rgb("#" + val)
    return (248, 250, 252)


def _render_via_pillow_fallback(pptx_path: Path, thumb_size: Tuple[int, int]) -> List[Image.Image]:
    """无 LibreOffice 时，基于 .pptx 真实内嵌图片与形状几何绘制高质感缩略图。"""
    prs = Presentation(str(pptx_path))
    sw = float(prs.slide_width)
    sh = float(prs.slide_height)
    tw, th = thumb_size
    thumbs: List[Image.Image] = []

    for slide in prs.slides:
        bg_rgb = _extract_layout_bg_rgb(slide)
        canvas = Image.new("RGB", (tw, th), bg_rgb)
        draw = ImageDraw.Draw(canvas, "RGBA")

        # 若 slideLayout 有背景图，也尝试铺底
        for blip in slide.slide_layout._element.xpath(".//*[local-name()='bg']//*[local-name()='blip']"):
            r_id = next((v for k, v in blip.attrib.items() if k.endswith("}embed")), None)
            if r_id and r_id in slide.slide_layout.part.rels:
                try:
                    blob = slide.slide_layout.part.rels[r_id].target_part.blob
                    bg_im = Image.open(io.BytesIO(blob)).convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
                    canvas.paste(bg_im, (0, 0))
                    draw = ImageDraw.Draw(canvas, "RGBA")
                except Exception:
                    pass

        for shape in slide.shapes:
            try:
                x1 = int(round((shape.left / sw) * tw))
                y1 = int(round((shape.top / sh) * th))
                x2 = int(round(((shape.left + shape.width) / sw) * tw))
                y2 = int(round(((shape.top + shape.height) / sh) * th))
                w_px = max(1, x2 - x1)
                h_px = max(1, y2 - y1)

                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    im = Image.open(io.BytesIO(shape.image.blob)).convert("RGBA")
                    im = im.resize((w_px, h_px), Image.Resampling.LANCZOS)
                    canvas.paste(im, (x1, y1), im if im.mode == "RGBA" else None)
                    draw = ImageDraw.Draw(canvas, "RGBA")
                else:
                    # 绘制填充矩形/色块与极简文本占位条
                    fill_nodes = shape._element.xpath("./*[local-name()='spPr']/*[local-name()='solidFill']/*[local-name()='srgbClr']")
                    if fill_nodes:
                        rgb = hex_to_rgb("#" + fill_nodes[0].get("val"))
                        draw.rectangle([x1, y1, x2, y2], fill=(*rgb, 230))
                    if shape.has_text_frame and shape.text_frame.text.strip():
                        # 用柔和半透明线条代表文字排版密度
                        is_dark_bg = (0.299 * bg_rgb[0] + 0.587 * bg_rgb[1] + 0.114 * bg_rgb[2]) < 120
                        bar_c = (240, 245, 255, 165) if is_dark_bg else (30, 41, 59, 130)
                        line_h = max(2, min(6, h_px // 5))
                        n_lines = min(4, max(1, len(shape.text_frame.paragraphs)))
                        for li in range(n_lines):
                            ly = y1 + 3 + li * (line_h + 4)
                            if ly + line_h < y2:
                                bar_w = int(w_px * (0.85 if li == 0 else 0.68))
                                draw.rectangle([x1 + 3, ly, min(x2 - 2, x1 + 3 + bar_w), ly + line_h], fill=bar_c)
            except Exception:
                continue

        thumbs.append(canvas)
    return thumbs


def generate_thumbnail_wall(
    pptx_path: Path,
    out_path: Optional[Path] = None,
    cols: int = 4,
    thumb_size: Tuple[int, int] = (400, 225),
) -> Path:
    """将 .pptx 全部幻灯片拼成一张 4×N 高清全景缩略图总览墙 PNG。"""
    target = out_path or pptx_path.with_name(f"{pptx_path.stem}_overview.png")
    approximate = False
    with tempfile.TemporaryDirectory(prefix="thumb_wall_") as td:
        try:
            thumbs = _render_via_libreoffice(pptx_path, Path(td), thumb_size)
        except (subprocess.SubprocessError, OSError) as exc:
            print(f"[WARN] LibreOffice preview failed: {exc}")
            thumbs = None
        if not thumbs:
            approximate = True
            print("[WARN] Approximate geometry overview; text, masters and animations require an Office/LibreOffice render.")
            thumbs = _render_via_pillow_fallback(pptx_path, thumb_size)

    n = len(thumbs)
    if n == 0:
        raise ValueError("Presentation has 0 slides.")

    rows = math.ceil(n / cols)
    tw, th = thumb_size
    pad = 24
    header_h = 56
    wall_w = pad + cols * (tw + pad)
    wall_h = header_h + pad + rows * (th + pad + 18)

    wall = Image.new("RGB", (wall_w, wall_h), (18, 22, 30))
    draw = ImageDraw.Draw(wall)
    draw.rectangle([0, 0, wall_w, header_h], fill=(12, 16, 24))
    draw.text((pad, 18), f"{'APPROXIMATE GEOMETRY' if approximate else 'RENDERED OVERVIEW'}  |  {pptx_path.name}  ({n} slides)", fill=(226, 232, 240))

    for idx, im in enumerate(thumbs):
        r, c = divmod(idx, cols)
        x = pad + c * (tw + pad)
        y = header_h + pad + r * (th + pad + 18)
        # 柔和边框投影
        draw.rectangle([x - 2, y - 2, x + tw + 2, y + th + 2], fill=(45, 55, 72))
        wall.paste(im, (x, y))
        # 页码角标
        draw.rectangle([x, y + th + 4, x + 46, y + th + 20], fill=(30, 41, 59))
        draw.text((x + 8, y + th + 6), f"{idx + 1:02d}", fill=(203, 213, 225))

    target.parent.mkdir(parents=True, exist_ok=True)
    wall.save(target, format="PNG")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate a 4xN thumbnail overview wall for a PPTX template.")
    parser.add_argument("--pptx", required=True, help="Path to .pptx file")
    parser.add_argument("--out", default="", help="Output PNG path")
    parser.add_argument("--cols", type=int, default=4, help="Number of columns (default: 4)")
    args = parser.parse_args()
    out = Path(args.out) if args.out else None
    result = generate_thumbnail_wall(Path(args.pptx), out_path=out, cols=args.cols)
    print(f"[OK] 全景缩略图总览墙已生成：{result}")


if __name__ == "__main__":
    main()

"""
视觉自检预览渲染器（分组 G）
负责：
1. 调用系统 LibreOffice (soffice --headless) 将 .pptx 转为 .pdf
2. 使用 PyMuPDF (fitz) 将 PDF 每页导出为 PNG，供多模态 Agent 进行排版与对比度验收
"""

from __future__ import annotations

import argparse
import shutil
import subprocess
from pathlib import Path


def render_pptx_to_pngs(pptx_path: Path, out_dir: Path, dpi: int = 150) -> list[Path]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("未检测到 LibreOffice (soffice)，请先安装并将其加入 PATH。")

    out_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [soffice, "-env:UserInstallation=" + (out_dir.resolve() / ".lo-profile").as_uri(), "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
        check=True,
        timeout=60,
    )
    pdf_path = out_dir / f"{pptx_path.stem}.pdf"

    try:
        import fitz  # PyMuPDF
    except ImportError as exc:
        raise RuntimeError("请安装 PyMuPDF: pip install pymupdf") from exc

    doc = fitz.open(pdf_path)
    png_paths: list[Path] = []
    for idx, page in enumerate(doc, start=1):
        pix = page.get_pixmap(dpi=dpi)
        png_path = out_dir / f"slide_{idx:02d}.png"
        pix.save(str(png_path))
        png_paths.append(png_path)
    return png_paths


def main() -> None:
    parser = argparse.ArgumentParser(description="Render PPTX slides to PNG images for visual QA.")
    parser.add_argument("--pptx", required=True, help="Path to generated .pptx file")
    parser.add_argument("--out", required=True, help="Directory to save preview PNGs")
    args = parser.parse_args()

    paths = render_pptx_to_pngs(Path(args.pptx), Path(args.out))
    print(f"[OK] 已导出 {len(paths)} 张预览图至 {args.out}")


if __name__ == "__main__":
    main()

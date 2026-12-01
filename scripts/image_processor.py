"""
图像美学预处理模块（分组 C）
负责：
1. 标志性建筑/风景图 16:9 居中智能裁切（1920x1080）
2. 左深右透的主色调水平渐变蒙版：左侧保证大标题高对比度清晰可读，右侧适度露出建筑/风景轮廓
3. 校徽透明底自动检测 + 白色圆角徽章底托（优雅解决 JPG 白底校徽贴在深色封面上的白块问题）
4. 零版权风险的虚构素材生成器（仅用于离线单测与开源 Demo 演示）
"""

from __future__ import annotations

from pathlib import Path
from typing import Tuple

from PIL import Image, ImageDraw, ImageFilter

from color_engine import hex_to_rgb


def crop_to_16_9(
    image_path: str | Path,
    output_path: str | Path,
    target_size: Tuple[int, int] = (1920, 1080),
) -> Path:
    """将图片按 16:9 居中裁切并缩放至目标分辨率。"""
    img = Image.open(image_path).convert("RGB")
    w, h = img.size
    target_ratio = 16 / 9
    current_ratio = w / h

    if current_ratio > target_ratio:
        new_w = int(h * target_ratio)
        left = (w - new_w) // 2
        img = img.crop((left, 0, left + new_w, h))
    else:
        new_h = int(w / target_ratio)
        top = (h - new_h) // 2
        img = img.crop((0, top, w, top + new_h))

    img = img.resize(target_size, Image.Resampling.LANCZOS)
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out, quality=92)
    return out


def apply_color_overlay(
    image_path: str | Path,
    output_path: str | Path,
    primary_hex: str,
    opacity: float = 0.60,
    blur_radius: float = 1.2,
) -> Path:
    """
    为 16:9 建筑/风景图叠加「左深右透」的主色调渐变蒙版。
    - 左侧（文字区）不透明度最高：min(0.92, opacity + 0.25)
    - 右侧（建筑展示区）不透明度较轻：max(0.25, opacity - 0.20)
    """
    base = Image.open(image_path).convert("RGBA")
    if blur_radius > 0:
        base = base.filter(ImageFilter.GaussianBlur(radius=blur_radius))

    w, h = base.size
    pr, pg, pb = hex_to_rgb(primary_hex)
    # 将蒙版底色略微压暗 20%，增强封面高级感与白字对比度
    mr, mg, mb = int(pr * 0.78), int(pg * 0.78), int(pb * 0.78)

    left_alpha = int(255 * min(0.92, opacity + 0.25))
    right_alpha = int(255 * max(0.25, opacity - 0.20))

    # 构造 1px 高的水平渐变条再拉伸至整图，速度极快
    grad_line = Image.new("RGBA", (w, 1))
    grad_pixels = []
    for x in range(w):
        t = x / max(1, w - 1)
        # 平滑缓动曲线，让左侧文字区域保持更稳的深色遮罩
        eased = t * t
        alpha = int(left_alpha * (1 - eased) + right_alpha * eased)
        grad_pixels.append((mr, mg, mb, alpha))
    grad_line.putdata(grad_pixels)
    overlay = grad_line.resize((w, h), Image.Resampling.BILINEAR)

    composed = Image.alpha_composite(base, overlay).convert("RGB")
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    composed.save(out, quality=92)
    return out


def has_transparent_background(logo_path: str | Path) -> bool:
    """检测 Logo 四角是否存在透明像素，用于判断是否需要加徽章底托。"""
    img = Image.open(logo_path).convert("RGBA")
    w, h = img.size
    corners = [
        img.getpixel((0, 0)),
        img.getpixel((w - 1, 0)),
        img.getpixel((0, h - 1)),
        img.getpixel((w - 1, h - 1)),
    ]
    return any(px[3] < 200 for px in corners)


def wrap_logo_with_badge(
    logo_path: str | Path,
    output_path: str | Path,
    force_badge: bool = False,
    padding_ratio: float = 0.16,
) -> Path:
    """
    为校徽/Logo 生成统一干净的 PNG：
    - 若原图无透明底（或 force_badge=True），自动包裹带轻微圆角的纯白半透明徽章底托。
    - 若原图已有透明底且 force_badge=False，直接输出规范化的透明 PNG。
    """
    logo = Image.open(logo_path).convert("RGBA")
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    if has_transparent_background(logo_path) and not force_badge:
        logo.save(out, format="PNG")
        return out

    # 限制最大边长，保持清晰且不过大
    logo.thumbnail((420, 420), Image.Resampling.LANCZOS)
    lw, lh = logo.size
    pad = max(14, int(max(lw, lh) * padding_ratio))
    cw, ch = lw + pad * 2, lh + pad * 2

    canvas = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
    draw = ImageDraw.Draw(canvas)
    radius = min(cw, ch) // 5
    draw.rounded_rectangle(
        [(0, 0), (cw - 1, ch - 1)],
        radius=radius,
        fill=(255, 255, 255, 242),
        outline=(225, 232, 240, 255),
        width=2,
    )
    canvas.alpha_composite(logo, (pad, pad))
    canvas.save(out, format="PNG")
    return out


def prepare_background(
    raw_bg_path: str | Path,
    work_dir: str | Path,
    primary_hex: str,
    opacity: float = 0.60,
    tag: str = "cover",
) -> Path:
    """一键流水线：16:9 裁切 -> 主色调渐变蒙版美化。"""
    work = Path(work_dir)
    cropped = crop_to_16_9(raw_bg_path, work / f"{tag}_cropped.jpg")
    return apply_color_overlay(cropped, work / f"{tag}_styled.jpg", primary_hex, opacity=opacity)


def generate_synthetic_demo_assets(out_dir: str | Path, primary_hex: str, accent_hex: str) -> Tuple[Path, Path]:
    """
    生成完全虚构、零版权风险的测试校徽与现代建筑剪影风景图，
    仅用于单元测试与开源 README Demo 展示。
    """
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)

    pr, pg, pb = hex_to_rgb(primary_hex)
    ar, ag, ab = hex_to_rgb(accent_hex)

    # 1. 虚构徽章（纯几何图形，无任何真实机构元素）
    logo_path = out / "demo_logo.png"
    logo_img = Image.new("RGBA", (320, 320), (0, 0, 0, 0))
    d = ImageDraw.Draw(logo_img)
    d.ellipse([16, 16, 304, 304], fill=(pr, pg, pb, 255), outline=(ar, ag, ab, 255), width=10)
    d.ellipse([42, 42, 278, 278], outline=(255, 255, 255, 220), width=4)
    # 抽象星芒/建筑尖顶
    d.polygon([(160, 72), (190, 150), (242, 160), (190, 178), (160, 246), (130, 178), (78, 160), (130, 150)], fill=(255, 255, 255, 245))
    logo_img.save(logo_path, format="PNG")

    # 2. 虚构校园/机构现代建筑剪影图 (1920x1080)
    bg_path = out / "demo_landmark.jpg"
    bg_img = Image.new("RGB", (1920, 1080), (240, 244, 248))
    bd = ImageDraw.Draw(bg_img)
    # 天空柔和渐变
    for y in range(1080):
        ratio = y / 1080
        r = int(210 * (1 - ratio) + 120 * ratio)
        g = int(224 * (1 - ratio) + 148 * ratio)
        b = int(238 * (1 - ratio) + 178 * ratio)
        bd.line([(0, y), (1920, y)], fill=(r, g, b))
    # 右侧抽象现代建筑群剪影
    buildings = [
        (1060, 420, 1240, 1080, (70, 92, 118)),
        (1210, 260, 1460, 1080, (52, 74, 102)),
        (1430, 350, 1650, 1080, (64, 86, 112)),
        (1620, 490, 1850, 1080, (82, 104, 128)),
    ]
    for x0, y0, x1, y1, color in buildings:
        bd.rectangle([x0, y0, x1, y1], fill=color)
        # 玻璃幕墙线条
        for wx in range(x0 + 24, x1 - 16, 28):
            bd.line([(wx, y0 + 20), (wx, y1)], fill=(195, 212, 230), width=2)
    bg_img.save(bg_path, quality=92)

    return logo_path, bg_path

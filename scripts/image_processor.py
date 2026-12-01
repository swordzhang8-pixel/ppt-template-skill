"""
图像美学预处理模块（分组 C）
负责：
1. 标志性建筑/风景图 16:9 智能居中裁切
2. 叠加主色调渐变蒙版 / 半透明暗色遮罩，避免背景太花导致文字不清
3. 校徽透明底检测与白色圆角徽章底托生成
"""

from __future__ import annotations

from pathlib import Path
from typing import Tuple


def crop_to_16_9(image_path: str | Path, output_path: str | Path, target_size: Tuple[int, int] = (1920, 1080)) -> Path:
    """将图片按 16:9 居中裁切并缩放至目标分辨率。"""
    from PIL import Image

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
    opacity: float = 0.55,
) -> Path:
    """TODO(分组 C): 为 16:9 建筑背景图叠加主色调渐变蒙版。"""
    raise NotImplementedError("分组 C 待实现：主色调渐变蒙版叠加")


def wrap_logo_with_badge(logo_path: str | Path, output_path: str | Path) -> Path:
    """TODO(分组 C): 检测非透明底校徽并包裹纯白圆角徽章底托。"""
    raise NotImplementedError("分组 C 待实现：校徽徽章化处理")

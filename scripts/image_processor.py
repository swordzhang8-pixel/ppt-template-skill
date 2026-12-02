"""
图像美学预处理模块（分组 C - v0.3 杂志编辑风 & 校徽无框自动裁剪）
负责：
1. 校徽智能无框处理（clean_and_trim_logo）：
   - 自动检测并泛洪去除外围白色/纯色背景（BFS Flood-Fill），无任何多余边框底托
   - 自动 getbbox() 紧致裁剪四周空白像素，呈现出“原生插入、自然融入”的高级观感
2. 内页淡彩校徽水印生成（make_logo_watermark）：
   - 生成 5% 极低透明度的超大校徽水印，还原顶尖高校/机构官方 PPT 的高级仪式感
3. 杂志级羽化融合封面背景（make_editorial_cover_bg）：
   - 保留右侧标志性建筑/风景的高清通透色彩，左侧平滑羽化自然融入画布，无生硬矩形切割线
4. 零版权风险的虚构素材生成器（仅用于离线测试）
"""

from __future__ import annotations

from collections import deque
from pathlib import Path
from typing import Optional, Tuple

from PIL import Image, ImageDraw, ImageFilter

from color_engine import hex_to_rgb


def crop_to_aspect(
    image_path: str | Path,
    target_size: Tuple[int, int] = (1920, 1080),
) -> Image.Image:
    """将图片按目标比例居中裁切并高质量缩放，返回 RGB Image。"""
    img = Image.open(image_path).convert("RGB")
    w, h = img.size
    tw, th = target_size
    target_ratio = tw / th
    current_ratio = w / h

    if current_ratio > target_ratio:
        new_w = int(h * target_ratio)
        left = (w - new_w) // 2
        img = img.crop((left, 0, left + new_w, h))
    else:
        new_h = int(w / target_ratio)
        top = (h - new_h) // 2
        img = img.crop((0, top, w, top + new_h))

    return img.resize(target_size, Image.Resampling.LANCZOS)


def clean_and_trim_logo(
    logo_path: str | Path,
    output_path: str | Path,
    color_tolerance: int = 36,
    max_size: int = 512,
) -> Path:
    """
    校徽/Logo 无框自然融合处理：
    1. 若原图不透明（例如白底或浅灰底 JPG），从图像四边执行 BFS 泛洪算法，
       精准抠除与边缘同色的外部背景（保留校徽内部的白色图形不被误抠）。
    2. 对 Alpha 通道做轻微柔化抗锯齿。
    3. 自动 getbbox() 紧致裁剪掉四周所有多余透明空白，绝不加任何多余外框。
    """
    img = Image.open(logo_path).convert("RGBA")
    img.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
    w, h = img.size
    px = img.load()

    # 检查四角是否已经有透明通道
    corners = [px[0, 0], px[w - 1, 0], px[0, h - 1], px[w - 1, h - 1]]
    already_transparent = sum(1 for c in corners if c[3] < 180) >= 2

    if not already_transparent:
        # 取左上角像素作为背景基准色（通常是白色或极浅底色）
        bg_r, bg_g, bg_b, _ = px[0, 0]

        def is_bg_like(r: int, g: int, b: int, a: int) -> bool:
            if a < 128:
                return True
            return (
                abs(r - bg_r) <= color_tolerance
                and abs(g - bg_g) <= color_tolerance
                and abs(b - bg_b) <= color_tolerance
            )

        visited = bytearray(w * h)
        queue: deque[Tuple[int, int]] = deque()

        # 从四条边界入队，确保只抠外部背景，不伤内部白色图案
        for x in range(w):
            for y in (0, h - 1):
                if is_bg_like(*px[x, y]):
                    visited[y * w + x] = 1
                    queue.append((x, y))
        for y in range(h):
            for x in (0, w - 1):
                idx = y * w + x
                if not visited[idx] and is_bg_like(*px[x, y]):
                    visited[idx] = 1
                    queue.append((x, y))

        while queue:
            cx, cy = queue.popleft()
            px[cx, cy] = (0, 0, 0, 0)
            for nx, ny in ((cx - 1, cy), (cx + 1, cy), (cx, cy - 1), (cx, cy + 1)):
                if 0 <= nx < w and 0 <= ny < h:
                    nidx = ny * w + nx
                    if not visited[nidx] and is_bg_like(*px[nx, ny]):
                        visited[nidx] = 1
                        queue.append((nx, ny))

        # 轻微平滑 Alpha 边缘，消除锯齿
        r_ch, g_ch, b_ch, a_ch = img.split()
        a_ch = a_ch.filter(ImageFilter.GaussianBlur(radius=0.6))
        img = Image.merge("RGBA", (r_ch, g_ch, b_ch, a_ch))

    # 紧致裁剪：彻底去掉四周多余透明留白
    bbox = img.getbbox()
    if bbox:
        img = img.crop(bbox)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out, format="PNG")
    return out


def extract_colored_wordmark(
    wordmark_path: str | Path,
    output_path: str | Path,
    target_hex: str,
    crop_right_ratio: float = 0.0,
) -> Path:
    """
    智能处理「深底白字」的官方校名/横幅图（如蓝底白字、红底白字官网 Logo）：
    将浅色/白色字形平滑提取为 Alpha 透明度，并重染为 target_hex（如本单位主色），
    输出零底色、零杂边、紧致裁剪的透明底 PNG。
    """
    raw = Image.open(wordmark_path).convert("RGBA")
    if crop_right_ratio > 0:
        w, h = raw.size
        raw = raw.crop((int(w * crop_right_ratio), 0, w, h))

    # 若原图较小则 2x~3x 超分抗锯齿
    if raw.width < 500:
        raw = raw.resize((raw.width * 3, raw.height * 3), Image.Resampling.LANCZOS)

    tr, tg, tb = hex_to_rgb(target_hex)
    out_img = Image.new("RGBA", raw.size, (0, 0, 0, 0))
    src_px = raw.load()
    dst_px = out_img.load()

    for y in range(raw.height):
        for x in range(raw.width):
            r, g, b, a = src_px[x, y]
            if a < 30:
                continue
            lum = min(r, g, b)
            if lum > 40:
                alpha = min(255, int((lum - 40) / 215.0 * 255))
                dst_px[x, y] = (tr, tg, tb, alpha)

    bbox = out_img.getbbox()
    if bbox:
        out_img = out_img.crop(bbox)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out_img.save(out, format="PNG")
    return out


def is_monochrome_logo(img_path: str | Path) -> bool:
    """
    判断透明底 Logo/校徽是否为单色系（如单色校徽、纯色书法校名）：
    统计非透明且有彩度像素的色相分散度，若集中于单一色相（或纯黑白灰）则返回 True，
    以便在不同风格皮肤（如暗黑风纯白、政务风正红）下自动安全重染。
    """
    import colorsys

    img = Image.open(img_path).convert("RGBA")
    img.thumbnail((96, 96), Image.Resampling.BILINEAR)
    hues = []
    data = img.get_flattened_data() if hasattr(img, "get_flattened_data") else img.getdata()
    for r, g, b, a in data:
        if a < 120:
            continue
        h, l, s = colorsys.rgb_to_hls(r / 255.0, g / 255.0, b / 255.0)
        if s > 0.22 and 0.08 < l < 0.92:
            hues.append(int(h * 12) % 12)  # 12 色相桶
    if not hues:
        return True
    from collections import Counter
    top_count = Counter(hues).most_common(1)[0][1]
    return (top_count / len(hues)) >= 0.78


def add_subtle_darkmode_backing(logo_path: str | Path, output_path: str | Path) -> Path:
    """为多彩院徽在暗黑皮肤下添加紧贴图形的极浅微光衬底，避免深色外环融进暗色画布。"""
    logo = Image.open(logo_path).convert("RGBA")
    w, h = logo.size
    pad = max(6, int(max(w, h) * 0.05))
    canvas = Image.new("RGBA", (w + pad * 2, h + pad * 2), (0, 0, 0, 0))
    draw = ImageDraw.Draw(canvas)
    draw.ellipse([(0, 0), (w + pad * 2 - 1, h + pad * 2 - 1)], fill=(248, 250, 252, 235))
    canvas.alpha_composite(logo, (pad, pad))
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out, format="PNG")
    return out


def prepare_logo_preserve_original(src_path: str | Path, output_path: str | Path) -> Path:
    """
    保留原图、跳过去背模式（skip_logo_bg_removal=True）：
    完整保留原始透明通道与内部细节，不做四边泛洪去背（仅对已有透明边的 PNG 裁剪外部纯透明留白），
    适用于自带透明底、封闭复杂图形、混合背景或含精细小字的标志。
    """
    img = Image.open(src_path).convert("RGBA")
    bbox = img.getbbox()
    if bbox:
        img = img.crop(bbox)
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out, format="PNG")
    return out


def inspect_logo_integrity(raw_path: str | Path, processed_path: Optional[str | Path] = None) -> List[str]:
    """
    标志素材完整性检查：
    1. 检查是否疑似“透明转黑底”发黑损坏（极黑像素占比异常偏高）；
    2. 检查处理后是否残留纯白不透明矩形边框（去背失败）；
    3. 对比处理前后有效前景像素比例，拦截细字被啃伤或内部镂空被误填充。
    返回告警列表（空列表表示通过）。
    """
    warnings: List[str] = []
    target_path = Path(processed_path) if processed_path else Path(raw_path)
    if not target_path.exists():
        return [f"标志文件不存在: {target_path}"]

    with Image.open(target_path) as im_t:
        rgba = im_t.convert("RGBA")
        w, h = rgba.size
        px = rgba.load()
        data = list(rgba.get_flattened_data() if hasattr(rgba, "get_flattened_data") else rgba.getdata())

    opaque = [(r, g, b) for r, g, b, a in data if a > 30]
    if not opaque:
        return ["标志处理后完全透明（所有内容丢失），请开启 skip_logo_bg_removal=true 保留原图！"]

    very_dark = sum(1 for r, g, b in opaque if (0.299 * r + 0.587 * g + 0.114 * b) < 25)
    if (very_dark / len(opaque)) >= 0.85:
        warnings.append("标志非透明区域 85%+ 接近纯黑，疑似透明 PNG 误转 JPG 导致黑底损坏，请检查原图！")

    # 检查四个角点是否全是不透明纯白（疑似残留白底矩形）
    corners = [px[0, 0], px[w - 1, 0], px[0, h - 1], px[w - 1, h - 1]]
    if all(a > 220 and (0.299 * r + 0.587 * g + 0.114 * b) >= 242 for r, g, b, a in corners):
        warnings.append("标志四角仍为不透明纯白，疑似存在白底矩形残留（建议提供透明底 PNG 或检查背景色）。")

    # 若提供处理前后双图，对比非白有效前景像素变化率
    if processed_path and Path(raw_path).exists() and Path(raw_path).resolve() != target_path.resolve():
        with Image.open(raw_path) as im_r:
            raw_rgba = im_r.convert("RGBA")
            raw_bbox = raw_rgba.getbbox()
            if raw_bbox:
                raw_rgba = raw_rgba.crop(raw_bbox)
            raw_rgba = raw_rgba.resize(rgba.size, Image.Resampling.LANCZOS)
            raw_data = list(raw_rgba.get_flattened_data() if hasattr(raw_rgba, "get_flattened_data") else raw_rgba.getdata())
        def normalized_ink(image):
            from PIL import ImageChops
            alpha = image.getchannel("A").point(lambda value: 255 if value > 30 else 0)
            ink = image.convert("L").point(lambda value: 255 if value < 235 else 0)
            mask = ImageChops.multiply(alpha, ink)
            bbox = mask.getbbox()
            if bbox is None:
                return 0
            mask = mask.crop(bbox).resize((256, 256), Image.Resampling.LANCZOS)
            return sum(mask.get_flattened_data() if hasattr(mask, "get_flattened_data") else mask.getdata()) / 255
        raw_ink = normalized_ink(raw_rgba)
        proc_ink = normalized_ink(rgba)
        if raw_ink > 50:
            ratio = proc_ink / raw_ink
            if ratio < 0.35:
                warnings.append(f"标志去背后有效前景像素骤降至 {ratio*100:.0f}%，疑似细字/镂空被过度擦除，建议开启 skip_logo_bg_removal=true！")
            elif ratio > 1.85:
                warnings.append(f"标志处理后前景像素激增至 {ratio*100:.0f}%，疑似内部镂空背景被误填充！")

    return warnings


def recolor_transparent_png(src_path: str | Path, output_path: str | Path, target_hex: str) -> Path:
    """
    将单色透明底 PNG 重染为 target_hex（用于暗黑风纯白校徽/书法校名、政务红/生态绿变色）。
    智能兼容「封闭圆环校徽」（圆环内部残留纯白底色）：若检测到非透明区域同时含大量纯白内底与深色线条，
    自动按亮度反比镂空纯白内底，避免染色后糊成实心圆饼！
    """
    img = Image.open(src_path).convert("RGBA")
    tr, tg, tb = hex_to_rgb(target_hex)
    data = list(img.get_flattened_data() if hasattr(img, "get_flattened_data") else img.getdata())

    opaque_cnt = 0
    white_cnt = 0
    dark_cnt = 0
    for r, g, b, a in data:
        if a > 30:
            opaque_cnt += 1
            lum = 0.299 * r + 0.587 * g + 0.114 * b
            if lum >= 235:
                white_cnt += 1
            elif lum <= 180:
                dark_cnt += 1

    has_enclosed_white_bg = (
        opaque_cnt > 0 and (white_cnt / opaque_cnt) >= 0.15 and (dark_cnt / opaque_cnt) >= 0.08
    )

    if has_enclosed_white_bg:
        new_px = []
        for r, g, b, a in data:
            if a <= 15:
                new_px.append((tr, tg, tb, 0))
            else:
                lum = 0.299 * r + 0.587 * g + 0.114 * b
                ink = max(0.0, min(1.0, (245.0 - lum) / 145.0))
                new_px.append((tr, tg, tb, int(round(a * ink))))
        recolored = Image.new("RGBA", img.size)
        recolored.putdata(new_px)
    else:
        _, _, _, a = img.split()
        recolored = Image.new("RGBA", img.size, (tr, tg, tb, 255))
        recolored.putalpha(a)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    recolored.save(out, format="PNG")
    return out


def generate_motif_overlay(
    output_path: str | Path,
    motif_type: str,
    tint_hex: str,
    is_dark: bool = False,
    size: Tuple[int, int] = (1920, 1080),
) -> Optional[Path]:
    """
    生成极克制的角落文化纹样透明 PNG（仅占边缘留白区，正文中央 100% 干净零干扰）：
    - wave      : 海洋/生态平滑水波纹与等高细线
    - tech_grid : 科技/工科极细坐标点阵与十字准星
    - classic   : 政务/人文极简中式几何回纹角饰
    """
    if motif_type == "none":
        return None

    import math

    w, h = size
    tr, tg, tb = (255, 255, 255) if is_dark else hex_to_rgb(tint_hex)
    alpha_line = 38 if is_dark else 34
    alpha_dot = 46 if is_dark else 42

    canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(canvas)

    if motif_type == "wave":
        # 左下角与右下角柔和生态/海洋等高水波纹
        for idx in range(5):
            base_y = h - 78 + idx * 16
            pts = []
            for x in range(0, int(w * 0.48), 16):
                amp = 14.0 * (1.0 - x / (w * 0.48))
                y = base_y + amp * math.sin(x * 0.012 + idx * 0.65)
                pts.append((x, y))
            if len(pts) >= 2:
                draw.line(pts, fill=(tr, tg, tb, max(10, alpha_line - idx * 2)), width=2)

        # 右上角极淡 3 条弧形水波
        for idx in range(3):
            base_y = 148 + idx * 14
            pts = []
            for x in range(int(w * 0.72), w + 16, 16):
                progress = (x - w * 0.72) / (w * 0.28)
                y = base_y + 10.0 * progress * math.cos(x * 0.015 + idx * 0.8)
                pts.append((x, y))
            if len(pts) >= 2:
                draw.line(pts, fill=(tr, tg, tb, max(10, alpha_line - idx * 3)), width=2)

    elif motif_type == "tech_grid":
        # 右上角与左下角精密工程坐标点阵 + 十字准星
        for gx in range(w - 340, w - 50, 32):
            for gy in range(125, 255, 32):
                draw.ellipse([gx - 2, gy - 2, gx + 2, gy + 2], fill=(tr, tg, tb, alpha_dot))
        for gx in range(72, 360, 36):
            for gy in range(h - 175, h - 75, 36):
                draw.line([(gx - 5, gy), (gx + 5, gy)], fill=(tr, tg, tb, alpha_line), width=1)
                draw.line([(gx, gy - 5), (gx, gy + 5)], fill=(tr, tg, tb, alpha_line), width=1)

    elif motif_type == "blossom":
        # 花卉 / 校花意象：左下角与右上角舒展五瓣花朵 + 纤细枝蔓（按当前主题和谐色调渲染）
        def _draw_flower(cx: float, cy: float, radius: float, rot_deg: float, alpha_v: int) -> None:
            for k in range(5):
                ang = math.radians(rot_deg + k * 72.0)
                px = cx + radius * 0.58 * math.cos(ang)
                py = cy + radius * 0.58 * math.sin(ang)
                # 勾勒舒展的五瓣花朵轮廓
                left_a = ang - 0.42
                right_a = ang + 0.42
                tip_x = cx + radius * math.cos(ang)
                tip_y = cy + radius * math.sin(ang)
                l_x = cx + radius * 0.55 * math.cos(left_a)
                l_y = cy + radius * 0.55 * math.sin(left_a)
                r_x = cx + radius * 0.55 * math.cos(right_a)
                r_y = cy + radius * 0.55 * math.sin(right_a)
                draw.polygon([(cx, cy), (l_x, l_y), (tip_x, tip_y), (r_x, r_y)], fill=(tr, tg, tb, max(8, alpha_v // 2)), outline=(tr, tg, tb, alpha_v))
                # 花蕊细线
                draw.line([(cx, cy), (px, py)], fill=(tr, tg, tb, alpha_v), width=2)
            draw.ellipse([cx - 8, cy - 8, cx + 8, cy + 8], fill=(tr, tg, tb, alpha_v))

        # 左下角两朵错落花卉 + 舒展弧形花枝
        draw.arc([-60, h - 220, 420, h + 120], start=210, end=330, fill=(tr, tg, tb, alpha_line), width=2)
        _draw_flower(125, h - 135, 68, -18, alpha_dot)
        _draw_flower(255, h - 98, 46, 22, alpha_line)
        # 右上角呼应一朵雅致小花与轻枝
        draw.arc([w - 380, 70, w + 80, 310], start=120, end=215, fill=(tr, tg, tb, alpha_line), width=2)
        _draw_flower(w - 135, 175, 52, 15, alpha_dot)

    elif motif_type == "aerospace":
        # 航空航天意象（放大 2.5 倍清晰可见）：右上角大星球光环 + 轨道弧线 + 左下角大尺寸火箭剪影与星点
        px, py, pr = w - 185, 210, 74
        draw.ellipse([px - pr, py - pr, px + pr, py + pr], outline=(tr, tg, tb, alpha_dot), width=3)
        draw.arc([px - 155, py - 38, px + 155, py + 38], start=330, end=210, fill=(tr, tg, tb, alpha_line), width=3)
        draw.arc([w - 560, 40, w + 140, 480], start=138, end=235, fill=(tr, tg, tb, alpha_line), width=2)
        # 左下角清晰大气的斜向火箭线稿 + 尾翼 + 舷窗 + 尾焰
        rx, ry = 210, h - 185
        rocket = [(rx + 78, ry - 78), (rx + 26, ry - 64), (rx - 52, ry + 14), (rx - 14, ry + 52), (rx + 64, ry - 26)]
        draw.polygon(rocket, outline=(tr, tg, tb, alpha_dot), fill=(tr, tg, tb, max(12, alpha_line // 2)))
        # 左右尾翼
        draw.polygon([(rx - 22, ry - 16), (rx - 58, ry - 18), (rx - 44, ry + 6)], outline=(tr, tg, tb, alpha_dot), width=2)
        draw.polygon([(rx + 16, ry + 22), (rx + 18, ry + 58), (rx - 6, ry + 44)], outline=(tr, tg, tb, alpha_dot), width=2)
        # 舷窗圆环
        draw.ellipse([rx + 4, ry - 28, rx + 28, ry - 4], outline=(tr, tg, tb, alpha_dot), width=3)
        # 推进尾焰线
        draw.line([(rx - 44, ry + 26), (rx - 95, ry + 77)], fill=(tr, tg, tb, alpha_line), width=3)
        draw.line([(rx - 26, ry + 44), (rx - 68, ry + 86)], fill=(tr, tg, tb, alpha_line), width=3)
        for sx, sy in [(w - 340, 155), (w - 85, 310), (355, h - 140), (95, h - 260)]:
            draw.ellipse([sx - 4, sy - 4, sx + 4, sy + 4], fill=(tr, tg, tb, alpha_dot))

    elif motif_type == "bio_helix":
        # 生命科学 / 医学意象：左下角水平延伸的极淡 DNA 双螺旋交织线
        pts1, pts2 = [], []
        for x in range(40, 460, 14):
            phase = (x - 40) * 0.028
            y1 = h - 120 + 26 * math.sin(phase)
            y2 = h - 120 - 26 * math.sin(phase)
            pts1.append((x, y1))
            pts2.append((x, y2))
            if (x - 40) % 28 == 0:
                draw.line([(x, y1), (x, y2)], fill=(tr, tg, tb, max(8, alpha_line - 4)), width=1)
        draw.line(pts1, fill=(tr, tg, tb, alpha_dot), width=2)
        draw.line(pts2, fill=(tr, tg, tb, alpha_line), width=2)

    elif motif_type == "classic":
        # 左下角与右上角极简现代中式几何回纹折线角饰
        x0, y0 = 64, h - 84
        for step in (0, 14, 28):
            draw.line(
                [(x0 + step, y0 - 70 + step), (x0 + step, y0 - step), (x0 + 130 - step, y0 - step)],
                fill=(tr, tg, tb, alpha_line),
                width=2,
            )
        rx, ry = w - 64, 130
        for step in (0, 14, 28):
            draw.line(
                [(rx - 130 + step, ry + step), (rx - step, ry + step), (rx - step, ry + 70 - step)],
                fill=(tr, tg, tb, alpha_line),
                width=2,
            )
    else:
        return None

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out, format="PNG")
    return out


def _rgb_white_bg_to_transparent_motif(
    src_path: str | Path,
    output_path: str | Path,
    tint_hex: str,
    alpha_ratio: float = 0.13,
) -> Path:
    """
    将纯白底黑线稿（如 AI 生图或矢量导出的花卉/火箭/麦穗/斗拱线稿）或透明底线稿，
    高精度转为纯透明底、按当前主题色 tint_hex 渲染、透明度恰到好处（默认 13%）的高级文化底纹。
    """
    img = Image.open(src_path).convert("RGBA")
    img.thumbnail((900, 900), Image.Resampling.LANCZOS)
    w, h = img.size
    tr, tg, tb = hex_to_rgb(tint_hex)

    # 检测是否已有透明通道
    px = img.load()
    corners = [px[0, 0], px[w - 1, 0], px[0, h - 1], px[w - 1, h - 1]]
    has_alpha = sum(1 for c in corners if c[3] < 180) >= 2

    out_img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    dst = out_img.load()
    for y in range(h):
        for x in range(w):
            r, g, b, a = px[x, y]
            if has_alpha:
                if a > 20:
                    dst[x, y] = (tr, tg, tb, int(a * alpha_ratio))
            else:
                # 白底黑线稿：越黑线条越实，纯白(>=238)完全透明
                lum = (r * 299 + g * 587 + b * 114) // 1000
                if lum < 238:
                    ink = (238 - lum) / 238.0
                    dst[x, y] = (tr, tg, tb, int(min(255, ink * 255 * alpha_ratio * 1.45)))

    bbox = out_img.getbbox()
    if bbox:
        out_img = out_img.crop(bbox)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out_img.save(out, format="PNG")
    return out


def make_logo_watermark(
    clean_logo_path: str | Path,
    output_path: str | Path,
    tint_hex: str,
    alpha_ratio: float = 0.055,
) -> Path:
    """
    将清理后的透明校徽转化为极淡的单色/主色水印 PNG（默认 5.5% 透明度），
    用于内页右下角大尺寸裁切装饰，营造高校/机构官方模板的高级仪式感。
    """
    logo = Image.open(clean_logo_path).convert("RGBA")
    tr, tg, tb = hex_to_rgb(tint_hex)
    _, _, _, a = logo.split()
    scaled_a = a.point(lambda v: int(v * alpha_ratio))
    tinted = Image.new("RGBA", logo.size, (tr, tg, tb, 255))
    tinted.putalpha(scaled_a)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    tinted.save(out, format="PNG")
    return out


def detect_subject_x_ratio(img: Image.Image) -> float:
    """
    通过边缘梯度显著度分布自动检测照片主体（如标志性建筑群）的水平重心比例 (0.0 ~ 1.0)。
    用于封面/章节页将建筑主体精准定位到右侧黄金视觉焦点区，避免主体被左侧羽化遮挡或右侧留白过多。
    """
    small = img.convert("L").resize((240, 135), Image.Resampling.BILINEAR)
    edges = small.filter(ImageFilter.FIND_EDGES)
    w, h = edges.size
    # 忽略最顶部 18%（纯天空）和最底部 10%（路面/水面边缘）以聚焦建筑主体
    y0, y1 = int(h * 0.18), int(h * 0.90)
    px = edges.load()

    col_weights = []
    for x in range(w):
        total = 0.0
        for y in range(y0, y1):
            val = px[x, y]
            if val > 28:
                total += val
        col_weights.append(total)

    weight_sum = sum(col_weights)
    if weight_sum <= 1e-3:
        return 0.5
    weighted_x = sum(x * wt for x, wt in enumerate(col_weights)) / weight_sum
    return weighted_x / max(1, w - 1)


def compose_right_aligned_photo(
    image_path: str | Path,
    canvas_hex: str,
    target_size: Tuple[int, int] = (1920, 1080),
    focal_x_ratio: float = 0.70,
) -> Image.Image:
    """
    智能主体右移构图：
    先按目标高度等比缩放照片（宽度不足时适度放大），再检测建筑主体重心，
    将建筑主体精准平移对齐到画布右侧 focal_x_ratio（默认 70%）位置，
    保证右侧建筑饱满完整、绝不出现大片空白。
    """
    tw, th = target_size
    raw = Image.open(image_path).convert("RGB")
    rw, rh = raw.size

    # 按高度缩放到 th（若图较窄，至少缩放到目标宽度的 72% 覆盖右侧视觉区）
    scale = max(th / rh, (tw * 0.72) / rw)
    if rw < 1200 or rh < 680 or scale > 1.55:
        print(
            f"[WARN][LowResPhoto] 实景图 {Path(image_path).name} 分辨率仅 {rw}x{rh}（放大倍数 {scale:.2f}x），"
            f"铺满 16:9 封面可能发虚模糊！建议更换 >= 1400x780 的高清实景原图。"
        )
    nw, nh = int(rw * scale), int(rh * scale)
    scaled = raw.resize((nw, nh), Image.Resampling.LANCZOS)
    # 施加克制的杂志级微锐化，让建筑窗格与轮廓在投影仪上更锐利通透
    scaled = scaled.filter(ImageFilter.UnsharpMask(radius=1.0, percent=60, threshold=3))

    # 垂直居中裁切至 th
    if nh > th:
        top = (nh - th) // 2
        scaled = scaled.crop((0, top, nw, top + th))

    # 检测建筑主体在 scaled 中的水平像素重心
    subj_ratio = detect_subject_x_ratio(scaled)
    subj_x = int(subj_ratio * nw)
    desired_x = int(tw * focal_x_ratio)

    # 计算粘贴起点 paste_x，使主体落到 desired_x，同时尽量贴合画布右边缘不留右白边
    paste_x = desired_x - subj_x
    # 确保照片右边缘至少贴到画布右边界 tw（绝不让右侧出现空白断层）
    if paste_x + nw < tw:
        paste_x = tw - nw
    # 确保照片左边缘不超过画布中左区（防止过度右移导致左侧过空）
    max_left = int(tw * 0.34)
    if paste_x > max_left:
        paste_x = max_left

    cr, cg, cb = hex_to_rgb(canvas_hex)
    canvas = Image.new("RGB", (tw, th), (cr, cg, cb))
    canvas.paste(scaled, (paste_x, 0))
    return canvas


def make_editorial_cover_bg(
    raw_bg_path: str | Path,
    output_path: str | Path,
    canvas_hex: str,
    primary_hex: str,
    dark_mode: bool = False,
    target_size: Tuple[int, int] = (1920, 1080),
    overlay_opacity: Optional[float] = None,
) -> Path:
    """
    杂志级「建筑主体自动右移 + 平滑 S 曲线羽化融合」封面底图：
    - 自动检测建筑主体重心并将其完整安放于右侧 70% 视觉焦点区；
    - 左侧 34% 为纯净高级画布，保障无框校徽、书法校名与标题极致清晰；
    - 中间 34%~58% 平滑 S 曲线羽化过渡，让建筑自然融入画布，右侧建筑饱满通透不留白。
    """
    w, h = target_size
    photo = compose_right_aligned_photo(raw_bg_path, canvas_hex=canvas_hex, target_size=target_size, focal_x_ratio=0.70).convert("RGBA")
    cr, cg, cb = hex_to_rgb(canvas_hex)
    pr, pg, pb = hex_to_rgb(primary_hex)

    if overlay_opacity is not None and not 0 <= overlay_opacity <= 0.95:
        raise ValueError("overlay_opacity must be between 0 and 0.95")
    tint_alpha = round(255 * overlay_opacity) if overlay_opacity is not None else (52 if dark_mode else 20)
    photo = Image.alpha_composite(photo, Image.new("RGBA", (w, h), (pr, pg, pb, tint_alpha)))

    mask_line = Image.new("RGBA", (w, 1))
    pixels = []
    # 深色章节页左侧纯净区略微加宽至 40%~64%，确保所有白色标题完全处于高对比深色底上
    fade_start = int(w * (0.40 if dark_mode else 0.34))
    fade_end = int(w * (0.64 if dark_mode else 0.58))
    for x in range(w):
        if x <= fade_start:
            alpha = 255
        elif x >= fade_end:
            alpha = 0
        else:
            t = (x - fade_start) / (fade_end - fade_start)
            smooth = t * t * (3 - 2 * t)
            alpha = int(255 * (1.0 - smooth))
        pixels.append((cr, cg, cb, alpha))
    mask_line.putdata(pixels)
    fade_overlay = mask_line.resize((w, h), Image.Resampling.BILINEAR)

    composed = Image.alpha_composite(photo, fade_overlay).convert("RGB")
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    composed.save(out, quality=94)
    return out


def make_section_bg(
    raw_bg_path: str | Path,
    output_path: str | Path,
    primary_hex: str,
    target_size: Tuple[int, int] = (1920, 1080),
    overlay_opacity: Optional[float] = None,
) -> Path:
    """章节过渡页深邃氛围底图：深主色平滑融合右侧通透建筑。"""
    pr, pg, pb = hex_to_rgb(primary_hex)
    deep_canvas = "#{:02X}{:02X}{:02X}".format(int(pr * 0.72), int(pg * 0.72), int(pb * 0.72))
    return make_editorial_cover_bg(
        raw_bg_path=raw_bg_path,
        output_path=output_path,
        canvas_hex=deep_canvas,
        primary_hex=primary_hex,
        dark_mode=True,
        target_size=target_size,
        overlay_opacity=overlay_opacity,
    )


def generate_synthetic_wordmark(out_path: str | Path, primary_hex: str) -> Path:
    """
    生成一个虚构的「带白底与宽留白的艺术字校名」图片，用于验证 wordmark_path
    同样支持自动去白底、紧致裁剪并无缝拼在封面校徽右侧（零版权风险）。
    """
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    pr, pg, pb = hex_to_rgb(primary_hex)

    img = Image.new("RGB", (680, 200), (255, 255, 255))
    d = ImageDraw.Draw(img)
    # 用简洁的几何笔画模拟 4 个书法/篆印风格抽象字形（测试去背与紧致裁剪，避免依赖系统字体路径）
    for i in range(4):
        ox = 70 + i * 135
        d.line([(ox, 62), (ox + 95, 56)], fill=(pr, pg, pb), width=11)
        d.line([(ox + 48, 42), (ox + 42, 146)], fill=(pr, pg, pb), width=12)
        d.line([(ox + 12, 102), (ox + 88, 96)], fill=(pr, pg, pb), width=9)
        d.arc([ox + 6, 86, ox + 92, 152], start=20, end=165, fill=(pr, pg, pb), width=9)
    img.save(out, quality=95)
    return out


def generate_synthetic_demo_assets(out_dir: str | Path, primary_hex: str, accent_hex: str) -> Tuple[Path, Path]:
    """
    生成完全虚构、零版权风险的测试素材：
    - 故意输出一个「带白底与多余空白的 JPG 校徽」，用于真实测试自动泛洪抠图+紧致裁剪效果！
    - 输出一张高质感现代校园/科研建筑日暮光影横图 (1920x1080)。
    """
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)

    pr, pg, pb = hex_to_rgb(primary_hex)
    ar, ag, ab = hex_to_rgb(accent_hex)

    # 1. 故意生成带白底+宽留白的 JPG 校徽，验证 clean_and_trim_logo 能完美去白底+自动紧致裁剪
    logo_path = out / "demo_logo_white_bg.jpg"
    logo_img = Image.new("RGB", (480, 480), (255, 255, 255))
    d = ImageDraw.Draw(logo_img)
    # 居中画一个精致双环徽章（四周留出 90px 白边测试裁剪）
    d.ellipse([90, 90, 390, 390], fill=(pr, pg, pb), outline=(ar, ag, ab), width=8)
    d.ellipse([112, 112, 368, 368], outline=(255, 255, 255), width=4)
    # 内部白色星芒/书院尖顶（验证泛洪去背不会误伤内部白色！）
    d.polygon(
        [(240, 145), (266, 224), (318, 240), (266, 256), (240, 335), (214, 256), (162, 240), (214, 224)],
        fill=(255, 255, 255),
    )
    logo_img.save(logo_path, quality=95)

    # 2. 虚构晴空建筑群摄影质感图 (1920x1080)
    bg_path = out / "demo_landmark.jpg"
    bg_img = Image.new("RGB", (1920, 1080), (235, 241, 248))
    bd = ImageDraw.Draw(bg_img)
    for y in range(1080):
        t = y / 1080
        r = int(232 * (1 - t) + 178 * t)
        g = int(240 * (1 - t) + 198 * t)
        b = int(249 * (1 - t) + 220 * t)
        bd.line([(0, y), (1920, y)], fill=(r, g, b))

    # 远处柔和山峦与水面反光感
    bd.polygon([(520, 820), (980, 660), (1460, 740), (1920, 620), (1920, 1080), (520, 1080)], fill=(154, 174, 196))

    # 右侧现代通透玻璃幕墙主楼群
    buildings = [
        (1080, 360, 1270, 1080, (92, 116, 142)),
        (1235, 190, 1515, 1080, (62, 86, 116)),
        (1485, 310, 1715, 1080, (78, 102, 132)),
        (1680, 460, 1910, 1080, (104, 126, 152)),
    ]
    for x0, y0, x1, y1, color in buildings:
        bd.rectangle([x0, y0, x1, y1], fill=color)
        # 建筑高光立面
        bd.rectangle([x0, y0, x0 + (x1 - x0) // 3, y1], fill=(min(255, color[0] + 18), min(255, color[1] + 20), min(255, color[2] + 22)))
        for wx in range(x0 + 20, x1 - 14, 24):
            bd.line([(wx, y0 + 22), (wx, y1)], fill=(214, 228, 242), width=2)
        for wy in range(y0 + 34, y1 - 30, 44):
            bd.line([(x0 + 14, wy), (x1 - 14, wy)], fill=(185, 204, 224), width=1)
    bg_img.save(bg_path, quality=94)

    return logo_path, bg_path


def prepare_brand_asset(src_path: str | Path, output_path: str | Path,
                        skip_bg_removal: bool = False, max_size: int = 1200) -> Path:
    """Preserve transparent originals and optionally remove an opaque background."""
    if skip_bg_removal:
        result = prepare_logo_preserve_original(src_path, output_path)
    else:
        result = clean_and_trim_logo(src_path, output_path, max_size=max_size)
    for warning in inspect_logo_integrity(src_path, result):
        print(f"[WARN][LogoIntegrity] {warning}")
    return result

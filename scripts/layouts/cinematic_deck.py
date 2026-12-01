"""
电影级全出血画册风布局引擎（style: "cinematic" — 与 17 页标准风格完全并列）
支持 6 种内置通用色彩基调（cinematic_tone）：
- auto     : 根据当前机构主色自动压暗生成专属深邃电影基调
- obsidian : 曜石纯黑（经典暗黑大片）
- navy     : 深海午夜蓝（高校/海洋/科研发布会）
- forest   : 幽林松墨绿（环保/生态/生命科学）
- crimson  : 深邃暗绛红（政务/文化/庆典）
- ivory    : 宣纸亮白画册风（白天投影仪同样高级的亮色电影画册）

并同步向 .pptx 底层注入原生电影母版版式（Slide Layouts）：
- 用户按 Ctrl+M 或点击「新建幻灯片」默认自动生成对应主题色彩的「02_电影标准正文页」
- 下拉「新建幻灯片 ▾」还可选「04_电影双栏正文页」「05_电影对比正文页」「06_电影自由正文页」「08_电影图文混排页」「03_电影沉浸章节页」等

14 页电影大片级构图节奏：
  01. 居中电影海报封面 (Hero Centered — 绑定 Layout 0)
  02. 全出血沉浸左文右景章节页 (Full-Bleed Editorial — 绑定 Layout 2)
  03. 统一电影风标准正文页 (Unified Cinematic Content — 绑定 Layout 1，新建幻灯片默认版式)
  04. 统一电影风双栏正文页 (Unified Two-Column Content — 绑定 Layout 3)
  05. 纯色左栏超大数字 KPI + 右侧 60% 全出血大图 (Split Big Numbers)
  06. 左侧文字 + 极简无竖线横线参数表 + 右侧暗融/羽化大图 (Minimal Spec Lines)
  07. 左侧 58% 全出血大图 + 右侧 42% 单色原生柱状图 (Left Photo + Right Mono Chart)
  08. 全出血大图 + 左侧要点 + 底部实心圆环百分比徽章 (Circle KPI Badges)
  09. 电影宽银幕三联画摄影墙 (Cinematic Triptych Gallery)
  10. 不对称画册双图策展页 (Asymmetric Editorial Diptych)
  11. 满幅电影字幕式视觉特写页 (Full-Bleed Cinema Letterbox Showcase)
  12. 全出血大图 + 右对齐编年/业务要点流 (Right-Aligned Overlay)
  13. 左栏（极简细框胶囊标）+ 右侧双竖图画廊 (Dual Vertical Editorial Gallery)
  14. 电影海报级居中致谢封底 (Cinematic Ending)
"""

from __future__ import annotations

from functools import partial

import colorsys
import hashlib
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Set

from PIL import Image
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from color_engine import hex_to_rgb, rgb_to_hex
from image_processor import crop_to_aspect
from layouts.master_layouts import (
    IDX_CONTENT_STANDARD,
    IDX_CONTENT_TWO_COL,
    IDX_COVER,
    IDX_SECTION_A,
    setup_cinematic_master_layouts,
)
from layouts.primitives import FONT_MAIN, RenderContext, add_picture_fit
from ooxml_effects import set_corner_radius, set_line_alpha
from pptx_motion import apply_deck_motion


@dataclass(frozen=True)
class CinematicPalette:
    name: str
    is_dark: bool
    bg: str             # 主画布底色 & 羽化基底色
    text_main: str      # 主标题与大数字色
    text_body: str      # 正文段落色
    text_muted: str     # 页脚与辅助说明色
    rule: str           # 极细 0.5pt 标尺线色
    badge_bg: str       # 百分比圆形徽章底色
    badge_fg: str       # 百分比圆形徽章文字色
    chart_s1: str       # 原生柱状图系列 1（克制主色/纯白）
    chart_s2: str       # 原生柱状图系列 2（克制次色/银灰）


def get_cinematic_palette(tone: str, org_colors: Dict[str, str]) -> CinematicPalette:
    if tone == "ivory":
        return CinematicPalette(
            name="ivory",
            is_dark=False,
            bg="#F6F4EF",
            text_main="#14171D",
            text_body="#374151",
            text_muted="#5B6472",
            rule="#C9C3B8",
            badge_bg=org_colors["primary"],
            badge_fg="#FFFFFF",
            chart_s1=org_colors["primary"],
            chart_s2="#9CA3AF",
        )
    if tone == "navy":
        return CinematicPalette(
            name="navy",
            is_dark=True,
            bg="#0A1628",
            text_main="#FFFFFF",
            text_body="#D6E0EE",
            text_muted="#94A8C4",
            rule="#243857",
            badge_bg="#FFFFFF",
            badge_fg="#0A1628",
            chart_s1="#E2ECFA",
            chart_s2="#5C799E",
        )
    if tone == "forest":
        return CinematicPalette(
            name="forest",
            is_dark=True,
            bg="#0A1D16",
            text_main="#FFFFFF",
            text_body="#D0E3DA",
            text_muted="#8EB0A0",
            rule="#1F3E32",
            badge_bg="#FFFFFF",
            badge_fg="#0A1D16",
            chart_s1="#DCF2E8",
            chart_s2="#548270",
        )
    if tone == "crimson":
        return CinematicPalette(
            name="crimson",
            is_dark=True,
            bg="#1D0B0F",
            text_main="#FFFFFF",
            text_body="#EAD9DC",
            text_muted="#B8989F",
            rule="#47232B",
            badge_bg="#FFFFFF",
            badge_fg="#1D0B0F",
            chart_s1="#F5E6E8",
            chart_s2="#8C5963",
        )
    if tone == "auto":
        # 自动基于机构主色派生极深邃的电影暗室色调（L=0.09, S=0.45）
        r, g, b = (c / 255.0 for c in hex_to_rgb(org_colors["primary"]))
        h, _, s = colorsys.rgb_to_hls(r, g, b)
        dr, dg, db = colorsys.hls_to_rgb(h, 0.09, min(0.48, max(0.22, s * 0.72)))
        rr, rg, rb = colorsys.hls_to_rgb(h, 0.24, min(0.35, s * 0.55))
        s2r, s2g, s2b = colorsys.hls_to_rgb(h, 0.48, min(0.32, s * 0.50))
        bg_hex = rgb_to_hex((round(dr * 255), round(dg * 255), round(db * 255)))
        rule_hex = rgb_to_hex((round(rr * 255), round(rg * 255), round(rb * 255)))
        s2_hex = rgb_to_hex((round(s2r * 255), round(s2g * 255), round(s2b * 255)))
        return CinematicPalette(
            name="auto",
            is_dark=True,
            bg=bg_hex,
            text_main="#FFFFFF",
            text_body="#D8E0EA",
            text_muted="#9BA9BC",
            rule=rule_hex,
            badge_bg="#FFFFFF",
            badge_fg=bg_hex,
            chart_s1="#F1F5F9",
            chart_s2=s2_hex,
        )

    # 默认 obsidian 曜石纯黑
    return CinematicPalette(
        name="obsidian",
        is_dark=True,
        bg="#0B0D10",
        text_main="#FFFFFF",
        text_body="#D1D5DB",
        text_muted="#9CA3AF",
        rule="#374151",
        badge_bg="#FFFFFF",
        badge_fg="#0B0D10",
        chart_s1="#FFFFFF",
        chart_s2="#6B7280",
    )


def _rgb(hex_c: str) -> RGBColor:
    return RGBColor(*hex_to_rgb(hex_c))


def _set_bg(slide: Any, hex_c: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(hex_c)


def _add_rect(slide: Any, l: float, t: float, w: float, h: float, hex_c: str) -> Any:
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = _rgb(hex_c)
    sh.line.fill.background()
    return sh


def _add_text(
    slide: Any,
    l: float,
    t: float,
    w: float,
    h: float,
    text: str,
    size: float = 13,
    color: str = "#D1D5DB",
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    line_spacing: float = 1.35,
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = v_anchor
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = align
        p.line_spacing = line_spacing
        p.font.name = FONT_MAIN
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = _rgb(color)
    return tb


def _make_cinematic_photo(
    src_path: Path,
    out_path: Path,
    pal: CinematicPalette,
    mode: str = "vignette",
    size: tuple[int, int] = (1920, 1080),
    overlay_opacity: Optional[float] = None,
) -> Path:
    """将全出血实景图平滑融入当前电影基调色 pal.bg（支持任意深色基调或亮白宣纸基调）。"""
    w, h = size
    base = crop_to_aspect(src_path, target_size=size).convert("RGBA")
    br, bg, bb = hex_to_rgb(pal.bg)
    if overlay_opacity is not None:
        if not 0 <= overlay_opacity <= 0.95:
            raise ValueError("overlay_opacity must be between 0 and 0.95")
        tint = Image.new("RGBA", size, (br, bg, bb, round(255 * overlay_opacity)))
        base = Image.alpha_composite(base, tint)

    if mode == "vignette":
        line = Image.new("RGBA", (1, h))
        px = []
        for y in range(h):
            t = y / max(1, h - 1)
            edge = abs(t - 0.5) * 2.0
            # 亮白模式下中间更通透、上下柔和白雾；深色模式下经典上下电影暗角
            if pal.is_dark:
                alpha = int(105 + 140 * (edge**1.5))
            else:
                alpha = int(175 + 75 * (edge**1.4))
            px.append((br, bg, bb, min(248, alpha)))
        line.putdata(px)
        overlay = line.resize((w, h), Image.Resampling.BILINEAR)
    elif mode == "fade_left":
        line = Image.new("RGBA", (w, 1))
        px = []
        for x in range(w):
            t = x / max(1, w - 1)
            if t <= 0.34:
                alpha = 248 if not pal.is_dark else 238
            elif t >= 0.72:
                alpha = 18 if not pal.is_dark else 38
            else:
                u = (t - 0.34) / 0.38
                smooth = u * u * (3 - 2 * u)
                hi = 248 if not pal.is_dark else 238
                lo = 18 if not pal.is_dark else 38
                alpha = int(hi * (1 - smooth) + lo * smooth)
            px.append((br, bg, bb, alpha))
        line.putdata(px)
        overlay = line.resize((w, h), Image.Resampling.BILINEAR)
    elif mode == "fade_right":
        line = Image.new("RGBA", (w, 1))
        px = []
        for x in range(w):
            t = x / max(1, w - 1)
            if t <= 0.30:
                alpha = 18 if not pal.is_dark else 36
            elif t >= 0.66:
                alpha = 248 if not pal.is_dark else 238
            else:
                u = (t - 0.30) / 0.36
                smooth = u * u * (3 - 2 * u)
                lo = 18 if not pal.is_dark else 36
                hi = 248 if not pal.is_dark else 238
                alpha = int(lo * (1 - smooth) + hi * smooth)
            px.append((br, bg, bb, alpha))
        line.putdata(px)
        overlay = line.resize((w, h), Image.Resampling.BILINEAR)
    elif mode == "fade_bottom":
        line = Image.new("RGBA", (1, h))
        px = []
        for y in range(h):
            t = y / max(1, h - 1)
            if t <= 0.42:
                alpha = 14 if not pal.is_dark else 24
            elif t >= 0.86:
                alpha = 248 if not pal.is_dark else 242
            else:
                u = (t - 0.42) / 0.44
                smooth = u * u * (3 - 2 * u)
                lo = 14 if not pal.is_dark else 24
                hi = 248 if not pal.is_dark else 242
                alpha = int(lo * (1 - smooth) + hi * smooth)
            px.append((br, bg, bb, alpha))
        line.putdata(px)
        overlay = line.resize((w, h), Image.Resampling.BILINEAR)
    else:
        overlay = Image.new("RGBA", (w, h), (br, bg, bb, 24))

    composed = Image.alpha_composite(base, overlay).convert("RGB")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    composed.save(out_path, quality=94)
    return out_path


def _add_cinematic_footer(slide: Any, ctx: RenderContext, pal: CinematicPalette, rule_width: float = 4.2) -> None:
    _add_rect(slide, 0.72, 6.72, rule_width, 0.012, pal.rule)
    cursor_x = 0.72
    if ctx.clean_logo and ctx.clean_logo.exists():
        lw, _ = add_picture_fit(slide, ctx.clean_logo, cursor_x, 6.84, max_w=0.32, max_h=0.28)
        cursor_x += lw + 0.10
    tagline = ctx.motto if ctx.motto else ctx.org_name_en
    _add_text(slide, cursor_x, 6.86, 5.8, 0.24, f"{ctx.org_name}   |   {tagline}", size=8.5, color=pal.text_muted)


def _add_centered_brand(slide: Any, ctx: RenderContext, pal: CinematicPalette, top: float, height: float = 0.85) -> None:
    if ctx.clean_wordmark and ctx.clean_wordmark.exists():
        with Image.open(ctx.clean_wordmark) as im:
            wm_ratio = im.width / max(1, im.height)
        wm_h = height * 0.78
        wm_w = min(3.8, wm_h * wm_ratio)
        logo_w = height if (ctx.clean_logo and ctx.clean_logo.exists()) else 0.0
        gap = 0.24 if logo_w > 0 else 0.0
        total_w = logo_w + gap + wm_w
        start_x = (13.333 - total_w) / 2.0
        if ctx.clean_logo and ctx.clean_logo.exists():
            add_picture_fit(slide, ctx.clean_logo, start_x, top, max_w=height * 1.2, max_h=height)
        add_picture_fit(slide, ctx.clean_wordmark, start_x + logo_w + gap, top + (height - wm_h) / 2.0, max_w=wm_w, max_h=wm_h)
    elif ctx.clean_logo and ctx.clean_logo.exists():
        add_picture_fit(slide, ctx.clean_logo, (13.333 - height) / 2.0, top, max_w=height * 1.2, max_h=height)
    else:
        _add_text(slide, 2.0, top, 9.333, height, ctx.org_name, size=36, color=pal.text_main, bold=True, align=PP_ALIGN.CENTER)


def _fill_ph(
    slide: Any,
    idx: int,
    text: str,
    size: float,
    color: str,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    line_spacing: float = 1.45,
) -> bool:
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == idx:
            tf = ph.text_frame
            tf.clear()
            tf.word_wrap = True
            for li, line in enumerate(text.split("\n")):
                p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
                p.text = line
                p.alignment = align
                p.line_spacing = line_spacing
                p.font.name = FONT_MAIN
                p.font.size = Pt(size)
                p.font.bold = bold
                p.font.color.rgb = _rgb(color)
            return True
    return False


from photo_sources import source_identity, store_photo_sources


class _UniquePhotoPool:
    """MD5 去重 + 全局不重复图片分配器：优先消费所有唯一图片，强制避免同页/相邻页撞图。"""

    def __init__(self, raw_photos: List[Path]) -> None:
        seen_md5: Set[str] = set()
        self.photos: List[Path] = []
        for p in raw_photos:
            if not p or not p.exists():
                continue
            digest = hashlib.md5(p.read_bytes()).hexdigest()
            if digest not in seen_md5:
                seen_md5.add(digest)
                self.photos.append(p)
        self._usage: Dict[Path, int] = {p: 0 for p in self.photos}
        self._last_used: Dict[Path, int] = {p: -999 for p in self.photos}
        self._step = 0
        self.assignments = []

    @property
    def unique_count(self) -> int:
        return len(self.photos)

    def next(self, avoid: Optional[Set[Path]] = None) -> Optional[Path]:
        if not self.photos:
            return None
        avoid_set = avoid or set()
        candidates = [p for p in self.photos if p not in avoid_set] or list(self.photos)
        # 优先选择：使用次数最少 -> 距离上次使用最远（首次出现顺序自然保序）
        chosen = min(candidates, key=lambda p: (self._usage[p], self._last_used[p]))
        self._usage[chosen] += 1
        self._last_used[chosen] = self._step
        self._step += 1
        self.assignments.append({"slot": f"cinematic_{self._step}", "sha256": source_identity(chosen)})
        return chosen

    def next_group(self, count: int, avoid: Optional[Set[Path]] = None) -> List[Optional[Path]]:
        """为同页多图（如三联画、双图画廊）分配一组互不相同的图片。"""
        group: List[Optional[Path]] = []
        local_avoid: Set[Path] = set(avoid or set())
        for _ in range(count):
            picked = self.next(avoid=local_avoid)
            group.append(picked)
            if picked is not None:
                local_avoid.add(picked)
        return group


def build_cinematic_deck(
    ctx: RenderContext,
    raw_photos: List[Path],
    output_path: Path,
    tone: str = "auto",
    motion_cfg: Optional[Dict[str, Any]] = None,
    overlay_opacity: Optional[float] = None,
) -> None:
    """构建 14 页电影级全出血画册风 PPT（支持 6 种色彩基调，注入原生电影正文母版，全局图片去重分配）。"""
    render_photo = partial(_make_cinematic_photo, overlay_opacity=overlay_opacity)
    prs = ctx.prs
    sc = ctx.active_scenario
    pal = get_cinematic_palette(tone, ctx.colors)
    pool = _UniquePhotoPool(raw_photos)
    if 0 < pool.unique_count < 16:
        print(
            f"[TIP] 当前提供 {pool.unique_count} 张唯一实景图（电影风 14 页画册共 16 个视觉槽位）；"
            f"已启用防同页/防相邻撞图轮换，如需全套 100% 零重复请提供 >= 16 张主体一致、色调协调的高清实景图。"
        )

    with tempfile.TemporaryDirectory(prefix="cinematic_") as tmp:
        td = Path(tmp)

        p_cover = pool.next()
        p_sec = pool.next(avoid={p_cover} if p_cover else None)
        cover_bg = render_photo(p_cover, td / "master_cover.jpg", pal, mode="vignette") if p_cover else None
        sec_bg = render_photo(p_sec, td / "master_sec.jpg", pal, mode="fade_left") if p_sec else None

        # 一次性向 .pptx 底层注入原生电影母版（按 Ctrl+M 新建幻灯片自动套用对应主题的「02_电影标准正文页」）
        setup_cinematic_master_layouts(ctx, pal, cover_bg=cover_bg, section_bg=sec_bg)

        layout_cover = prs.slide_layouts[IDX_COVER]
        layout_std = prs.slide_layouts[IDX_CONTENT_STANDARD]
        layout_sec = prs.slide_layouts[IDX_SECTION_A]
        layout_two = prs.slide_layouts[IDX_CONTENT_TWO_COL]
        layout_canvas = prs.slide_layouts[6]

        # 01. 居中电影海报封面（绑定 Layout 0，按 Ctrl+M 下一页自动生成「02_电影标准正文页」）
        s1 = prs.slides.add_slide(layout_cover)
        _add_centered_brand(s1, ctx, pal, top=1.65, height=0.92)
        _fill_ph(s1, 0, sc.cover_title, size=38, color=pal.text_main, bold=True, align=PP_ALIGN.CENTER, line_spacing=1.22)
        motto_line = f'"{ctx.motto}"' if ctx.motto else f'"{ctx.org_name_en}"'
        _fill_ph(s1, 1, motto_line, size=12, color=pal.text_main, align=PP_ALIGN.CENTER, line_spacing=1.35)
        _add_text(s1, 2.2, 5.18, 8.933, 0.45, f"{ctx.full_org_display}   ·   {sc.cover_meta_prefix}   ·   2026.12", size=10.5, color=pal.text_main, align=PP_ALIGN.CENTER)

        # 02. 全出血左文右景沉浸章节页（绑定 Layout 2）
        s2 = prs.slides.add_slide(layout_sec)
        _fill_ph(s2, 0, f'"{sc.sec1_title}"', size=26, color=pal.text_main, bold=True, line_spacing=1.25)
        _fill_ph(
            s2, 1,
            "以极具呼吸感的全出血实景大图作为叙事背景，彻底抛弃繁杂的装饰线条与色块盒子。\n\n"
            "左侧平滑融入主题基调保证文字极高可读性，右侧完整保留标志性建筑与光影纵深，呈现电影发布会级的沉浸体验。",
            size=13, color=pal.text_body, line_spacing=1.60,
        )
        _add_cinematic_footer(s2, ctx, pal)

        # 03. 统一电影风标准正文页（NEW! 绑定 Layout 1: 02_电影标准正文页 — 新建幻灯片默认版式）
        s3_std = prs.slides.add_slide(layout_std)
        _fill_ph(s3_std, 0, "核心议题论述与结构化正文页", size=26, color=pal.text_main, bold=True, line_spacing=1.20)
        _fill_ph(
            s3_std, 1,
            "•  原生母版驱动：在 PowerPoint / WPS 中直接按 Ctrl+M 或点击「新建幻灯片」，将自动生成本套电影主题标准正文页。\n"
            "•  极简编辑体验：顶部机构微标、极细标尺线与页脚均锁死在母版层，正文区直接点击打字，绝不误拖背景元素。\n"
            "•  视觉秩序克制：拒绝花哨边框与多余色块，依靠清晰的字号层级、宽裕行距与高对比配色呈现高端质感。\n"
            "•  多版式自由切换：点击顶部「版式」可一键切换至「04_电影双栏正文页」「05_电影对比正文页」「08_电影图文混排页」。",
            size=14, color=pal.text_body, line_spacing=1.75,
        )

        # 04. 统一电影风双栏正文页（NEW! 绑定 Layout 3: 04_电影双栏正文页）
        s4_two = prs.slides.add_slide(layout_two)
        _fill_ph(s4_two, 0, "双栏深度阐述与方案对照", size=26, color=pal.text_main, bold=True, line_spacing=1.20)
        _fill_ph(
            s4_two, 1,
            "01  核心机制与方法路径\n\n"
            "•  建立多源异构数据的统一表征与标准化清洗流程，显著降低前置预处理耗时。\n"
            "•  通过轻量化特征提取模块，在有限算力条件下维持高精度推理表现。\n"
            "•  形成可复现、可迁移的模块化实验规范，便于跨课题组协作复用。",
            size=13.5, color=pal.text_body, line_spacing=1.65,
        )
        _fill_ph(
            s4_two, 2,
            "02  实证结果与落地价值\n\n"
            "•  在多个独立验证集上综合指标较传统基线提升超过 28%，边界场景更稳健。\n"
            "•  交付周期由周级缩短至小时级，显著提升团队研究与工程迭代效率。\n"
            "•  配套沉淀开源工具链与可视化评估报告，支撑后续规模化应用推广。",
            size=13.5, color=pal.text_body, line_spacing=1.65,
        )

        # 05. 左栏超大数字 KPI + 右侧 60% 全出血大图
        s5 = prs.slides.add_slide(layout_canvas)
        p_s5 = pool.next(avoid={p_sec} if p_sec else None)
        if p_s5:
            rp = td / "s5_right.jpg"
            crop_to_aspect(p_s5, target_size=(1152, 1080)).save(rp, quality=94)
            s5.shapes.add_picture(str(rp), Inches(5.333), Inches(0), width=Inches(8.0), height=Inches(7.5))

        _add_text(s5, 0.72, 1.05, 4.1, 0.45, "MISSION & KEY SCALE", size=17, color=pal.text_main, bold=True)
        _add_text(s5, 0.72, 1.65, 4.1, 1.35, "聚焦核心学科与业务使命，以硬核量化成果定义行业标杆。左侧极简留白与右侧满幅高清实景形成极强视觉张力。", size=11.5, color=pal.text_muted, line_spacing=1.55)
        _add_text(s5, 0.72, 3.35, 2.2, 0.72, "200+", size=44, color=pal.text_main, bold=True)
        _add_text(s5, 2.65, 3.66, 1.8, 0.34, "projects", size=11, color=pal.text_muted)
        _add_text(s5, 0.72, 4.12, 4.0, 0.30, "CORE RESEARCH & DELIVERABLES", size=9.5, color=pal.text_body)

        _add_text(s5, 0.72, 4.78, 2.4, 0.72, "6000", size=44, color=pal.text_main, bold=True)
        _add_text(s5, 2.78, 5.08, 1.8, 0.34, "samples", size=11, color=pal.text_muted)
        _add_text(s5, 0.72, 5.55, 4.0, 0.30, "HIGH-PRECISION DATASET COVERAGE", size=9.5, color=pal.text_body)
        _add_cinematic_footer(s5, ctx, pal, rule_width=4.0)

        # 06. 左侧文字 + 极简无竖线横线参数表 + 右侧羽化大图
        s6 = prs.slides.add_slide(layout_canvas)
        p_s6 = pool.next(avoid={p_s5} if p_s5 else None)
        if p_s6:
            bg6 = render_photo(p_s6, td / "s6.jpg", pal, mode="fade_left")
            s6.shapes.add_picture(str(bg6), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s6, 0.72, 1.45, 5.8, 0.45, f"{ctx.org_name}  |  SYSTEM ARCHITECTURE", size=17, color=pal.text_main, bold=True)
        _add_text(s6, 0.72, 2.05, 5.6, 1.60, "将复杂的系统参数或实验对照精炼为极简的三行横线规格表（仅保留极细水平线、零竖线、零背景色块），保持极高辨识度与专业高级感。", size=12, color=pal.text_body, line_spacing=1.55)
        specs = [
            ("PHASE-01", "底层架构搭建与多源标准数据接入，效率提升 3.2x"),
            ("PHASE-02", "核心算法模型验证与跨场景鲁棒性评估，达标率 96.8%"),
            ("PHASE-03", "全流程自动化质检闭环与规模化推广部署"),
        ]
        for idx, (code, desc) in enumerate(specs):
            y = 4.15 + idx * 0.64
            _add_rect(s6, 0.72, y, 5.8, 0.012, pal.rule)
            _add_text(s6, 0.72, y + 0.16, 1.4, 0.34, code, size=10.5, color=pal.text_main, bold=True)
            _add_text(s6, 2.15, y + 0.16, 4.35, 0.34, desc, size=10.5, color=pal.text_body, align=PP_ALIGN.RIGHT)
        _add_rect(s6, 0.72, 4.15 + 3 * 0.64, 5.8, 0.012, pal.rule)
        _add_cinematic_footer(s6, ctx, pal, rule_width=5.8)

        # 07. 左侧 58% 全出血大图 + 右侧 42% 单色原生柱状图
        s7 = prs.slides.add_slide(layout_canvas)
        p_s7 = pool.next(avoid={p_s6} if p_s6 else None)
        if p_s7:
            lp = td / "s7_left.jpg"
            crop_to_aspect(p_s7, target_size=(1114, 1080)).save(lp, quality=94)
            s7.shapes.add_picture(str(lp), Inches(0), Inches(0), width=Inches(7.733), height=Inches(7.5))

        _add_text(s7, 8.28, 1.00, 4.35, 0.45, "QUANTITATIVE PERFORMANCE", size=17, color=pal.text_main, bold=True)
        _add_text(s7, 8.28, 1.58, 4.35, 1.45, "极简单色原生柱状图：告别五颜六色的默认图表配色，让量化趋势与左侧实景大片融为统一的画册级高级审美。", size=11.5, color=pal.text_muted, line_spacing=1.55)

        chart_data = CategoryChartData()
        chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
        chart_data.add_series("本项方案", (4.3, 4.8, 5.1, 5.8))
        chart_data.add_series("行业基线", (2.4, 2.8, 3.0, 3.2))
        chart_shape = s7.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(8.18), Inches(3.45), Inches(4.55), Inches(3.25), chart_data)
        chart = chart_shape.chart
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = FONT_MAIN
        chart.legend.font.size = Pt(9.5)
        chart.legend.font.color.rgb = _rgb(pal.text_muted)
        chart.series[0].format.fill.solid()
        chart.series[0].format.fill.fore_color.rgb = _rgb(pal.chart_s1)
        chart.series[1].format.fill.solid()
        chart.series[1].format.fill.fore_color.rgb = _rgb(pal.chart_s2)
        _add_cinematic_footer(s7, ctx, pal, rule_width=4.0)

        # 08. 全出血大图 + 左侧要点 + 底部实心圆环百分比徽章
        s8 = prs.slides.add_slide(layout_canvas)
        p_s8 = pool.next(avoid={p_s7} if p_s7 else None)
        if p_s8:
            bg8 = render_photo(p_s8, td / "s8.jpg", pal, mode="fade_left")
            s8.shapes.add_picture(str(bg8), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s8, 0.72, 1.25, 5.8, 0.50, f'"{sc.sec2_title}"', size=21, color=pal.text_main, bold=True)
        bullets = (
            "•  阶段突破一：建立标准化数据采集与多模态特征分析体系\n"
            "•  阶段突破二：核心算法在多场景盲测中取得显著领先表现\n"
            "•  阶段突破三：打通从理论模型到工程落地的高效交付链路\n"
            "•  阶段突破四：形成可复用的标准规范与开源技术沉淀"
        )
        _add_text(s8, 0.72, 2.02, 5.6, 2.45, bullets, size=12, color=pal.text_body, line_spacing=1.65)

        for idx, (pct, lbl) in enumerate([("35.1%", "核心效率\n净提升幅度"), (">96%", "综合指标\n高标准达成")]):
            cx = 0.72 + idx * 2.55
            circ = s8.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx), Inches(4.85), Inches(0.95), Inches(0.95))
            circ.fill.solid()
            circ.fill.fore_color.rgb = _rgb(pal.badge_bg)
            circ.line.fill.background()
            _add_text(s8, cx, 5.14, 0.95, 0.40, pct, size=14, color=pal.badge_fg, bold=True, align=PP_ALIGN.CENTER)
            _add_text(s8, cx + 1.10, 5.04, 1.35, 0.65, lbl, size=10.5, color=pal.text_body, line_spacing=1.35)
        _add_cinematic_footer(s8, ctx, pal)

        # 09. 电影宽银幕三联画摄影墙（NEW! Cinematic Triptych Gallery — 强制 3 张互不相同）
        s9 = prs.slides.add_slide(layout_canvas)
        _add_text(s9, 0.72, 0.52, 6.2, 0.44, "VISUAL SHOWCASE  |  THREE PERSPECTIVES", size=17, color=pal.text_main, bold=True)
        _add_text(s9, 7.60, 0.58, 5.0, 0.34, "三联画册构图 · 适用于多维度风貌 / 实验场景 / 核心成果并置", size=9.5, color=pal.text_muted, align=PP_ALIGN.RIGHT)
        s9_photos = pool.next_group(3, avoid={p_s8} if p_s8 else None)
        triptych_meta = [
            ("01", "核心平台与环境风貌", "展示标志性建筑、科研基地或核心业务现场全景", s9_photos[0]),
            ("02", "关键过程与实验实拍", "呈现研发探索、装置运行或实地观测的高光瞬间", s9_photos[1]),
            ("03", "成果落地与未来图景", "定格阶段性里程碑交付、应用生态与长远愿景", s9_photos[2]),
        ]
        card_w = 3.82
        gap = 0.22
        for idx, (num, title_t, desc_t, src_p) in enumerate(triptych_meta):
            x = 0.72 + idx * (card_w + gap)
            if src_p:
                tp = render_photo(src_p, td / f"s9_t{idx}.jpg", pal, mode="fade_bottom", size=(740, 1020))
                s9.shapes.add_picture(str(tp), Inches(x), Inches(1.16), width=Inches(card_w), height=Inches(5.26))
            _add_rect(s9, x + 0.22, 4.92, 0.42, 0.02, pal.text_main)
            _add_text(s9, x + 0.22, 5.04, 1.2, 0.32, num, size=11, color=pal.text_muted, bold=True)
            _add_text(s9, x + 0.22, 5.34, card_w - 0.44, 0.36, title_t, size=14, color=pal.text_main, bold=True)
            _add_text(s9, x + 0.22, 5.72, card_w - 0.44, 0.56, desc_t, size=9.5, color=pal.text_body, line_spacing=1.38)
        _add_cinematic_footer(s9, ctx, pal, rule_width=11.89)

        # 10. 不对称画册双图策展页（NEW! Asymmetric Editorial Diptych — 强制 2 张互不相同）
        s10 = prs.slides.add_slide(layout_canvas)
        s10_photos = pool.next_group(2, avoid={p for p in s9_photos if p is not None})
        if s10_photos[0]:
            lp10 = td / "s10_main.jpg"
            crop_to_aspect(s10_photos[0], target_size=(1160, 860)).save(lp10, quality=94)
            s10.shapes.add_picture(str(lp10), Inches(0.72), Inches(0.72), width=Inches(7.35), height=Inches(5.20))
        _add_text(s10, 0.72, 6.08, 7.35, 0.38, "FIG. 01   —   主视觉全景特写：支持替换为高清摄影、建筑全景、产品渲染或实验显微大图", size=9.5, color=pal.text_muted)

        if s10_photos[1]:
            rp10 = td / "s10_sub.jpg"
            crop_to_aspect(s10_photos[1], target_size=(680, 520)).save(rp10, quality=94)
            s10.shapes.add_picture(str(rp10), Inches(8.42), Inches(0.72), width=Inches(4.19), height=Inches(3.12))
        _add_rect(s10, 8.42, 4.12, 0.55, 0.02, pal.text_main)
        _add_text(s10, 8.42, 4.28, 4.19, 0.42, "CURATED FOCUS", size=16, color=pal.text_main, bold=True)
        _add_text(
            s10, 8.42, 4.78, 4.19, 1.72,
            "主次分明的不对称画册双图网格：左侧宽银幕主图建立宏大空间感，右上局部特写补充细节视角，右下留白区精准提炼核心洞察。",
            size=11, color=pal.text_body, line_spacing=1.55,
        )
        _add_cinematic_footer(s10, ctx, pal, rule_width=11.89)

        # 11. 满幅电影字幕式视觉特写页（NEW! Full-Bleed Cinema Letterbox Showcase）
        s11 = prs.slides.add_slide(layout_canvas)
        p_s11 = pool.next(avoid={p for p in s10_photos if p is not None})
        if p_s11:
            bg11 = render_photo(p_s11, td / "s11_full.jpg", pal, mode="fade_bottom", size=(1920, 1080))
            s11.shapes.add_picture(str(bg11), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)
        _add_rect(s11, 0.72, 4.92, 0.65, 0.025, pal.text_main)
        _add_text(s11, 0.72, 5.10, 5.8, 0.85, "FULL-BLEED\nCINEMA FEATURE", size=24, color=pal.text_main, bold=True, line_spacing=1.12)
        _add_text(
            s11, 6.85, 5.12, 5.75, 1.15,
            "100% 满幅全出血视觉冲击页：适合展示最具感染力的实景摄影、重大成果特写或发布会高光时刻，底部平滑融入主题基调，文字如电影字幕般清晰沉稳。",
            size=11.5, color=pal.text_body, line_spacing=1.55,
        )
        _add_cinematic_footer(s11, ctx, pal, rule_width=11.89)

        # 12. 全出血大图 + 右对齐编年要点流
        s12 = prs.slides.add_slide(layout_canvas)
        p_s12 = pool.next(avoid={p_s11} if p_s11 else None)
        if p_s12:
            bg12 = render_photo(p_s12, td / "s12.jpg", pal, mode="fade_right")
            s12.shapes.add_picture(str(bg12), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_text(s12, 6.8, 0.95, 5.8, 0.48, "MILESTONES & IMPACT", size=20, color=pal.text_main, bold=True, align=PP_ALIGN.RIGHT)
        r_items = [
            ("- 01  核心立项与基础调研", "明确关键科学问题与边界条件，构建完整基准评测体系。"),
            ("- 02  关键技术与原型突破", "完成核心模块设计，在典型验证集上大幅超越传统基线。"),
            ("- 03  多维试点与数据闭环", "开展跨区域实证观测与反馈调优，验证方案强鲁棒性。"),
            ("- 04  成果沉淀与规模推广", "形成高质量学术论文与标准化工具链，赋能行业长远发展。"),
        ]
        for idx, (head, body) in enumerate(r_items):
            y = 1.78 + idx * 1.15
            _add_text(s12, 6.8, y, 5.8, 0.34, head, size=12.5, color=pal.text_main, bold=True, align=PP_ALIGN.RIGHT)
            _add_text(s12, 6.8, y + 0.36, 5.8, 0.65, body, size=10.5, color=pal.text_body, align=PP_ALIGN.RIGHT, line_spacing=1.40)
        _add_cinematic_footer(s12, ctx, pal)

        # 13. 左栏（极简细框胶囊）+ 右侧双竖图画廊（强制 2 张互不相同）
        s13 = prs.slides.add_slide(layout_canvas)
        _add_text(s13, 0.72, 1.15, 3.6, 0.45, "CORE VISION", size=18, color=pal.text_main, bold=True)
        _add_text(s13, 0.72, 1.78, 3.5, 2.65, "右侧采用杂志画册最经典的双竖版大片并排构图，左侧保持大面积呼吸留白与极简细线胶囊标签，高级感不言自明。", size=12, color=pal.text_body, line_spacing=1.60)
        pill = s13.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.72), Inches(5.78), Inches(2.85), Inches(0.38))
        set_corner_radius(pill, 0.12)
        pill.fill.background()
        set_line_alpha(pill, pal.text_muted, width_pt=0.75, alpha_pct=85)
        _add_text(s13, 0.82, 5.85, 2.65, 0.24, f"{ctx.org_name} · {ctx.sub_org_name or 'Official'}", size=9, color=pal.text_body, align=PP_ALIGN.CENTER)

        s13_photos = pool.next_group(2, avoid={p_s12} if p_s12 else None)
        for g_idx, (gx, src_p) in enumerate([(4.75, s13_photos[0]), (8.82, s13_photos[1])]):
            if src_p:
                vp = td / f"s13_v{g_idx}.jpg"
                crop_to_aspect(src_p, target_size=(760, 1120)).save(vp, quality=94)
                s13.shapes.add_picture(str(vp), Inches(gx), Inches(0.72), width=Inches(3.78), height=Inches(5.78))
        _add_cinematic_footer(s13, ctx, pal, rule_width=11.88)

        # 14. 电影海报级居中致谢封底（避开封面与上一页图片）
        s14 = prs.slides.add_slide(layout_canvas)
        end_avoid = {p for p in [p_cover, *s13_photos] if p is not None}
        p_end = pool.next(avoid=end_avoid)
        if p_end:
            bg14 = render_photo(p_end, td / "s14.jpg", pal, mode="vignette")
            s14.shapes.add_picture(str(bg14), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        _add_centered_brand(s14, ctx, pal, top=2.35, height=0.95)
        _add_text(s14, 2.0, 3.65, 9.333, 0.55, sc.ending_subtitle, size=15, color=pal.text_main, bold=False, align=PP_ALIGN.CENTER)
        _add_text(
            s14, 2.4, 6.35, 8.533, 0.55,
            f"{ctx.full_org_display}  |  {ctx.org_name_en}\n{ctx.motto}" if ctx.motto else f"{ctx.full_org_display}  |  {ctx.org_name_en}",
            size=9.5, color=pal.text_muted, align=PP_ALIGN.CENTER, line_spacing=1.45,
        )

    apply_deck_motion(prs, motion_cfg or {"enabled": True, "transition": "morph", "animate_elements": False})
    store_photo_sources(prs, pool.assignments)
    prs.save(str(output_path))

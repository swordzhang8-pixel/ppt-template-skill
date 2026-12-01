"""
全球通用免 VPN 批量素材采集与联系表生成脚本（v2.4 — 中国大陆 & 海外均免 VPN 开箱即用）
核心目标：把搜图环节的 LLM Token 消耗降低 80%–95%，并实现国内外零配置自动路由、绝不卡死：
1. 本地缓存优先（assets_manifest.json）：同一机构二次换风格 0 网络、0 Token 直接复用；
2. 全球免 VPN 自动路由（--region auto|cn|global，默认 auto）：
   - 海外网络：自动直连 Wikimedia Commons (CC 开源原图) + www.bing.com（短超时检测）；
   - 中国大陆网络：Wikimedia 短超时秒跳过，自动直连 cn.bing.com 免 VPN 通道；
   - 双端共享 20 个商业水印图库域名黑名单 + 非本部实体黑名单；
3. 自动执行分辨率校验、MD5 去重，并将全部候选图拼成 1 张带编号的 contact_sheet.png，
   Agent 只需调 1 次 read_file 即可完成全部视觉初筛与选图！
"""

from __future__ import annotations

import argparse
import hashlib
import html
import json
import math
import re
import sys
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image, ImageDraw

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)

# 商业水印图库域名黑名单（命中直接丢弃）
WATERMARK_DOMAIN_BLACKLIST = (
    "vcg.com",
    "veer.com",
    "58pic.com",
    "nipic.com",
    "shutterstock.com",
    "gettyimages.com",
    "istockphoto.com",
    "alamy.com",
    "dreamstime.com",
    "123rf.com",
    "depositphotos.com",
    "quanjing.com",
    "tuchong.com",
    "699pic.com",
    "ibaotu.com",
    "tukuppt.com",
    "ooopic.com",
    "photophoto.cn",
    "huitu.com",
    "bigstockphoto.com",
)

# 非本部/非实景实体黑名单词（防止混入附属医院、地铁站、人物肖像、细长横幅、平面图、标志等）
ENTITY_BLACKLIST_KEYWORDS = (
    "hospital",
    "附属医院",
    "第一医院",
    "第二医院",
    "人民医院",
    "附中",
    "附小",
    "附属中学",
    "地铁",
    "metro",
    "subway",
    "station",
    "地图",
    "平面图",
    "导览图",
    "二维码",
    "海报",
    "poster",
    "banner",
    "横幅",
    "条幅",
    "展板",
    "校徽",
    "logo",
    "emblem",
    "icon",
    "avatar",
    "portrait",
    "headshot",
    "肖像",
    "头像",
    "人像",
    "合影",
    "证件照",
)


def _http_get(url: str, timeout: float = 8.0) -> Tuple[Optional[bytes], Optional[str]]:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT, "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            if resp.status != 200:
                return None, f"http_{resp.status}"
            max_bytes = 30 * 1024 * 1024
            data = resp.read(max_bytes + 1)
            if len(data) > max_bytes:
                return None, "response_too_large"
            return data, None
    except Exception as exc:
        return None, type(exc).__name__


def _classify_blacklist(url: str, title: str = "") -> Optional[str]:
    u_low = url.lower()
    t_low = title.lower()
    if any(dom in u_low for dom in WATERMARK_DOMAIN_BLACKLIST):
        return "watermark"
    if any(kw in u_low or kw in t_low for kw in ENTITY_BLACKLIST_KEYWORDS):
        return "off_entity"
    return None


def _search_bing_images(
    query: str,
    host: str = "cn.bing.com",
    limit: int = 24,
    timeout: float = 6.0,
    diag: Optional[Dict[str, int]] = None,
) -> List[Tuple[str, str, str]]:
    """Bing 公开图片检索：返回 (murl, title, source_page_url)，并记录网络/解析/过滤分项诊断。"""
    q = urllib.parse.quote(query)
    url = f"https://{host}/images/async?q={q}&first=1&count={limit}&qft=+filterui:imagesize-large"
    raw, err = _http_get(url, timeout=timeout)
    if not raw:
        if diag is not None:
            diag["network_failed"] += 1
        return []
    text = raw.decode("utf-8", errors="ignore")
    matches = re.findall(r'm="(\{[^"]+\})"', text)
    if not matches:
        if diag is not None:
            diag["parse_empty"] += 1
        return []
    results: List[Tuple[str, str, str]] = []
    for m_attr in matches:
        try:
            obj = json.loads(html.unescape(m_attr))
            murl = obj.get("murl", "")
            title = obj.get("t", "")
            purl = obj.get("purl", "")
            if not murl.startswith("http"):
                continue
            reason = _classify_blacklist(murl, title)
            if reason == "watermark":
                if diag is not None:
                    diag["filtered_watermark"] += 1
                continue
            if reason == "off_entity":
                if diag is not None:
                    diag["filtered_off_entity"] += 1
                continue
            results.append((murl, title, purl))
        except Exception:
            continue
    return results


def _search_wikimedia_commons(
    query: str,
    limit: int = 12,
    diag: Optional[Dict[str, int]] = None,
) -> List[Tuple[str, str, str]]:
    """可选增强通道（4 秒短超时）：返回 (img_url, title, description_page_url)。"""
    params = urllib.parse.urlencode(
        {
            "action": "query",
            "format": "json",
            "generator": "search",
            "gsrnamespace": "6",
            "gsrsearch": query,
            "gsrlimit": str(limit),
            "prop": "imageinfo",
            "iiprop": "url|size",
            "iiurlwidth": "1920",
        }
    )
    url = f"https://commons.wikimedia.org/w/api.php?{params}"
    raw, err = _http_get(url, timeout=4.0)
    if not raw:
        if diag is not None:
            diag["network_failed"] += 1
        return []
    try:
        data = json.loads(raw.decode("utf-8"))
        pages = data.get("query", {}).get("pages", {})
    except Exception:
        if diag is not None:
            diag["parse_empty"] += 1
        return []
    if not pages:
        if diag is not None:
            diag["parse_empty"] += 1
        return []
    results: List[Tuple[str, str, str]] = []
    for p in pages.values():
        title = p.get("title", "")
        infos = p.get("imageinfo") or []
        if not infos:
            continue
        info = infos[0]
        img_url = info.get("thumburl") or info.get("url") or ""
        src_page = info.get("descriptionurl") or ""
        w = info.get("width", 0)
        h = info.get("height", 0)
        if w < 1100 or h < 620:
            if diag is not None:
                diag["filtered_small_size"] += 1
            continue
        reason = _classify_blacklist(img_url, title)
        if reason:
            if diag is not None:
                diag[f"filtered_{reason}"] += 1
            continue
        if img_url:
            results.append((img_url, title, src_page))
    return results


def _build_contact_sheet(image_paths: List[Path], out_path: Path, cols: int = 4) -> Path:
    """将所有初筛候选图拼成 1 张带醒目编号的联系表 PNG，Agent 仅需 1 次 read_file 即可选完图。"""
    tw, th = 380, 220
    pad = 18
    header_h = 46
    n = len(image_paths)
    rows = max(1, math.ceil(n / cols))
    w = pad + cols * (tw + pad)
    h = header_h + pad + rows * (th + pad + 22)

    sheet = Image.new("RGB", (w, h), (20, 24, 32))
    draw = ImageDraw.Draw(sheet)
    draw.rectangle([0, 0, w, header_h], fill=(12, 16, 24))
    draw.text((pad, 14), f"CANDIDATE CONTACT SHEET  |  {n} images  (pick valid IDs via --select)", fill=(226, 232, 240))

    for idx, p in enumerate(image_paths):
        r, c = divmod(idx, cols)
        x = pad + c * (tw + pad)
        y = header_h + pad + r * (th + pad + 22)
        try:
            with Image.open(p) as im:
                iw, ih = im.size
                im_rgb = im.convert("RGB")
                im_rgb.thumbnail((tw, th), Image.Resampling.LANCZOS)
                ox = x + (tw - im_rgb.width) // 2
                oy = y + (th - im_rgb.height) // 2
                draw.rectangle([x, y, x + tw, y + th], fill=(32, 38, 50))
                sheet.paste(im_rgb, (ox, oy))
        except Exception:
            iw, ih = 0, 0
        # 左上角醒目编号徽章
        draw.rectangle([x, y, x + 56, y + 26], fill=(15, 23, 42))
        draw.text((x + 10, y + 6), f"#{idx + 1:02d}", fill=(255, 255, 255))
        draw.text((x + 4, y + th + 4), f"{p.name} ({iw}x{ih})", fill=(180, 192, 210))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_path, format="PNG")
    return out_path


def fetch_candidates(
    query: str,
    out_dir: Path,
    count: int = 10,
    min_width: int = 1100,
    min_height: int = 620,
    region: str = "auto",
    enable_wikimedia: bool = True,
    force: bool = False,
) -> Dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    manifest_path = out_dir / "assets_manifest.json"

    # 1. 优先命中本地缓存（0 网络、0 Token）
    if not force and manifest_path.exists():
        try:
            cached = json.loads(manifest_path.read_text(encoding="utf-8"))
            selected = [Path(p) for p in cached.get("selected", []) if Path(p).exists()]
            if (cached.get("query") == query and cached.get("reviewed") is True
                    and len(selected) >= min(4, count)):
                print(f"[CACHE HIT] 命中本地已审核资产缓存（{len(selected)} 张），0 网络请求直接复用：{manifest_path}")
                return cached
        except Exception:
            pass

    # 2. 全球免 VPN 自动路由 + 分项失败诊断（网络失败 / 解析不到 / 尺寸不足 / 比例不符 / 内容黑名单 / 重复）
    diag: Dict[str, int] = {
        "network_failed": 0,
        "parse_empty": 0,
        "filtered_watermark": 0,
        "filtered_off_entity": 0,
        "filtered_small_size": 0,
        "filtered_bad_aspect": 0,
        "filtered_duplicate": 0,
        "download_failed": 0,
    }
    candidates: List[Tuple[str, str, str]] = []
    target_pool = max(24, count * 3)
    if region == "cn":
        candidates.extend(_search_bing_images(query, host="cn.bing.com", limit=target_pool, timeout=7.0, diag=diag))
    elif region == "global":
        if enable_wikimedia:
            candidates.extend(_search_wikimedia_commons(query, limit=14, diag=diag))
        if len(candidates) < target_pool:
            candidates.extend(_search_bing_images(query, host="www.bing.com", limit=target_pool, timeout=6.0, diag=diag))
    else:
        candidates.extend(_search_bing_images(query, host="cn.bing.com", limit=target_pool, timeout=5.0, diag=diag))
        if len(candidates) < count * 2:
            candidates.extend(_search_bing_images(query, host="www.bing.com", limit=target_pool, timeout=5.0, diag=diag))
        if enable_wikimedia and len(candidates) < count * 2:
            candidates.extend(_search_wikimedia_commons(query, limit=12, diag=diag))

    seen_md5: set[str] = set()
    saved_paths: List[Path] = []
    saved_meta: List[Dict[str, Any]] = []

    for url, title, source_page in candidates:
        if len(saved_paths) >= count:
            break
        raw, dl_err = _http_get(url, timeout=7.0)
        if not raw or len(raw) < 25_000:
            diag["download_failed"] += 1
            continue
        digest = hashlib.md5(raw).hexdigest()
        if digest in seen_md5:
            diag["filtered_duplicate"] += 1
            continue
        tmp_file = out_dir / f"_tmp_{len(saved_paths)+1}.bin"
        tmp_file.write_bytes(raw)
        try:
            with Image.open(tmp_file) as im:
                iw, ih = im.size
                aspect = iw / max(1, ih)
                if iw < min_width or ih < min_height:
                    diag["filtered_small_size"] += 1
                    tmp_file.unlink(missing_ok=True)
                    continue
                # 仅接受适合 PPT 风景/建筑构图的横幅比例 (1.15~2.15)，拦截竖版肖像与超长细横幅
                if not (1.15 <= aspect <= 2.15):
                    diag["filtered_bad_aspect"] += 1
                    tmp_file.unlink(missing_ok=True)
                    continue
                rgb = im.convert("RGB")
                dest = out_dir / f"cand_{len(saved_paths)+1:02d}.jpg"
                rgb.save(dest, format="JPEG", quality=92)
            tmp_file.unlink(missing_ok=True)
            seen_md5.add(digest)
            saved_paths.append(dest)
            saved_meta.append(
                {
                    "id": len(saved_paths),
                    "path": str(dest.resolve()),
                    "width": iw,
                    "height": ih,
                    "title": title[:100],
                    "url": url,
                    "source_page": source_page,
                }
            )
        except Exception:
            diag["download_failed"] += 1
            tmp_file.unlink(missing_ok=True)
            continue

    contact_sheet = _build_contact_sheet(saved_paths, out_dir / "contact_sheet.png") if saved_paths else None
    manifest = {
        "query": query,
        "region": region,
        "diagnostics": diag,
        "candidates": saved_meta,
        "contact_sheet": str(contact_sheet.resolve()) if contact_sheet else None,
        "selected": [],
        "reviewed": False,
    }
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        f"[DIAG] 采图诊断: 成功={len(saved_paths)} | 网络失败={diag['network_failed']} | 页面解析为空={diag['parse_empty']} | "
        f"下载失败={diag['download_failed']} | 尺寸不足={diag['filtered_small_size']} | 比例不符(肖像/横幅)={diag['filtered_bad_aspect']} | "
        f"内容/实体不符={diag['filtered_off_entity']} | 水印黑名单={diag['filtered_watermark']} | 去重={diag['filtered_duplicate']}"
    )
    if len(saved_paths) < 4:
        print(
            f"[FUSE TRIGGERED] 本轮仅抓到 {len(saved_paths)} 张达标高清实景图（< 4 张）。"
            f"请结合上方 [DIAG] 原因排查，或直接使用用户本地照片 / image-generator 兜底。"
        )
    else:
        print(f"[OK] 已抓取 {len(saved_paths)} 张去重高清候选图（已保留 source_page 来源页），联系表：{contact_sheet}")
        print(f"[NEXT] Agent 仅需调用 1 次 read_file 查看 {contact_sheet}，再运行 --select 1,3,5,... 固化选图。")
    return manifest


def apply_selection(out_dir: Path, select_ids: List[int]) -> Path:
    manifest_path = out_dir / "assets_manifest.json"
    if not manifest_path.exists():
        raise FileNotFoundError(f"未找到 {manifest_path}，请先执行抓取。")
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    id_map = {item["id"]: item["path"] for item in manifest.get("candidates", [])}
    chosen = [id_map[i] for i in select_ids if i in id_map and Path(id_map[i]).exists()]
    if len(chosen) != len(set(select_ids)):
        raise ValueError("Selection contains unknown IDs or missing files")
    manifest["selected"] = list(dict.fromkeys(chosen))
    manifest["reviewed"] = True
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[OK] 已固化 {len(chosen)} 张精选素材到缓存清单：{manifest_path}")
    return manifest_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Domestic-friendly batch photo fetcher with contact sheet & local cache.")
    parser.add_argument("--query", default="", help="Search query (e.g. '现代高校图书馆 校园建筑 风景')")
    parser.add_argument("--out", required=True, help="Output directory (e.g. workspace/<org_slug>/photos)")
    parser.add_argument("--count", type=int, default=10, help="Target candidate image count (default: 10)")
    parser.add_argument(
        "--region",
        choices=["auto", "cn", "global"],
        default="auto",
        help="Zero-VPN routing mode: auto (Mainland China + Global auto-fallback), cn (Mainland China only), global (Wikimedia + www.bing.com)",
    )
    parser.add_argument("--no-wikimedia", action="store_true", help="Disable Wikimedia Commons fallback")
    parser.add_argument("--force", action="store_true", help="Ignore existing cache and re-fetch")
    parser.add_argument("--select", default="", help="Comma-separated candidate IDs to finalize into manifest (e.g. '1,3,5,7')")
    args = parser.parse_args()

    out_dir = Path(args.out)
    if args.select:
        ids = [int(x.strip()) for x in args.select.split(",") if x.strip().isdigit()]
        apply_selection(out_dir, ids)
        return

    if not args.query:
        print("[ERROR] 请提供 --query 参数或 --select 参数。", file=sys.stderr)
        sys.exit(2)

    fetch_candidates(
        query=args.query,
        out_dir=out_dir,
        count=args.count,
        region=args.region,
        enable_wikimedia=not args.no_wikimedia,
        force=args.force,
    )


if __name__ == "__main__":
    main()

"""Bounded concurrent photo collection with explicit review and institutional caching."""

from __future__ import annotations

import argparse
import io
import time
from concurrent.futures import ThreadPoolExecutor, wait, FIRST_COMPLETED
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

from PIL import Image, ImageDraw, ImageFilter, ImageStat
from run_metrics import RunMetrics, write_json_atomic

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
    deadline = time.monotonic() + timeout
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            if resp.status != 200:
                return None, f"http_{resp.status}"
            max_bytes = 30 * 1024 * 1024
            chunks = []
            size = 0
            reader = getattr(resp, "read1", resp.read)
            while time.monotonic() < deadline:
                chunk = reader(min(65536, max_bytes + 1 - size))
                if not chunk:
                    return b"".join(chunks), None
                chunks.append(chunk)
                size += len(chunk)
                if size > max_bytes:
                    return None, "response_too_large"
            return None, "read_deadline"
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
    timeout: float = 4.0,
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
    raw, err = _http_get(url, timeout=timeout)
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
        if w < 1400 or h < 780:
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


def _compute_sharpness_score(im: Image.Image) -> float:
    """计算图像归一化边缘清晰度得分，拦截“标称高清但实际模糊/低清放大”的糊图。"""
    sample = im.convert("L").resize((640, 360), Image.Resampling.BILINEAR)
    edges = sample.filter(ImageFilter.FIND_EDGES)
    # 避开 4px 边缘黑框
    inner = edges.crop((4, 4, 636, 356))
    return float(ImageStat.Stat(inner).mean[0])



def _inspect_photo(raw, min_width, min_height, min_sharpness):
    with Image.open(io.BytesIO(raw)) as image:
        width, height = image.size
        if width < min_width or height < min_height:
            return None, {}, "filtered_small_size"
        if not 1.15 <= width / max(1, height) <= 2.15:
            return None, {}, "filtered_bad_aspect"
        sharpness = _compute_sharpness_score(image)
        if sharpness < min_sharpness:
            return None, {}, "filtered_blurry"
        return image.convert("RGB"), {
            "width": width, "height": height, "sharpness": round(sharpness, 1)
        }, None


def _institution_cache(cache_dir, org_id):
    identity = org_id.strip().casefold()
    key = hashlib.sha256(identity.encode("utf-8")).hexdigest()[:24]
    return Path(cache_dir) / key


def _reviewed_entries(path, query, org_id, min_width, min_height, min_sharpness):
    """Revalidate content hashes and quality before reusing approved assets."""
    try:
        manifest = json.loads(path.read_text(encoding="utf-8"))
        if org_id:
            if manifest.get("org_id", "").strip().casefold() != org_id.strip().casefold():
                return []
        elif manifest.get("query") != query:
            return []
        if not manifest.get("reviewed"):
            return []
        candidates = manifest.get("approved", manifest.get("candidates", []))
        selected = set(manifest.get("selected", []))
        entries = []
        seen = set()
        for item in candidates:
            try:
                source = Path(item["path"])
                if str(source) not in selected:
                    continue
                raw = source.read_bytes()
                digest = hashlib.sha256(raw).hexdigest()
                if item.get("sha256") != digest or digest in seen:
                    continue
                _, metadata, reason = _inspect_photo(raw, min_width, min_height, min_sharpness)
                if reason is None:
                    entries.append({**item, **metadata, "path": str(source.resolve()), "sha256": digest})
                    seen.add(digest)
            except (OSError, KeyError, ValueError, TypeError, AttributeError):
                continue
        return entries
    except (OSError, KeyError, ValueError, TypeError, AttributeError):
        return []


def _download_photo(url, request_timeout, deadline):
    remaining = deadline - time.monotonic()
    if remaining <= 0:
        return None, "budget_exhausted"
    return _http_get(url, timeout=min(request_timeout, remaining))


def fetch_candidates(
    query: str,
    out_dir: Path,
    count: Optional[int] = None,
    min_width: int = 1400,
    min_height: int = 780,
    min_sharpness: float = 14.0,
    region: str = "auto",
    enable_wikimedia: bool = True,
    force: bool = False,
    style: str = "academic",
    workers: int = 4,
    budget_seconds: float = 90.0,
    max_candidates: int = 32,
    request_timeout: float = 7.0,
    org_id: Optional[str] = None,
    cache_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    count = count if count is not None else (16 if style == "cinematic" else 8)
    if count < 1 or workers < 1 or workers > 8 or budget_seconds <= 0 or max_candidates < 1 or request_timeout <= 0:
        raise ValueError("Positive counts/time limits and 1-8 workers are required")
    if region not in ("auto", "cn", "global"):
        raise ValueError("Unknown search region")
    org_id = (org_id.strip() or None) if org_id else None
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    cache_dir = Path(cache_dir or Path(__file__).resolve().parents[1] / "workspace" / "asset_cache").resolve()
    manifest_path = out_dir / "assets_manifest.json"
    metrics = RunMetrics()
    deadline = time.monotonic() + budget_seconds
    approved = []
    with metrics.stage("asset_cache_lookup"):
        if not force:
            cache_paths = [manifest_path]
            if org_id:
                cache_paths.append(_institution_cache(cache_dir, org_id) / "assets_manifest.json")
            seen = set()
            for path in cache_paths:
                for entry in _reviewed_entries(path, query, org_id, min_width, min_height, min_sharpness):
                    if entry["sha256"] not in seen:
                        approved.append(entry)
                        seen.add(entry["sha256"])

    saved_meta = [{**item, "id": index + 1} for index, item in enumerate(approved[:count])]
    fully_cached = len(saved_meta) >= count
    diagnostics = {name: 0 for name in (
        "network_failed", "parse_empty", "filtered_watermark", "filtered_off_entity",
        "filtered_small_size", "filtered_bad_aspect", "filtered_blurry",
        "filtered_duplicate", "download_failed", "budget_exhausted",
    )}
    metrics.counters.update(search_requests=0, download_attempts=0, cache_hits=len(saved_meta))
    candidates = []
    if not fully_cached:
        with metrics.stage("asset_search"):
            channels = (["cn"] if region == "cn" else ["commons", "global"] if region == "global"
                        else ["cn", "global", "commons"])
            for channel in channels:
                if len(candidates) >= max_candidates or time.monotonic() >= deadline:
                    break
                if channel == "commons" and not enable_wikimedia:
                    continue
                timeout = min(5.0, max(0.01, deadline - time.monotonic()))
                metrics.counters["search_requests"] += 1
                if channel == "commons":
                    results = _search_wikimedia_commons(query, limit=12, diag=diagnostics, timeout=timeout)
                else:
                    host = "cn.bing.com" if channel == "cn" else "www.bing.com"
                    results = _search_bing_images(query, host=host, limit=max_candidates,
                                                  timeout=timeout, diag=diagnostics)
                known_urls = {item[0] for item in candidates}
                for item in results:
                    if item[0] not in known_urls:
                        candidates.append(item)
                        known_urls.add(item[0])
                    if len(candidates) >= max_candidates:
                        break

        with metrics.stage("asset_download_and_filter"):
            seen_raw = set()
            seen_images = {item["sha256"] for item in saved_meta}
            executor = ThreadPoolExecutor(max_workers=workers)
            pending = {}
            position = 0
            try:
                while len(saved_meta) < count:
                    needed = min(workers, count - len(saved_meta))
                    while len(pending) < needed and position < len(candidates) and time.monotonic() < deadline:
                        candidate = candidates[position]
                        position += 1
                        future = executor.submit(_download_photo, candidate[0], request_timeout, deadline)
                        pending[future] = candidate
                        metrics.counters["download_attempts"] += 1
                    if not pending:
                        break
                    remaining = deadline - time.monotonic()
                    if remaining <= 0:
                        diagnostics["budget_exhausted"] = 1
                        break
                    completed, _ = wait(pending, timeout=remaining, return_when=FIRST_COMPLETED)
                    if not completed:
                        diagnostics["budget_exhausted"] = 1
                        break
                    for future in completed:
                        if time.monotonic() >= deadline:
                            diagnostics["budget_exhausted"] = 1
                            break
                        url, title, source_page = pending.pop(future)
                        try:
                            raw, error = future.result()
                            if not raw or len(raw) < 80_000:
                                diagnostics["download_failed"] += 1
                                continue
                            raw_hash = hashlib.sha256(raw).hexdigest()
                            if raw_hash in seen_raw:
                                diagnostics["filtered_duplicate"] += 1
                                continue
                            seen_raw.add(raw_hash)
                            image, metadata, reason = _inspect_photo(raw, min_width, min_height, min_sharpness)
                            if reason:
                                diagnostics[reason] += 1
                                continue
                            encoded = io.BytesIO()
                            image.save(encoded, format="JPEG", quality=92)
                            data = encoded.getvalue()
                            digest = hashlib.sha256(data).hexdigest()
                            if digest in seen_images:
                                diagnostics["filtered_duplicate"] += 1
                                continue
                            if time.monotonic() >= deadline:
                                diagnostics["budget_exhausted"] = 1
                                break
                            dest = out_dir / f"cand_{digest}.jpg"
                            dest.write_bytes(data)
                            saved_meta.append({
                                "id": len(saved_meta) + 1, "path": str(dest), "sha256": digest,
                                **metadata, "title": title[:100], "url": url, "source_page": source_page,
                            })
                            seen_images.add(digest)
                        except Exception:
                            diagnostics["download_failed"] += 1
                        if len(saved_meta) >= count:
                            break
            finally:
                # Workers only return bytes. They never write assets or mutate the manifest.
                for future in pending:
                    future.cancel()
                executor.shutdown(wait=False, cancel_futures=True)
                metrics.counters["discarded_inflight"] = len(pending)

    if time.monotonic() >= deadline and not fully_cached:
        diagnostics["budget_exhausted"] = 1
    with metrics.stage("contact_sheet"):
        paths = [Path(item["path"]) for item in saved_meta]
        contact_sheet = _build_contact_sheet(paths, out_dir / "contact_sheet.png") if paths else None
    manifest = {
        "query": query, "org_id": org_id, "style": style, "requested_count": count,
        "region": region, "diagnostics": diagnostics, "candidates": saved_meta,
        "contact_sheet": str(contact_sheet) if contact_sheet else None,
        "selected": [item["path"] for item in saved_meta if item["sha256"] in {p["sha256"] for p in approved}],
        "reviewed": bool(approved), "review_pending": not fully_cached, "cache_dir": str(cache_dir),
        "limits": {"workers": workers, "budget_seconds": budget_seconds, "max_candidates": max_candidates},
        "timings": metrics.snapshot(),
    }
    write_json_atomic(manifest_path, manifest)
    print(f"[DIAG] approved_cache={len(approved)} candidates={len(saved_meta)}/{count} attempts={metrics.counters['download_attempts']} filters={diagnostics}")
    if fully_cached:
        print(f"[CACHE HIT] Reusing {len(saved_meta)} reviewed, hash-verified images")
    elif len(saved_meta) < count:
        print("[FUSE TRIGGERED] Photo target not met within this round. Review diagnostics before one targeted retry.")
    else:
        print(f"[NEXT] Review {contact_sheet} and confirm IDs with --select")
    return manifest


def apply_selection(out_dir: Path, select_ids: List[int]) -> Path:
    manifest_path = Path(out_dir) / "assets_manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    id_map = {item["id"]: item for item in manifest.get("candidates", [])}
    ids = list(dict.fromkeys(select_ids))
    if not ids or any(index not in id_map or not Path(id_map[index]["path"]).is_file() for index in ids):
        raise ValueError("Selection must contain existing candidate IDs")
    chosen = []
    for index in ids:
        entry = dict(id_map[index])
        raw = Path(entry["path"]).read_bytes()
        digest = hashlib.sha256(raw).hexdigest()
        if entry.get("sha256") and entry["sha256"] != digest:
            raise ValueError("Candidate content changed after collection; fetch and review it again")
        entry["sha256"] = digest
        chosen.append(entry)
    manifest["selected"] = [entry["path"] for entry in chosen]
    manifest["reviewed"] = True
    manifest["review_pending"] = False
    write_json_atomic(manifest_path, manifest)
    if manifest.get("org_id"):
        directory = _institution_cache(manifest["cache_dir"], manifest["org_id"])
        directory.mkdir(parents=True, exist_ok=True)
        cache_path = directory / "assets_manifest.json"
        try:
            existing = json.loads(cache_path.read_text(encoding="utf-8"))
            approved = {item["sha256"]: item for item in existing.get("approved", [])}
        except (OSError, ValueError, KeyError, TypeError, AttributeError):
            approved = {}
        for entry in chosen:
            source = Path(entry["path"])
            dest = directory / f"{entry['sha256']}.jpg"
            if not dest.exists() or hashlib.sha256(dest.read_bytes()).hexdigest() != entry["sha256"]:
                dest.write_bytes(source.read_bytes())
            approved[entry["sha256"]] = {**entry, "path": str(dest)}
        cache_manifest = {
            "org_id": manifest["org_id"], "reviewed": True,
            "approved": list(approved.values()), "selected": [item["path"] for item in approved.values()],
        }
        write_json_atomic(cache_path, cache_manifest)
    print(f"[OK] Reviewed {len(chosen)} selected assets")
    return manifest_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Bounded concurrent photo search with reviewed institutional caching.")
    parser.add_argument("--query", default="")
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--style", choices=["academic", "tech_dark", "formal_gov", "eco_fresh", "cinematic"], default="academic")
    parser.add_argument("--count", type=int, help="Default is 8 for standard styles and 16 for cinematic")
    parser.add_argument("--workers", type=int, default=4)
    parser.add_argument("--budget-seconds", type=float, default=90)
    parser.add_argument("--max-candidates", type=int, default=32)
    parser.add_argument("--request-timeout", type=float, default=7)
    parser.add_argument("--org-id", help="Explicit canonical institution identity, including campus/department when needed")
    parser.add_argument("--cache-dir", type=Path)
    parser.add_argument("--region", choices=["auto", "cn", "global"], default="auto")
    parser.add_argument("--no-wikimedia", action="store_true")
    parser.add_argument("--force", action="store_true")
    parser.add_argument("--select", default="")
    args = parser.parse_args()
    if args.select:
        try:
            ids = [int(value.strip()) for value in args.select.split(",")]
            apply_selection(args.out, ids)
        except (ValueError, OSError) as exc:
            parser.error(str(exc))
        return
    if not args.query:
        parser.error("--query is required for collection")
    try:
        fetch_candidates(
            args.query, args.out, count=args.count, style=args.style, workers=args.workers,
            budget_seconds=args.budget_seconds, max_candidates=args.max_candidates,
            request_timeout=args.request_timeout, org_id=args.org_id, cache_dir=args.cache_dir,
            region=args.region, enable_wikimedia=not args.no_wikimedia, force=args.force,
        )
    except ValueError as exc:
        parser.error(str(exc))


if __name__ == "__main__":
    main()

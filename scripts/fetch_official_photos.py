# -*- coding: utf-8 -*-
"""
Fetch watermark-free real-world photos from authoritative Chinese government / official news sites
and record exact referring article URLs (purl) + image URLs (murl) in manifest.json.

Usage:
    python scripts/fetch_official_photos.py --query "设施蔬菜 智慧大棚 农业农村局" --out ./photos --limit 3
"""

import argparse
import html as html_lib
import json
import os
import re
import ssl
import urllib.parse
import urllib.request
from io import BytesIO
from pathlib import Path
from PIL import Image

GOOD_DOMAINS = (
    ".gov.cn", "news.cn", "xinhuanet.com", "people.com.cn", "gmw.cn",
    "farmer.com.cn", "chinanews.com.cn", "cnr.cn", "cctv.com",
    "jschina.com.cn", "hebei.com.cn", "anhuinews.com", "xhby.net", "rrtn.cn",
)

BAD_SUBSTRINGS = (
    "vip.people.com.cn", "vcg.com", "58pic", "nipic", "nximg", "veer.com",
    "shutterstock", "istock", "getty", "tukuppt", "ibaotu", "699pic", "quanjing",
)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "zh-CN,zh;q=0.9",
}


def fetch_photos(query: str, out_dir: Path, tag: str = "photo", limit: int = 3,
                 min_w: int = 650, min_h: int = 400, min_ratio: float = 1.25, max_ratio: float = 1.95):
    out_dir.mkdir(parents=True, exist_ok=True)
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE

    search_url = "https://cn.bing.com/images/async?" + urllib.parse.urlencode(
        {"q": query, "first": "1", "count": "35", "mmasync": "1"}
    )
    raw = urllib.request.urlopen(
        urllib.request.Request(search_url, headers=HEADERS), timeout=14, context=ctx
    ).read().decode("utf-8", errors="ignore")

    m_attrs = re.findall(r'\bm="(\{[^"]+?\})"', raw)
    records = []
    saved = 0

    for ma in m_attrs:
        try:
            obj = json.loads(html_lib.unescape(ma))
        except Exception:
            continue
        murl = obj.get("murl", "")
        purl = obj.get("purl", "")
        title = obj.get("t", "")
        if not murl or not purl:
            continue
        pu_low, mu_low = purl.lower(), murl.lower()
        if any(b in pu_low or b in mu_low for b in BAD_SUBSTRINGS):
            continue
        if not any(gd in pu_low or gd in mu_low for gd in GOOD_DOMAINS):
            continue
        if any(ext in mu_low for ext in (".gif", ".svg", ".webp")):
            continue

        try:
            req = urllib.request.Request(murl, headers={**HEADERS, "Referer": purl})
            data = urllib.request.urlopen(req, timeout=10, context=ctx).read()
            pil = Image.open(BytesIO(data))
            w, h = pil.size
            ratio = w / max(h, 1)
            if w >= min_w and h >= min_h and min_ratio <= ratio <= max_ratio:
                saved += 1
                fn = f"{tag}_{saved}.jpg"
                pil.convert("RGB").save(out_dir / fn, "JPEG", quality=92)
                rec = {"file": fn, "w": w, "h": h, "title": title, "purl": purl, "murl": murl}
                records.append(rec)
                print(f"[OK] {fn} ({w}x{h}) | {title[:45]} | {purl}")
                if saved >= limit:
                    break
        except Exception:
            continue

    manifest_path = out_dir / "manifest.json"
    existing = []
    if manifest_path.exists():
        try:
            existing = json.loads(manifest_path.read_text(encoding="utf-8"))
        except Exception:
            existing = []
    existing.extend(records)
    manifest_path.write_text(json.dumps(existing, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Saved {len(records)} official photos -> {out_dir}")
    return records


def main():
    ap = argparse.ArgumentParser(description="Fetch traceable official real-world photos.")
    ap.add_argument("--query", required=True, help="Chinese search query (avoid site:/OR syntax)")
    ap.add_argument("--out", required=True, help="Output directory")
    ap.add_argument("--tag", default="photo", help="Filename prefix")
    ap.add_argument("--limit", type=int, default=3, help="Max photos to save")
    args = ap.parse_args()
    fetch_photos(args.query, Path(args.out), tag=args.tag, limit=args.limit)


if __name__ == "__main__":
    main()

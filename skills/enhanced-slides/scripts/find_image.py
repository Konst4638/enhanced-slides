import argparse
import html
import json
import re
import sys
import urllib.parse
import urllib.request

API = "https://commons.wikimedia.org/w/api.php"
UA = "enhanced-slides-plugin/1.0 (PowerPoint generator; image search)"
FREE = ("cc0", "public domain", "pd", "cc by", "cc-by", "cc by-sa", "cc-by-sa", "attribution")


def clean(v):
    v = re.sub(r"<[^>]+>", "", html.unescape(str(v or "")))
    return re.sub(r"\s+", " ", v).strip()


def search(query, n, landscape):
    params = {
        "action": "query", "format": "json", "generator": "search", "gsrnamespace": 6,
        "gsrsearch": f"{query} filetype:bitmap", "gsrlimit": min(50, n * 3), "prop": "imageinfo",
        "iiprop": "url|size|mime|extmetadata", "iiurlwidth": 1920,
    }
    req = urllib.request.Request(API + "?" + urllib.parse.urlencode(params), headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=20) as r:
        data = json.load(r)
    pages = sorted(data.get("query", {}).get("pages", {}).values(), key=lambda p: p.get("index", 0))
    out = []
    for p in pages:
        info = (p.get("imageinfo") or [{}])[0]
        if info.get("mime") not in ("image/jpeg", "image/png"):
            continue
        w, h = info.get("width", 0), info.get("height", 0)
        if min(w, h) < 700 or (landscape and w < h):
            continue
        meta = info.get("extmetadata", {})
        lic = clean(meta.get("LicenseShortName", {}).get("value"))
        if not any(f in lic.lower() for f in FREE):
            continue
        out.append({
            "title": p["title"].replace("File:", ""),
            "size": f"{w}x{h}",
            "license": lic,
            "author": clean(meta.get("Artist", {}).get("value"))[:80],
            "description": clean(meta.get("ImageDescription", {}).get("value"))[:160],
            "download": (info.get("thumburl") or info.get("url") or "").split("?")[0],
            "page": info.get("descriptionurl"),
        })
        if len(out) >= n:
            break
    return out


def main():
    ap = argparse.ArgumentParser(description="Search freely licensed photos on Wikimedia Commons")
    ap.add_argument("query", nargs="+", help="search terms, English usually finds more")
    ap.add_argument("-n", type=int, default=8)
    ap.add_argument("--any-shape", action="store_true", help="also list portrait images")
    a = ap.parse_args()
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    try:
        res = search(" ".join(a.query), a.n, not a.any_shape)
    except Exception as e:
        print(f"search failed: {e}", file=sys.stderr)
        sys.exit(2)
    if not res:
        print("no freely licensed landscape photos found; try other or English terms")
    for k, r in enumerate(res, 1):
        print(f"{k}. {r['title']}  [{r['size']}]  {r['license']}  by {r['author'] or 'unknown'}")
        if r["description"]:
            print(f"   {r['description']}")
        print(f"   download: {r['download']}")
        print(f"   page: {r['page']}")
        print(f"   credit: {r['author'] or 'unknown'}, {r['license']}, Wikimedia Commons: {r['page']}")


if __name__ == "__main__":
    main()

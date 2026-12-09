import argparse
import io
import json
import os
import sys
import urllib.request

from PIL import Image, ImageOps

UA = "enhanced-slides-plugin/1.0 (PowerPoint generator; image download)"
MAX_BYTES = 25 * 1024 * 1024


def load(src):
    if os.path.exists(src):
        with open(src, "rb") as f:
            return f.read()
    if not src.lower().startswith("https://"):
        raise SystemExit("only https URLs or local files are accepted")
    req = urllib.request.Request(src, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=30) as r:
        ctype = r.headers.get("Content-Type", "")
        if not ctype.startswith("image/"):
            raise SystemExit(f"not an image (Content-Type {ctype or 'missing'})")
        data = r.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise SystemExit("image is larger than 25 MB")
    return data


def main():
    ap = argparse.ArgumentParser(description="Download or copy an image into the deck folder, cleaned and resized")
    ap.add_argument("source", help="https URL (e.g. the download line of find_image.py) or a local file")
    ap.add_argument("-o", "--out", required=True, help="target file, e.g. img/eiffel-tower.jpg")
    ap.add_argument("--credit", default="", help="source line for the sources slide: author, licence, page URL")
    ap.add_argument("--max", type=int, default=1920, help="longest side in pixels")
    a = ap.parse_args()
    data = load(a.source)
    try:
        im = Image.open(io.BytesIO(data))
        im.load()
    except Exception:
        raise SystemExit("the file is not a readable image")
    im = ImageOps.exif_transpose(im)
    im.thumbnail((a.max, a.max))
    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    ext = os.path.splitext(a.out)[1].lower()
    if ext in (".jpg", ".jpeg"):
        im.convert("RGB").save(a.out, "JPEG", quality=88, optimize=True)
    elif ext == ".png":
        im.save(a.out, "PNG", optimize=True)
    else:
        raise SystemExit("use .jpg or .png as target")
    folder = os.path.dirname(os.path.abspath(a.out))
    cpath = os.path.join(folder, "credits.json")
    credits = {}
    if os.path.exists(cpath):
        with open(cpath, encoding="utf8") as f:
            credits = json.load(f)
    credits[os.path.basename(a.out)] = {"credit": a.credit, "source": a.source}
    with open(cpath, "w", encoding="utf8") as f:
        json.dump(credits, f, ensure_ascii=False, indent=2)
    print(f"saved {a.out} ({im.width}x{im.height})")
    if not a.credit:
        print("warning: no --credit given; add the image source to the sources slide yourself")


if __name__ == "__main__":
    main()

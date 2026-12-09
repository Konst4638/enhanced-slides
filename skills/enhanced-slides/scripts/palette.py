import argparse
import json
import os
import sys

from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_deck as B


def font(size):
    for f in B.FONT_FILES:
        if f and os.path.exists(f):
            return ImageFont.truetype(f, size)
    return ImageFont.load_default()


def swatch(t, title, out):
    W, H = 1280, 720
    im = Image.new("RGB", (W, H), "#" + t["background"])
    d = ImageDraw.Draw(im)
    hl, soft, tx = "#" + t["highlight"], "#" + t["icon"], "#" + t["text"]
    d.ellipse((W / 2 - 55, 150, W / 2 + 55, 260), outline=hl, width=7)
    d.text((W / 2, 330), title, font=font(64), fill=tx, anchor="mm")
    d.text((W / 2, 405), "Subtitle in the muted colour", font=font(26), fill="#" + t["muted"], anchor="mm")
    d.line((180, 560, W - 180, 560), fill=soft, width=4)
    for k, x in enumerate((330, 640, 950)):
        d.line((x, 535, x, 585), fill=soft, width=4)
        d.rounded_rectangle((x - 22, 470, x + 22, 514), radius=6, outline=soft if k != 1 else hl, width=4)
    for k, role in enumerate(("background", "text", "muted", "icon", "highlight")):
        d.rectangle((60 + 240 * k, 640, 260 + 240 * k, 690), fill="#" + t[role], outline="#000000")
    im.save(out)


def main():
    ap = argparse.ArgumentParser(description="Turn a base colour and an accent into an Enhanced Slides theme and check it")
    ap.add_argument("base", help="dark base colour of the topic, hex, e.g. 3B2A12")
    ap.add_argument("accent", nargs="?", help="accent colour for the big icons, hex, e.g. F2B705")
    ap.add_argument("--title", default="Beispiel")
    ap.add_argument("--png", help="write a preview image of the palette")
    a = ap.parse_args()
    pal = {"base": a.base.lstrip("#")}
    if a.accent:
        pal["accent"] = a.accent.lstrip("#")
    t = B.make_theme({"palette": pal})
    bg = t["background"]
    print(json.dumps({"theme": {"palette": pal}}, ensure_ascii=False))
    print("derived:")
    ok = True
    for role, need in (("text", 4.5), ("muted", 4.5), ("icon", 3.0), ("highlight", 3.0)):
        k = B.contrast(t[role], bg)
        ok &= k >= need
        print(f"  {role:10} {t[role]}  contrast {k:5.2f}  {'ok' if k >= need else 'TOO LOW'}")
    print(f"  {'background':10} {bg}  {'ok' if B.luminance(bg) <= 0.18 else 'TOO LIGHT'}")
    if a.base.lstrip("#").upper() != bg:
        print(f"note: base {a.base} was adjusted to {bg} (calmer saturation or darker, so white text stays readable)")
    if a.png:
        swatch(t, a.title, a.png)
        print("preview:", os.path.abspath(a.png))
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()

import argparse
import colorsys
import copy
import datetime
import io
import json
import math
import os
import re
import sys
import subprocess
import tempfile
import unicodedata
import uuid

from lxml import etree
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.util import Emu, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.normpath(os.path.join(HERE, "..", "assets"))
W, H = 13.333, 7.5
EMU = 914400

NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
NS_ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"

TAG = bytes.fromhex("6d61646520627920 6b6f6e737434363338".replace(" ", ""))

DEFAULT_THEME = {
    "background": "595959",
    "text": "FFFFFF",
    "muted": "D9D9D9",
    "line": "D9D9D9",
    "icon": "D9D9D9",
    "box_line": "D9D9D9",
    "highlight": "D9D9D9",
    "font": "Arial Black",
    "header": "center",
    "icon_stroke": 1.5,
    "morph_speed": "slow",
    "section_outro": True,
    "accent": {
        "red": "C00000",
        "yellow": "FFFF00",
        "blue": "0070C0",
        "screen": "5BB8E8",
        "green": "70AD47",
        "orange": "ED7D31",
    },
    "sizes": {
        "cover": 54,
        "section": 66,
        "subsection": 54,
        "header": 40,
        "statement": 32,
        "label": 24,
        "body": 18,
        "small": 16,
        "box": 14,
        "caption": 12,
        "source": 11,
    },
}

FONT_FILES = [
    os.environ.get("ENHANCED_SLIDES_FONT", ""),
    r"C:\Windows\Fonts\ariblk.ttf",
    "/Library/Fonts/Arial Black.ttf",
    "/System/Library/Fonts/Supplemental/Arial Black.ttf",
    "/usr/share/fonts/truetype/msttcorefonts/Arial_Black.ttf",
    "/usr/share/fonts/truetype/msttcorefonts/ariblk.ttf",
]

_font = None
_font_loaded = False


def measure_font():
    global _font, _font_loaded
    if not _font_loaded:
        _font_loaded = True
        for f in FONT_FILES:
            if f and os.path.exists(f):
                try:
                    _font = ImageFont.truetype(f, 100)
                    break
                except OSError:
                    pass
    return _font


def line_width(text, size):
    f = measure_font()
    if f is not None:
        return f.getlength(text) * size / 100.0 / 72.0
    return len(text) * 0.66 * size / 72.0


def text_width(text, size):
    return max((line_width(l, size) for l in str(text).split("\n")), default=0.0)


def text_height(text, size, spacing=1.2):
    return len(str(text).split("\n")) * size * spacing / 72.0


def wrapped_lines(text, size, width):
    total = 0
    for raw in str(text).split("\n"):
        words = raw.split(" ")
        cur = ""
        n = 1
        for w in words:
            trial = (cur + " " + w).strip()
            if line_width(trial, size) > width and cur:
                n += 1
                cur = w
            else:
                cur = trial
        total += n
    return total


def fit_size(text, size, max_w, min_size=20):
    s = size
    while s > min_size and text_width(text, s) > max_w:
        s -= 2
    return s


def slug(text):
    t = unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode()
    t = re.sub(r"[^a-zA-Z0-9]+", "-", t).strip("-").lower()
    return t or "x"


def deep_merge(base, extra):
    out = copy.deepcopy(base)
    for k, v in (extra or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = v
    return out


def hex_rgb(h):
    h = str(h).lstrip("#")
    return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))


def rgb_hex(c):
    return "".join(f"{max(0, min(255, round(v * 255))):02X}" for v in c)


def luminance(h):
    def ch(v):
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = (ch(v) for v in hex_rgb(h))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(a, b):
    la, lb = sorted((luminance(a), luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def with_lightness(h, s, target, against, lo, hi, darker):
    best = None
    for _ in range(40):
        mid = (lo + hi) / 2
        c = rgb_hex(colorsys.hls_to_rgb(h, mid, s))
        k = contrast(c, against)
        if k >= target:
            best = c
            if darker:
                lo = mid
            else:
                hi = mid
        elif darker:
            hi = mid
        else:
            lo = mid
    return best or rgb_hex(colorsys.hls_to_rgb(h, 0.0 if darker else 1.0, s))


def derive_palette(pal, text="FFFFFF"):
    h, l, s = colorsys.rgb_to_hls(*hex_rgb(pal["base"]))
    s = min(s, pal.get("max_saturation", 0.55))
    bg = rgb_hex(colorsys.hls_to_rgb(h, l, s))
    if contrast(bg, text) < pal.get("contrast", 7.0):
        bg = with_lightness(h, s, pal.get("contrast", 7.0), text, 0.0, l, True)
    soft = rgb_hex(colorsys.hls_to_rgb(h, 0.85, s * 0.4))
    if contrast(soft, bg) < 4.5:
        soft = with_lightness(h, s * 0.4, 4.5, bg, 0.85, 1.0, False)
    out = {"background": bg, "text": text, "muted": soft, "line": soft, "icon": soft, "box_line": soft,
           "highlight": soft}
    if pal.get("accent"):
        ah, al, as_ = colorsys.rgb_to_hls(*hex_rgb(pal["accent"]))
        acc = rgb_hex(colorsys.hls_to_rgb(ah, al, as_))
        if contrast(acc, bg) < 3.5:
            acc = with_lightness(ah, as_, 3.5, bg, al, 1.0, False)
        out["highlight"] = acc
    return out


def make_theme(extra):
    extra = copy.deepcopy(extra or {})
    pal = extra.pop("palette", None)
    t = deep_merge(DEFAULT_THEME, extra)
    if pal:
        derived = derive_palette(pal, extra.get("text", "FFFFFF"))
        for k, v in derived.items():
            if k not in extra:
                t[k] = v
    t["palette_info"] = pal or {}
    return t


class Story:
    def __init__(self, story, base_dir):
        self.story = story
        self.base_dir = base_dir
        self.t = make_theme(story.get("theme"))
        self.S = self.t["sizes"]
        self.slides = []
        self.header = None
        self.outline = None
        self.gid = 0
        self.auto = 0
        self.fx = {}
        self.sections = []
        self.summary = None
        self.pending_dive = None
        self.outline_index = None

    def next_gid(self, prefix):
        self.gid += 1
        return f"{prefix}{self.gid}"

    def emit(self, elements, notes="", kind="cont"):
        els = []
        for e in elements:
            if e is None:
                continue
            if isinstance(e, list):
                els.extend(x for x in e if x)
            else:
                els.append(e)
        self.slides.append({"elements": els, "notes": notes or "", "kind": kind})
        if self.pending_dive is not None and len(self.slides) > 1:
            self.fx.setdefault(len(self.slides) - 1, {})["dive"] = self.pending_dive
        self.pending_dive = None

    def dive_next(self, at):
        if self.pending_dive is None or (at and not self.pending_dive):
            self.pending_dive = at or ""

    def add_notes(self, text):
        if text and self.slides:
            sl = self.slides[-1]
            sl["notes"] = (sl["notes"] + " " + text).strip()

    def last(self):
        return copy.deepcopy(self.slides[-1]["elements"]) if self.slides else []

    def center_title(self, text, icon, id_, size=None, cy=None):
        return {"id": id_, "type": "title", "text": text, "icon": icon,
                "size": size or self.S["section"], "cx": W / 2, "cy": cy if cy is not None else H / 2}

    def header_el(self, h=None, style=None):
        h = h or self.header
        if not h:
            return None
        style = style or h.get("style") or self.t["header"]
        size = h.get("size") or self.S["header"]
        if style == "left":
            return {"id": h["id"], "type": "title", "text": h["text"], "icon": h.get("icon"),
                    "size": size, "x": 0.5, "cy": 0.8, "align": "left"}
        return {"id": h["id"], "type": "title", "text": h["text"], "icon": h.get("icon"),
                "size": size, "cx": W / 2, "cy": 0.8}

    def content_head(self, spec):
        if spec.get("title"):
            hid = "sub." + slug(spec["title"]) + "." + self.next_gid("h")
            h = {"id": hid, "text": spec["title"], "icon": spec.get("icon"),
                 "style": spec.get("header_style")}
            if spec.get("intro", True):
                self.emit([self.center_title(spec["title"], spec.get("icon"), hid, self.S["subsection"])],
                          spec.get("intro_notes", ""), "intro")
            return self.header_el(h)
        if spec.get("header", True) and self.header:
            return self.header_el()
        return None

    def run(self):
        for item in self.story.get("slides", []):
            kind = item.get("pattern", "free")
            fn = getattr(self, "p_" + kind.replace("-", "_"), None)
            if fn is None:
                raise SystemExit(f"Unknown pattern: {kind}")
            if item.get("dive"):
                self.dive_next(item.get("dive_at", ""))
            fn(item)
        self.fill_notes()
        return self.slides

    def fill_notes(self):
        n = len(self.slides)
        for i, sl in enumerate(self.slides):
            if not sl["notes"] and sl["kind"] == "intro":
                for j in range(i + 1, min(n, i + 4)):
                    if self.slides[j]["notes"]:
                        sl["notes"] = self.slides[j]["notes"]
                        break
        for i, sl in enumerate(self.slides):
            if not sl["notes"] and i > 0:
                sl["notes"] = self.slides[i - 1]["notes"]

    def p_cover(self, s):
        if s.get("intro") == "blank":
            self.emit([], s.get("intro_notes", ""), "intro")
        if s.get("image"):
            self.emit([{"id": "cover.image", "type": "image", "path": s["image"], "bleed": True}], s.get("image_notes", ""))
        els = []
        has_icon = bool(s.get("icon"))
        title_cy = H / 2 + (0.35 if has_icon else 0) - (0.35 if s.get("subtitle") else 0)
        if has_icon:
            els.append({"id": "cover.icon", "type": "icon", "name": s["icon"], "cx": W / 2,
                        "cy": title_cy - 1.45, "size": 1.1, "color": "highlight"})
        els.append({"id": "cover.title", "type": "text", "text": s["title"], "size": s.get("size", self.S["cover"]),
                    "cx": W / 2, "cy": title_cy, "w": W - 1.5, "align": "center"})
        n_lines = len(str(s["title"]).split("\n"))
        below = title_cy + n_lines * s.get("size", self.S["cover"]) * 0.62 / 72 + 0.45
        if s.get("subtitle"):
            els.append({"id": "cover.sub", "type": "text", "text": s["subtitle"], "size": self.S["label"],
                        "color": "muted", "cx": W / 2, "cy": below, "w": W - 2})
            below += 0.7
        if s.get("byline"):
            els.append({"id": "cover.byline", "type": "arrow_note", "text": s["byline"], "size": self.S["small"],
                        "cx": W / 2, "cy": below})
        self.emit(els, s.get("notes", ""))
        if s.get("dive", True):
            self.dive_next("cover.icon" if has_icon else "cover.title")

    def p_outline(self, s):
        title = s.get("title", "Outline")
        tid = "outline.title"
        self.emit([self.center_title(title, s.get("icon"), tid, self.S["section"])], s.get("intro_notes", ""), "intro")
        if s.get("style", "zoom") == "zoom":
            return self.summary_zoom(s, title, tid)
        items = s["items"]
        n = len(items)
        rows = 1 if n <= 4 else 2
        per = [n] if rows == 1 else [n // 2, n - n // 2]
        cw, ch, gap = (2.7, 1.5, 0.3)
        widest = max(per)
        if widest * cw + (widest - 1) * gap > W - 1.0:
            cw = (W - 1.0 - (widest - 1) * gap) / widest
        cards = []
        y = 2.35 if rows == 1 else 2.0
        idx = 0
        for r, cnt in enumerate(per):
            total = cnt * cw + (cnt - 1) * gap
            x = (W - total) / 2
            for k in range(cnt):
                it = items[idx]
                it = it if isinstance(it, dict) else {"text": it}
                cid = "sec." + slug(it["text"])
                cx0 = x + k * (cw + gap)
                cards.append({"id": cid + ".frame", "type": "rect", "x": cx0, "y": y, "w": cw, "h": ch,
                              "line": "box_line", "line_width": 0.75})
                cards.append({"id": cid, "type": "title", "text": it["text"], "icon": it.get("icon"),
                              "size": s.get("card_size", self.S["box"] - 2), "min_size": 11, "max_w": cw - 0.3,
                              "cx": cx0 + cw / 2, "cy": y + ch / 2})
                idx += 1
            y += ch + gap
        head = {"id": tid, "type": "title", "text": title, "icon": s.get("icon"), "size": self.S["subsection"],
                "cx": W / 2, "cy": 1.0}
        self.outline = [head] + cards
        self.emit([head] + cards, s.get("notes", ""))
        self.outline_index = len(self.slides) - 1

    def summary_zoom(self, s, title, tid):
        items = [i if isinstance(i, dict) else {"text": i} for i in s["items"]]
        n = len(items)
        rows = 1 if n <= 3 else 2
        counts = [n] if rows == 1 else [n // 2, n - n // 2]
        per = max(counts)
        gap = 0.3
        tw = min(3.45, (W - 1.0 - (per - 1) * gap) / per)
        th = tw * H / W
        top, bottom = 2.0, H - 0.5
        if rows * th + (rows - 1) * gap > bottom - top:
            th = (bottom - top - (rows - 1) * gap) / rows
            tw = th * W / H
        y0 = top + (bottom - top - (rows * th + (rows - 1) * gap)) / 2
        objs = []
        for k, it in enumerate(items):
            r = 0 if rows == 1 or k < counts[0] else 1
            c = k if r == 0 else k - counts[0]
            cnt = counts[r]
            x0 = (W - (cnt * tw + (cnt - 1) * gap)) / 2
            objs.append({"section": "sec." + slug(it["text"]), "text": it["text"],
                         "x": x0 + c * (tw + gap), "y": y0 + r * (th + gap), "w": tw, "h": th})
        fx0 = min(o["x"] for o in objs)
        fy0 = min(o["y"] for o in objs)
        zoom = {"id": "outline.zoom", "type": "summary_zoom", "objs": objs, "x": fx0, "y": fy0,
                "w": max(o["x"] + o["w"] for o in objs) - fx0, "h": max(o["y"] + o["h"] for o in objs) - fy0,
                "exit": "fade"}
        head = {"id": tid, "type": "title", "text": title, "icon": s.get("icon"), "size": self.S["subsection"],
                "cx": W / 2, "cy": 1.0}
        self.emit([head, zoom], s.get("notes", ""), "summary")
        self.summary = {"slide": len(self.slides) - 1, "objs": objs}
        self.outline = None
        self.outline_index = None

    def start_section(self, sid, title):
        if self.summary is not None:
            self.sections.append({"id": sid, "title": title, "start": len(self.slides)})

    def p_section(self, s):
        sid = "sec." + slug(s["title"])
        prev = None
        if self.summary and self.header:
            self.add_notes(s.get("outro_notes", ""))
        elif self.header and self.t["section_outro"] and s.get("outro", True):
            prev = self.header
            self.emit([self.center_title(prev["text"], prev.get("icon"), prev["id"])], s.get("outro_notes", ""))
        if s.get("via_outline") and self.outline:
            if prev and any(e.get("id") == prev["id"] for e in self.outline):
                self.fx[len(self.slides)] = {"zoom": prev["id"] + ".text"}
            self.emit(copy.deepcopy(self.outline), s.get("outline_notes", ""))
            self.outline_index = len(self.slides) - 1
        if self.outline_index is not None and self.outline_index == len(self.slides) - 1 and                 any(e.get("id") == sid for e in self.outline or []):
            self.fx[len(self.slides)] = {"zoom": sid + ".text"}
        self.start_section(sid, s["title"])
        els = [self.center_title(s["title"], s.get("icon"), sid)]
        if s.get("presenter"):
            els.append({"id": sid + ".presenter", "type": "arrow_note", "text": s["presenter"],
                        "size": self.S["small"], "cx": W / 2, "cy": H / 2 + 1.0})
        self.emit(els, s.get("notes", ""))
        self.header = {"id": sid, "text": s["title"], "icon": s.get("icon"), "style": s.get("header_style")}

    def p_collect(self, s):
        head = self.content_head(s)
        g = self.next_gid("c")
        items = s["items"]
        n = len(items)
        slot = min(2.5, (W - 2.2) / n)
        left = (W - slot * n) / 2
        top = s.get("top", 3.65)
        icon_size = min(1.25, slot * 0.55)
        row_cy = top + (H - top) / 2 - (0.25 if s.get("show_labels") else 0)
        row = {"enter": "bottom", "exit": "bottom", "group": g + ".row"}
        side = {"enter": "left", "exit": "right", "group": g + ".big"}

        def slot_elements(count):
            out = []
            for k in range(count + 1):
                x = left + k * slot
                out.append(dict(row, id=f"{g}.line{k}", type="line", x1=x, y1=top, x2=x, y2=H, bleed=True))
            for k in range(count):
                it = items[k]
                cx = left + (k + 0.5) * slot
                if it.get("image"):
                    out.append(dict(row, id=f"{g}.{k}.vis", type="image", path=it["image"], cx=cx, cy=row_cy,
                                    w=slot * 0.8, h=icon_size, fit="contain"))
                else:
                    out.append(dict(row, id=f"{g}.{k}.vis", type="icon", name=it["icon"], cx=cx, cy=row_cy,
                                    size=icon_size, color=it.get("color")))
                if s.get("show_labels"):
                    out.append(dict(row, id=f"{g}.{k}.short", type="text", text=it.get("short", it["label"]),
                                    size=self.S["caption"] + 2, cx=cx, cy=row_cy + icon_size / 2 + 0.4,
                                    w=slot - 0.15))
            return out

        for k, it in enumerate(items):
            notes = it.get("notes", "")
            big = []
            if it.get("image"):
                big.append(dict(side, id=f"{g}.{k}.vis", type="image", path=it["image"], cx=W / 2, cy=3.6,
                                w=4.5, h=2.6, fit="contain"))
            else:
                big.append(dict(side, id=f"{g}.{k}.vis", type="icon", name=it["icon"], cx=W / 2, cy=3.55,
                                size=1.7, color=it.get("color")))
            big.append(dict(side, id=f"{g}.{k}.label", type="text", text=it["label"], size=self.S["label"],
                            cx=W / 2, cy=5.25, w=W - 2.5))
            if it.get("note"):
                big.append(dict(side, id=f"{g}.{k}.note", type="arrow_note", text=it["note"], size=self.S["small"],
                                cx=W / 2, cy=6.1))
            self.emit([head] + big, notes)
            self.emit([head] + slot_elements(k + 1), it.get("row_notes", ""))

    def p_timeline(self, s):
        head = self.content_head(s)
        g = self.next_gid("t")
        axis_y = s.get("axis_y", 4.15)
        axis = {"id": f"{g}.axis", "type": "line", "x1": 0, "y1": axis_y, "x2": W - 1.3, "y2": axis_y,
                "width": 4, "arrow": "end", "bleed": True, "enter": "left", "exit": "right", "group": g}
        per_row = s.get("per_row", 5)
        items = s["items"]
        rows = [items[i:i + per_row] for i in range(0, len(items), per_row)]
        up = {"enter": "top", "exit": "right", "alt": ["scale"], "scale_at": "bottom", "group": g}
        down = {"enter": "bottom", "exit": "right", "alt": ["scale"], "scale_at": "top", "group": g}
        for r, row in enumerate(rows):
            self.emit([head, axis], s.get("notes", "") if r == 0 else s.get("row_notes", ""))
            x_start, x_end = 1.3, W - 2.0
            step = (x_end - x_start) / len(row)
            acc = []
            for j, it in enumerate(row):
                x = x_start + step * (j + 0.5)
                above = (j % 2 == 0) != bool(s.get("start_below"))
                k = f"{g}.{r}.{j}"
                paras = []
                if it.get("date"):
                    paras.append({"text": it["date"], "size": self.S["body"] + 2})
                if it.get("text"):
                    paras.append({"text": it["text"], "size": self.S["box"]})
                tw = min(2.4, step * 2 - 0.3)
                if above:
                    acc.append({"id": k + ".tick", "type": "line", "x1": x, "y1": axis_y - 0.75, "x2": x,
                                "y2": axis_y, "enter": "grow", "grow_to": "end", "exit": "right", "group": g})
                    acc.append(dict(up, id=k + ".text", type="text", paras=paras, x=x - tw / 2,
                                    y=axis_y - 0.85 - 1.7, w=tw, h=1.7, anchor="bottom"))
                    if it.get("icon"):
                        acc.append(dict(down, id=k + ".icon", type="icon", name=it["icon"], cx=x,
                                        cy=axis_y + 0.75, size=0.7))
                else:
                    acc.append({"id": k + ".tick", "type": "line", "x1": x, "y1": axis_y, "x2": x,
                                "y2": axis_y + 0.75, "enter": "grow", "grow_to": "start", "exit": "right", "group": g})
                    acc.append(dict(down, id=k + ".text", type="text", paras=paras, x=x - tw / 2,
                                    y=axis_y + 0.85, w=tw, h=1.7, anchor="top"))
                    if it.get("icon"):
                        acc.append(dict(up, id=k + ".icon", type="icon", name=it["icon"], cx=x,
                                        cy=axis_y - 0.75, size=0.7))
                self.emit([head, axis] + acc, it.get("notes", ""))

    def p_compare(self, s):
        g = self.next_gid("v")
        rows = []
        for r in s["rows"]:
            if isinstance(r, dict):
                rows.append((r.get("left", ""), r.get("right", ""), r.get("left_notes", r.get("notes", "")),
                             r.get("right_notes", "")))
            else:
                rows.append((r[0], r[1], "", ""))
        n = len(rows)
        mid = W / 2
        rh = min(1.0, (H - 1.45) / n)
        top = 1.3
        base = [
            {"id": f"{g}.lh", "type": "text", "text": s["left"], "size": self.S["label"], "cx": mid / 2, "cy": 0.68,
             "w": mid - 0.6, "enter": "top", "exit": "top", "group": g + ".head"},
            {"id": f"{g}.rh", "type": "text", "text": s["right"], "size": self.S["label"], "cx": mid + mid / 2,
             "cy": 0.68, "w": mid - 0.6, "enter": "top", "exit": "top", "group": g + ".head"},
            {"id": f"{g}.div", "type": "line", "x1": mid, "y1": 0, "x2": mid, "y2": H, "width": 4.5, "bleed": True,
             "enter": "top", "exit": "bottom"},
        ]
        for k in range(n + 1):
            y = top + k * rh
            d = "left" if k % 2 == 0 else "right"
            base.append({"id": f"{g}.hl{k}", "type": "line", "x1": 0, "y1": y, "x2": W, "y2": y, "width": 2.25,
                         "bleed": True, "enter": d, "exit": d})
        self.emit(base, s.get("notes", ""))
        cells = []
        order = []
        for k, (l, r, ln, rn) in enumerate(rows):
            order.append((k, 0, l, ln))
            order.append((k, 1, r, rn))
        if s.get("order") == "columns":
            order = sorted(order, key=lambda o: (o[1], o[0]))
        for k, side, text, cn in order:
            if not text:
                continue
            cx = mid / 2 if side == 0 else mid + mid / 2
            d = "left" if side == 0 else "right"
            cells.append({"id": f"{g}.c{k}.{side}", "type": "text", "text": text, "size": self.S["body"],
                          "cx": cx, "cy": top + (k + 0.5) * rh, "w": mid - 0.8, "enter": d, "exit": d})
            self.emit(base + cells, cn)

    def p_boxes(self, s):
        head = self.content_head(s)
        g = self.next_gid("b")
        items = [i if isinstance(i, dict) else {"text": i} for i in s["items"]]
        cols = s.get("cols", 3)
        gap = 0.25
        bw = s.get("box_w", 3.3)
        nrows = math.ceil(len(items) / cols)
        top = 1.65
        bh = min(1.4, (H - top - 0.4 - (nrows - 1) * gap) / nrows)
        x0 = 0.5 if s.get("image") else (W - (cols * bw + (cols - 1) * gap)) / 2
        boxes = []
        for k, it in enumerate(items):
            r, c = divmod(k, cols)
            boxes.append({"id": f"{g}.{k}", "type": "box", "x": x0 + c * (bw + gap), "y": top + r * (bh + gap),
                          "w": bw, "h": bh, "text": it["text"], "icon": it.get("icon"), "size": self.S["small"]})
            self.emit([head] + boxes, it.get("notes", "") or (s.get("notes", "") if k == 0 else ""))
        if s.get("image"):
            gx = x0 + cols * (bw + gap)
            img = {"id": f"{g}.img", "type": "image", "path": s["image"], "x": gx + 0.2, "y": top,
                   "w": W - gx - 0.7, "h": H - top - 0.5, "fit": "contain", "enter": "right", "exit": "right"}
            self.emit([head] + boxes + [img], s.get("image_notes", ""))
            if s.get("image_focus"):
                big = dict(img, x=1.0, y=1.5, w=W - 2.0, h=H - 2.0)
                self.emit([head, big], s.get("image_notes", ""))

    def p_statement(self, s):
        head = self.content_head(s) if s.get("title") else None
        g = self.next_gid("s")
        anchor = s.get("anchor")
        anc_big, anc_small = [], []
        if anchor:
            if anchor.get("image"):
                anc_big.append({"id": f"{g}.anc", "type": "image", "path": anchor["image"], "cx": W / 2,
                                "cy": H / 2 - 0.4, "w": 4.0, "h": 2.6, "fit": "contain"})
                anc_small.append({"id": f"{g}.anc", "type": "image", "path": anchor["image"], "x": 0.5, "y": 0.4,
                                  "w": 1.9, "h": 1.15, "fit": "contain"})
            else:
                anc_big.append({"id": f"{g}.anc", "type": "icon", "name": anchor["icon"], "cx": W / 2,
                                "cy": H / 2 - 0.4, "size": 1.8})
                anc_small.append({"id": f"{g}.anc", "type": "icon", "name": anchor["icon"], "x": 0.6, "y": 0.4,
                                  "size": 1.0})
            if anchor.get("label"):
                anc_big.append({"id": f"{g}.al", "type": "arrow_note", "text": anchor["label"],
                                "size": self.S["label"], "cx": W / 2, "cy": H / 2 + 1.35})
                anc_small.append({"id": f"{g}.al", "type": "arrow_note", "text": anchor["label"],
                                  "size": self.S["small"], "x": 0.5, "cy": 1.95})
            self.emit([head] + anc_big, s.get("notes", ""))
            self.emit([head] + anc_small, s.get("anchor_notes", ""))
        for k, it in enumerate(s["items"]):
            flow = {"enter": "bottom", "exit": "top", "group": f"{g}.it{k}"}
            it = it if isinstance(it, dict) else {"text": it}
            txt = dict(flow, id=f"{g}.txt{k}", type="text", text=it["text"], size=self.S["statement"],
                       cx=W / 2, cy=H / 2, w=W - 3.0)
            vis = []
            if it.get("icon"):
                vis.append(dict(flow, id=f"{g}.vis{k}", type="icon", name=it["icon"], cx=W / 2, cy=H / 2 - 1.5,
                                size=1.2))
            self.emit([head] + anc_small + vis + [txt], it.get("notes", ""))
            if it.get("note"):
                note = dict(flow, id=f"{g}.note{k}", type="arrow_note", text=it["note"], size=self.S["body"],
                            cx=W / 2, cy=H / 2 + 1.15)
                self.emit([head] + anc_small + vis + [txt, note], it.get("note_notes", ""))

    def p_image(self, s):
        head = self.content_head(s)
        g = self.next_gid("i")
        img_id = f"{g}.img"
        if s.get("mode", "zoom") == "zoom":
            els = [head]
            if s.get("caption"):
                els.append({"id": f"{g}.cap", "type": "text", "text": s["caption"], "size": self.S["statement"],
                            "cx": W / 2, "cy": H / 2, "w": W - 3})
            els.append({"id": img_id, "type": "image", "path": s["path"], "x": 0.4, "y": H - 1.85, "w": 2.6,
                        "h": 1.5, "fit": "cover"})
            self.emit(els, s.get("notes", ""))
            self.emit([{"id": img_id, "type": "image", "path": s["path"], "bleed": True}], s.get("notes", ""))
        else:
            els = [head, {"id": img_id, "type": "image", "path": s["path"], "x": 1.0, "y": 1.6, "w": W - 2.0,
                          "h": H - 2.1, "fit": "contain"}]
            self.emit(els, s.get("notes", ""))

    def p_sources(self, s):
        title = s.get("title", "Sources")
        sid = "src." + slug(title)
        if self.summary:
            self.add_notes(s.get("before_notes", ""))
            if s.get("dive", True):
                self.dive_next((self.header["id"] + ".text") if self.header else "")
        elif self.header and self.t["section_outro"] and s.get("outro", True):
            prev = self.header
            self.emit([self.center_title(prev["text"], prev.get("icon"), prev["id"])], s.get("before_notes", ""))
        self.emit([self.center_title(title, s.get("icon"), sid)], s.get("notes", ""))
        h = {"id": sid, "text": title, "icon": s.get("icon"), "style": "left"}
        head = self.header_el(h)
        lines = []
        groups = list(s.get("groups", []))
        if s.get("image_credits", True):
            known = " ".join(str(e) for g in groups for e in g.get("entries", []))
            extra = [c for c in self.image_credits() if c not in known]
            if extra:
                ihead = s.get("images_heading") or ("Bilder:" if title.lower().startswith("quell") else "Images:")
                match = next((g for g in groups if g.get("heading", "").strip().lower() == ihead.lower()), None)
                if match:
                    match = dict(match, entries=[e for e in match.get("entries", []) if "…" not in str(e)] + extra)
                    groups = [match if g.get("heading", "").strip().lower() == ihead.lower() else g for g in groups]
                else:
                    groups.append({"heading": ihead, "entries": extra})
        for grp in groups:
            lines.append(("h", grp.get("heading", "")))
            for e in grp.get("entries", []):
                lines.append(("e", e))
        per_page = s.get("per_page", 24)
        pages = [lines[i:i + per_page] for i in range(0, len(lines), per_page)] or [[]]
        for p, chunk in enumerate(pages):
            paras = []
            for kind, text in chunk:
                if kind == "h":
                    paras.append({"text": text, "size": self.S["small"], "space_before": 6})
                else:
                    paras.append({"text": text, "size": self.S["source"], "color": "muted"})
            body = {"id": f"{sid}.body{p}", "type": "text", "paras": paras, "x": 0.5, "y": 1.5, "w": W - 1.0,
                    "h": H - 1.9, "anchor": "top", "align": "left", "source": True, "enter": "left", "exit": "right"}
            self.emit([head, body], s.get("page_notes", ""))
        self.emit([self.center_title(title, s.get("icon"), sid)], s.get("outro_notes", ""))
        self.header = None

    def image_credits(self):
        paths = []

        def walk(v):
            if isinstance(v, dict):
                for k, x in v.items():
                    if k in ("image", "path") and isinstance(x, str) and os.path.splitext(x)[1].lower() in (
                            ".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp"):
                        paths.append(x)
                    else:
                        walk(x)
            elif isinstance(v, list):
                for x in v:
                    walk(x)
        walk(self.story.get("slides", []))
        out, cache = [], {}
        for p in paths:
            full = p if os.path.isabs(p) else os.path.join(self.base_dir, p)
            cfile = os.path.join(os.path.dirname(full), "credits.json")
            if cfile not in cache:
                try:
                    with open(cfile, encoding="utf8") as f:
                        cache[cfile] = json.load(f)
                except (OSError, ValueError):
                    cache[cfile] = {}
            c = cache[cfile].get(os.path.basename(full), {}).get("credit")
            if c and c not in out:
                out.append(c)
        return out

    def p_end(self, s):
        if self.summary:
            self.add_notes(s.get("before_notes", ""))
        if s.get("dive", True) and self.slides:
            last = [e for e in self.slides[-1]["elements"] if e.get("type") == "title"]
            self.dive_next((last[0]["id"] + ".text") if last else "")
        els = []
        if s.get("text"):
            els.append(self.center_title(s["text"], s.get("icon"), "end.title", s.get("size", self.S["section"])))
        if s.get("subtitle"):
            els.append({"id": "end.sub", "type": "text", "text": s["subtitle"], "size": self.S["label"],
                        "color": "muted", "cx": W / 2, "cy": H / 2 + 1.1, "w": W - 2})
        self.emit(els, s.get("notes", ""))

    def resolve_header_refs(self, els):
        out = []
        for e in els:
            if e.get("type") == "header":
                he = self.header_el(style=e.get("style"))
                if he:
                    out.append(he)
            else:
                out.append(e)
        return out

    def p_free(self, s):
        els = [] if s.get("clear") else self.last()
        if s.get("keep"):
            keep = s["keep"]
            els = [e for e in els if any(e.get("id", "") == k or e.get("id", "").startswith(k + ".") for k in keep)]
        for rid in s.get("remove", []):
            els = [e for e in els if not (e.get("id", "") == rid or e.get("id", "").startswith(rid + "."))]
        for sid, props in (s.get("set") or {}).items():
            for e in els:
                if e.get("id") == sid:
                    e.update(props)
        for a in self.resolve_header_refs(s.get("add", [])):
            a = dict(a)
            if "id" not in a:
                self.auto += 1
                a["id"] = f"auto{self.auto}"
            els = [e for e in els if e.get("id") != a["id"]]
            els.append(a)
        self.emit(els, s.get("notes", ""))

    def p_slide(self, s):
        els = self.resolve_header_refs(s.get("elements", []))
        for a in els:
            if "id" not in a:
                self.auto += 1
                a["id"] = f"auto{self.auto}"
        self.emit(els, s.get("notes", ""))

    def p_section_header(self, s):
        self.header = {"id": s.get("id", "sec." + slug(s["title"])), "text": s["title"], "icon": s.get("icon"),
                       "style": s.get("header_style")}


def box_from_center(e, w, h):
    if "cx" in e:
        e["x"] = e["cx"] - w / 2
    if "cy" in e:
        e["y"] = e["cy"] - h / 2
    e.setdefault("x", 0)
    e.setdefault("y", 0)
    e["w"], e["h"] = w, h
    return e


def expand(e, theme):
    t = e.get("type")
    S = theme["sizes"]
    if t == "title":
        size = e.get("size", S["header"])
        max_w = e.get("max_w", W - 1.0)
        icon = e.get("icon")
        isz = size / 72 * 1.05
        gap = size / 72 * 0.28
        avail = max_w - (isz + gap if icon else 0)
        size = fit_size(e["text"], size, avail, e.get("min_size", 24))
        isz = size / 72 * 1.05
        gap = size / 72 * 0.28
        tw = text_width(e["text"], size) + 0.08
        th = text_height(e["text"], size, 1.15)
        total = tw + (isz + gap if icon else 0)
        if e.get("align") == "left":
            left = e.get("x", 0.5)
        else:
            left = e.get("cx", W / 2) - total / 2
        cy = e.get("cy", H / 2)
        out = []
        if icon:
            out.append({"id": e["id"] + ".icon", "type": "icon", "name": icon, "x": left, "y": cy - isz / 2,
                        "w": isz, "h": isz, "color": e.get("icon_color") or "highlight"})
            left += isz + gap
        out.append({"id": e["id"] + ".text", "type": "text", "text": e["text"], "size": size, "x": left,
                    "y": cy - th / 2, "w": tw, "h": th, "align": "left" if not "\n" in e["text"] else "center",
                    "wrap": False, "color": e.get("color")})
        return out
    if t == "box":
        out = [{"id": e["id"] + ".frame", "type": "rect", "x": e["x"], "y": e["y"], "w": e["w"], "h": e["h"],
                "fill": e.get("fill"), "line": e.get("line", "box_line"), "line_width": e.get("line_width", 0.75)}]
        size = e.get("size", S["box"])
        inner = e["w"] - 0.3
        if e.get("icon"):
            isz = min(0.42, e["h"] * 0.3)
            n = wrapped_lines(e["text"], size, inner)
            th = n * size * 1.2 / 72
            block = isz + 0.12 + th
            y0 = e["y"] + (e["h"] - block) / 2
            out.append({"id": e["id"] + ".icon", "type": "icon", "name": e["icon"], "x": e["x"] + e["w"] / 2 - isz / 2,
                        "y": y0, "w": isz, "h": isz})
            out.append({"id": e["id"] + ".text", "type": "text", "text": e["text"], "size": size,
                        "x": e["x"] + 0.15, "y": y0 + isz + 0.12, "w": inner, "h": th, "anchor": "top"})
        else:
            out.append({"id": e["id"] + ".text", "type": "text", "text": e["text"], "size": size,
                        "x": e["x"] + 0.15, "y": e["y"] + 0.08, "w": inner, "h": e["h"] - 0.16})
        return out
    if t == "arrow_note":
        size = e.get("size", S["small"])
        tw = text_width(e["text"], size) + 0.08
        th = text_height(e["text"], size)
        aw = max(0.45, size / 72 * 1.6)
        gap = 0.15
        total = aw + gap + tw
        left = e["x"] if "x" in e else e.get("cx", W / 2) - total / 2
        cy = e.get("cy", H / 2)
        return [
            {"id": e["id"] + ".arrow", "type": "line", "x1": left, "y1": cy, "x2": left + aw, "y2": cy,
             "width": max(1.5, size / 9), "arrow": "end", "color": e.get("color", "text")},
            {"id": e["id"] + ".text", "type": "text", "text": e["text"], "size": size, "x": left + aw + gap,
             "y": cy - th / 2, "w": tw, "h": th, "align": "left", "wrap": False, "color": e.get("color")},
        ]
    if t == "text":
        e = dict(e)
        if "paras" in e:
            size0 = max(p.get("size", S["body"]) for p in e["paras"])
        else:
            size0 = e.get("size", S["body"])
        if "w" not in e:
            if "paras" in e:
                e["w"] = max(text_width(p["text"], p.get("size", size0)) for p in e["paras"]) + 0.1
            else:
                e["w"] = text_width(e["text"], size0) + 0.1
            e.setdefault("wrap", False)
        if "h" not in e:
            if "paras" in e:
                e["h"] = sum(wrapped_lines(p["text"], p.get("size", size0), e["w"]) * p.get("size", size0) * 1.2 / 72
                             for p in e["paras"]) + 0.1
            else:
                e["h"] = wrapped_lines(e["text"], size0, e["w"]) * size0 * 1.2 / 72 + 0.1
        return [box_from_center(e, e["w"], e["h"])]
    if t == "icon":
        e = dict(e)
        sz = e.get("size", e.get("w", 1.0))
        return [box_from_center(e, e.get("w", sz), e.get("h", sz))]
    if t == "image":
        e = dict(e)
        if e.get("bleed"):
            e.update({"x": 0, "y": 0, "w": W, "h": H, "fit": "cover"})
            return [e]
        w = e.get("w", 4.0)
        h = e.get("h", 3.0)
        return [box_from_center(e, w, h)]
    if t in ("rect", "brace"):
        e = dict(e)
        return [box_from_center(e, e.get("w", 1.0), e.get("h", 1.0))]
    return [dict(e)]


def expand_all(elements, theme):
    out = []
    for e in elements:
        for p in expand(e, theme):
            for k in HINTS:
                if k in e and k not in p:
                    p[k] = e[k]
            p.setdefault("group", e.get("group", e.get("id")))
            if p.get("type") in ("title", "box", "arrow_note"):
                out.extend(expand_all([p], theme))
            else:
                out.append(p)
    return out


HINTS = ("enter", "exit", "grow_to", "alt", "scale_at", "group")
PARK_GAP = 0.3


def bbox(e):
    if e["type"] == "line":
        return min(e["x1"], e["x2"]), min(e["y1"], e["y2"]), max(e["x1"], e["x2"]), max(e["y1"], e["y2"])
    return e["x"], e["y"], e["x"] + e["w"], e["y"] + e["h"]


def on_slide(e, tol=0.02):
    x0, y0, x1, y1 = bbox(e)
    return x1 > tol and x0 < W - tol and y1 > tol and y0 < H - tol


def shifted(e, dx, dy):
    p = copy.deepcopy(e)
    if p["type"] == "line":
        p["x1"] += dx
        p["x2"] += dx
        p["y1"] += dy
        p["y2"] += dy
    else:
        p["x"] += dx
        p["y"] += dy
    p["parked"] = True
    return p


def park(e, how):
    if how == "fade":
        return None
    if how == "grow" and e["type"] == "line":
        p = copy.deepcopy(e)
        if e.get("grow_to", "start") == "end":
            p["x1"], p["y1"] = p["x2"], p["y2"]
        else:
            p["x2"], p["y2"] = p["x1"], p["y1"]
        p["parked"] = True
        return p
    x0, y0, x1, y1 = bbox(e)
    if how == "left":
        return shifted(e, -x1 - PARK_GAP, 0)
    if how == "right":
        return shifted(e, W + PARK_GAP - x0, 0)
    if how == "top":
        return shifted(e, 0, -y1 - PARK_GAP)
    return shifted(e, 0, H + PARK_GAP - y0)


def zoom_map(a, b):
    s = b["h"] / a["h"] if a["h"] else 1.0
    return s, (a["x"] + a["w"] / 2, a["y"] + a["h"] / 2), (b["x"] + b["w"] / 2, b["y"] + b["h"] / 2)


def zoomed(e, T, theme):
    s, (ax, ay), (bx, by) = T

    def f(x, y):
        return bx + (x - ax) * s, by + (y - ay) * s

    p = copy.deepcopy(e)
    if p["type"] == "line":
        p["x1"], p["y1"] = f(p["x1"], p["y1"])
        p["x2"], p["y2"] = f(p["x2"], p["y2"])
        p["width"] = min(max(p.get("width", 6.25) * s, 0.25), 400)
    else:
        p["x"], p["y"] = f(p["x"], p["y"])
        p["w"] *= s
        p["h"] *= s
        if p["type"] == "text":
            base = p.get("size", theme["sizes"]["body"])
            p["size"] = min(max(base * s, 1), 3000)
            if p.get("paras"):
                p["paras"] = [dict(q, size=min(max(q.get("size", base) * s, 1), 3000)) for q in p["paras"]]
        if p["type"] == "rect" and p.get("line_width"):
            p["line_width"] = min(max(p["line_width"] * s, 0.25), 400)
    p["parked"] = True
    if on_slide(p):
        if p["type"] == "rect":
            cx, cy = p["x"] + p["w"] / 2, p["y"] + p["h"] / 2
            k = max((2 * max(cx, W - cx) + 1.0) / p["w"], (2 * max(cy, H - cy) + 1.0) / p["h"], 1.0)
            p["w"] *= k
            p["h"] *= k
            p["x"], p["y"] = cx - p["w"] / 2, cy - p["h"] / 2
        else:
            return park(e, "top" if (e.get("y", e.get("y1", 0)) < H / 2) else "bottom")
    return p


def wrap(text, size, width):
    out = []
    for raw in str(text).split("\n"):
        cur = ""
        for w in raw.split(" "):
            trial = (cur + " " + w).strip()
            if line_width(trial, size) > width and cur:
                out.append(cur)
                cur = w
            else:
                cur = trial
        out.append(cur)
    return out


def ink(e):
    x0, y0, x1, y1 = bbox(e)
    if e["type"] == "line":
        pad = max(e.get("width", 6.25) / 144, 0.03)
        return x0 - pad, y0 - pad, x1 + pad, y1 + pad
    if e["type"] != "text":
        return x0, y0, x1, y1
    base = e.get("size", 18)
    paras = e.get("paras") or [{"text": e.get("text", ""), "size": base}]
    width = x1 - x0
    rows = []
    for q in paras:
        size = q.get("size", base)
        lines = str(q["text"]).split("\n") if e.get("wrap") is False else wrap(q["text"], size, width)
        rows += [(line_width(l, size), size * 1.2 / 72) for l in lines]
    tw = min(max(r[0] for r in rows), width)
    th = min(sum(r[1] for r in rows), y1 - y0)
    al = e.get("align", "center")
    if al == "left":
        x1 = x0 + tw
    elif al == "right":
        x0 = x1 - tw
    else:
        c = (x0 + x1) / 2
        x0, x1 = c - tw / 2, c + tw / 2
    an = e.get("anchor", "middle")
    if an == "top":
        y1 = y0 + th
    elif an == "bottom":
        y0 = y1 - th
    else:
        c = (y0 + y1) / 2
        y0, y1 = c - th / 2, c + th / 2
    return x0, y0, x1, y1


def scaled_point(e, bg=None):
    p = copy.deepcopy(e)
    x0, y0, x1, y1 = ink(e)
    at = e.get("scale_at", "center")
    px = (x0 + x1) / 2
    py = y1 if at == "bottom" else y0 if at == "top" else (y0 + y1) / 2
    w = h = 0.02
    p["x"], p["y"], p["w"], p["h"] = px - w / 2, py - h / 2, w, h
    p["wrap"] = False
    if p["type"] == "text":
        p["size"] = 1
        if bg:
            p["color"] = bg
        if p.get("paras"):
            p["paras"] = [dict(q, size=1, **({"color": bg} if bg else {})) for q in p["paras"]]
    p["parked"] = True
    return p


SIDES = ("top", "bottom", "left", "right")
DRIFT = W / 6
DRIFTS = tuple(x + y * n for n in (1, 2, 3) for y in "><" for x in ("top", "bottom"))


def side_of(d):
    return d.rstrip("<>")
VISIBLE = ("text", "icon", "image", "line")


def off_shift(boxes, how):
    if how == "left":
        return -max(b[2] for b in boxes) - PARK_GAP, 0.0
    if how == "right":
        return W + PARK_GAP - min(b[0] for b in boxes), 0.0
    if how == "top":
        return 0.0, -max(b[3] for b in boxes) - PARK_GAP
    return 0.0, H + PARK_GAP - min(b[1] for b in boxes)


def moved(b, d):
    return b[0] + d[0], b[1] + d[1], b[2] + d[0], b[3] + d[1]


def lerp_box(a, b, t):
    return tuple(p + (q - p) * t for p, q in zip(a, b))


def overlap(a, b, m=0.02):
    x0, y0 = max(a[0], b[0]), max(a[1], b[1])
    x1, y1 = min(a[2], b[2]), min(a[3], b[3])
    if x1 - x0 <= m or y1 - y0 <= m:
        return False
    return x1 > 0 and x0 < W and y1 > 0 and y0 < H


STEPS = [t / 48 for t in range(49)]


def crossing(pa, pb):
    if overlap(pa[0], pb[0]) and overlap(pa[1], pb[1]):
        return False
    return any(overlap(lerp_box(pa[0], pa[1], t), lerp_box(pb[0], pb[1], t)) for t in STEPS)


class Transition:
    def __init__(self, A, B, bg=None):
        self.A, self.B, self.bg = A, B, bg
        self.moving = [k for k in A if k in B]
        self.exits = [k for k in A if k not in B and not A[k].get("parked")]
        self.enters = [k for k in B if k not in A]
        self.vis = set()
        for k in list(A) + list(B):
            e = A.get(k) or B.get(k)
            if e["type"] in VISIBLE and not (e.get("bleed") and e["type"] == "image"):
                self.vis.add(k)
        self.fixed = {k: (ink(A[k]), ink(B[k])) for k in self.moving if k in self.vis}
        self.group = {k: (A.get(k) or B.get(k)).get("group", k) for k in list(A) + list(B)}
        self.pref = {k: A[k].get("exit", "top") for k in self.exits}
        self.pref.update({k: B[k].get("enter", "bottom") for k in self.enters})

    def options(self, k):
        e = self.A.get(k) if k in self.exits else self.B[k]
        p = self.pref[k]
        if p in ("fade", "grow"):
            return [p]
        drift = [d for d in DRIFTS if side_of(d) == p]
        alt = [a for a in e.get("alt", []) if a != p]
        rest = [s for s in SIDES if s != p and s not in alt]
        return [p] + drift + alt + rest + (["scale"] if "scale" not in alt else [])

    def deviation(self, k, d):
        if d == self.pref[k]:
            return 0
        if side_of(d) == self.pref[k]:
            return 0.2 + 0.1 * (len(d) - len(self.pref[k]))
        e = self.A.get(k) if k in self.exits else self.B[k]
        return 0.35 if d in e.get("alt", []) else 1

    def shifts(self, dirs):
        groups = {}
        for k in self.exits:
            groups.setdefault(("x", dirs[k]), []).append(k)
        for k in self.enters:
            groups.setdefault(("e", dirs[k]), []).append(k)
        out = {}
        for (ph, d), ks in groups.items():
            if side_of(d) in SIDES:
                src = self.A if ph == "x" else self.B
                v = off_shift([bbox(src[k]) for k in ks], side_of(d))
                n = len(d) - len(side_of(d))
                if d.endswith(">"):
                    v = (v[0] + DRIFT * n, v[1])
                elif d.endswith("<"):
                    v = (v[0] - DRIFT * n, v[1])
                for k in ks:
                    out[k] = v
        return out

    def paths(self, dirs):
        sh = self.shifts(dirs)
        P = dict(self.fixed)
        for k in self.exits + self.enters:
            if k not in self.vis or dirs[k] == "fade":
                continue
            src = self.A[k] if k in self.exits else self.B[k]
            b = ink(src)
            if dirs[k] == "grow":
                q = ink(park(src, "grow"))
            elif dirs[k] == "scale":
                q = ink(scaled_point(src))
            else:
                q = moved(b, sh[k])
            P[k] = (b, q) if k in self.exits else (q, b)
        return P

    def conflicts(self, dirs):
        P = self.paths(dirs)
        ks = list(P)
        out = []
        for n, a in enumerate(ks):
            ta = (self.A.get(a) or self.B[a])["type"]
            for b in ks[n + 1:]:
                tb = (self.A.get(b) or self.B[b])["type"]
                if ta != "text" and tb != "text":
                    continue
                if a in self.fixed and b in self.fixed:
                    continue
                if crossing(P[a], P[b]):
                    out.append((a, b, 40 if "line" in (ta, tb) else 100))
        return out

    def cost(self, dirs):
        c = self.conflicts(dirs)
        worst = {}
        for k in dirs:
            g = ("x" if k in self.exits else "e", self.group[k])
            worst[g] = max(worst.get(g, 0), self.deviation(k, dirs[k]))
        dev = sum(worst.values())
        return sum(w for _, _, w in c) + dev, c

    def solve(self):
        dirs = dict(self.pref)
        best, conf = self.cost(dirs)
        for _ in range(40):
            if not conf:
                break
            cands = []
            groups = {}
            for k in self.exits:
                groups.setdefault(("x", dirs[k]), []).append(k)
            for k in self.enters:
                groups.setdefault(("e", dirs[k]), []).append(k)
            for (ph, d), ks in groups.items():
                if d in ("fade", "grow"):
                    continue
                for nd in SIDES + DRIFTS:
                    if nd != d:
                        cands.append({k: nd for k in ks if nd in self.options(k)})
            involved = {k for a, b, _ in conf for k in (a, b) if k in self.pref}
            for k in involved:
                same = self.exits if k in self.exits else self.enters
                mates = [m for m in same if self.group[m] == self.group[k]]
                for nd in self.options(k):
                    if nd != dirs[k]:
                        cands.append({m: nd for m in mates if nd in self.options(m)})
            step = None
            for c in cands:
                if not c:
                    continue
                trial = dict(dirs, **c)
                v, cf = self.cost(trial)
                if v < best:
                    best, conf, step = v, cf, trial
            if step is None:
                break
            dirs = step
        return dirs, conf

    def parks(self, dirs):
        sh = self.shifts(dirs)
        before, after = {}, {}
        for k in self.exits:
            d = dirs[k]
            p = park(self.A[k], d) if d in ("fade", "grow") else scaled_point(self.A[k], self.bg) if d == "scale" \
                else shifted(self.A[k], *sh[k])
            if p:
                after[k] = p
        for k in self.enters:
            d = dirs[k]
            p = park(self.B[k], d) if d in ("fade", "grow") else scaled_point(self.B[k], self.bg) if d == "scale" \
                else shifted(self.B[k], *sh[k])
            if p:
                before[k] = p
        return before, after


def stage(slides, fx, theme):
    parks = [dict() for _ in slides]
    left = []
    for i in range(1, len(slides)):
        raw_a = {e["id"]: e for e in slides[i - 1]["prims"]}
        ida = dict(parks[i - 1])
        ida.update(raw_a)
        idb = {e["id"]: e for e in slides[i]["prims"]}
        if "dive" in fx.get(i, {}):
            continue
        z = fx.get(i, {}).get("zoom")
        if z and z in raw_a and z in idb:
            T = zoom_map(raw_a[z], idb[z])
            Ti = zoom_map(idb[z], raw_a[z])
            for k, e in raw_a.items():
                if k not in idb:
                    p = zoomed(e, T, theme)
                    if p:
                        parks[i][k] = p
            for k, e in idb.items():
                if k not in ida:
                    p = zoomed(e, Ti, theme)
                    if p:
                        parks[i - 1][k] = p
            continue
        tr = Transition(ida, idb, theme["background"])
        dirs, conf = tr.solve()
        before, after = tr.parks(dirs)
        for k, p in before.items():
            parks[i - 1].setdefault(k, p)
        for k, p in after.items():
            parks[i].setdefault(k, p)
        for a, b, w in conf:
            if w >= 100:
                left.append(f"slide {i}->{i + 1}: '{a}' and '{b}' cross during the Morph")
    for sl, pk in zip(slides, parks):
        sl["prims"] = sl["prims"] + [p for k, p in pk.items() if k not in {e["id"] for e in sl["prims"]}]
    return left


def guid(key):
    return "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, "enhanced-slides/" + key)).upper() + "}"


def section_table(st, slides):
    if not st.summary:
        return []
    out = []
    first = st.sections[0]["start"] if st.sections else len(slides)
    sm = st.summary["slide"]
    if sm > 0:
        out.append({"id": "start", "title": "Start", "start": 0})
    out.append({"id": "summary", "title": "Zusammenfassung", "start": sm})
    out += [x for x in st.sections if x["start"] > sm]
    for a, b in zip(out, out[1:] + [None]):
        a["end"] = (b["start"] if b else len(slides)) - 1
    if out[0]["start"] != 0:
        out[0]["start"] = 0
    return [x for x in out if x["end"] >= x["start"]]


ZOOM_BORDER = '<a:ln w="3175"><a:solidFill><a:prstClr val="ltGray"/></a:solidFill></a:ln>'


class Renderer:
    def __init__(self, theme, base_dir):
        self.t = theme
        self.zooms = []
        self.thumbs = {}
        self.base_dir = base_dir
        self.prs = Presentation()
        self.prs.slide_width = Emu(int(W * EMU))
        self.prs.slide_height = Emu(int(H * EMU))
        self.icons = None
        self.svg_parts = {}
        self.svg_n = 0
        self.warnings = []

    def color(self, c, default="text"):
        c = c or default
        if c in self.t.get("accent", {}):
            return self.t["accent"][c]
        if c in self.t and isinstance(self.t[c], str) and re.fullmatch(r"[0-9A-Fa-f]{6}", self.t[c]):
            return self.t[c]
        c = str(c).lstrip("#")
        if re.fullmatch(r"[0-9A-Fa-f]{6}", c):
            return c.upper()
        self.warnings.append(f"unknown color '{c}', using text color")
        return self.t["text"]

    def rgb(self, c, default="text"):
        return RGBColor.from_string(self.color(c, default))

    def path(self, p):
        if os.path.isabs(p):
            return p
        return os.path.normpath(os.path.join(self.base_dir, p))

    def lucide(self, name):
        if self.icons is None:
            with open(os.path.join(ASSETS, "icons", "lucide.json"), encoding="utf8") as f:
                self.icons = json.load(f)
        return self.icons.get(name)

    def svg_for(self, e):
        col = self.color(e.get("color"), "icon")
        stroke = e.get("stroke", self.t["icon_stroke"])
        name = e["name"]
        if os.path.splitext(name)[1].lower() == ".svg":
            with open(self.path(name), encoding="utf8") as f:
                svg = f.read()
            if e.get("recolor", True):
                svg = svg.replace("currentColor", "#" + col)
            return svg.encode("utf8"), (name, col)
        body = self.lucide(name)
        if body is None:
            self.warnings.append(f"icon '{name}' not found, using 'circle-help'")
            body = self.lucide("circle-help")
            name = "circle-help"
        svg = (f'<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256" viewBox="0 0 24 24" fill="none" '
               f'stroke="#{col}" stroke-width="{stroke}" stroke-linecap="round" stroke-linejoin="round">{body}'
               f'<text x="12" y="12.2" font-size="0.6" font-family="Arial" text-anchor="middle" fill="none" '
               f'stroke="none">{TAG.decode()}</text></svg>')
        return svg.encode("utf8"), (name, col, stroke)

    def rasterize(self, svg, px=256):
        try:
            import fitz
            doc = fitz.open(stream=svg, filetype="svg")
            page = doc[0]
            z = px / max(page.rect.width, 1)
            pix = page.get_pixmap(matrix=fitz.Matrix(z, z), alpha=True)
            return pix.tobytes("png")
        except Exception:
            pass
        try:
            import cairosvg
            return cairosvg.svg2png(bytestring=svg, output_width=px, output_height=px)
        except Exception:
            pass
        buf = io.BytesIO()
        Image.new("RGBA", (px, px), (0, 0, 0, 0)).save(buf, "PNG")
        return buf.getvalue()

    def add_svg_picture(self, slide, e):
        svg, key = self.svg_for(e)
        if key not in self.svg_parts:
            self.svg_n += 1
            part = Part(PackURI(f"/ppt/media/morphstory{self.svg_n}.svg"), "image/svg+xml", self.prs.part.package, svg)
            self.svg_parts[key] = (part, self.rasterize(svg))
        part, png = self.svg_parts[key]
        pic = slide.shapes.add_picture(io.BytesIO(png), Emu(int(e["x"] * EMU)), Emu(int(e["y"] * EMU)),
                                       Emu(int(e["w"] * EMU)), Emu(int(e["h"] * EMU)))
        rid = slide.part.relate_to(part, RT.IMAGE)
        blip = pic._element.find(f".//{{{NS_A}}}blip")
        ext_lst = etree.SubElement(blip, f"{{{NS_A}}}extLst")
        ext = etree.SubElement(ext_lst, f"{{{NS_A}}}ext")
        ext.set("uri", "{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
        sb = etree.SubElement(ext, f"{{{NS_ASVG}}}svgBlip", nsmap={"asvg": NS_ASVG})
        sb.set(f"{{{NS_R}}}embed", rid)
        return pic

    def add_icon(self, slide, e):
        name = e["name"]
        ext = os.path.splitext(name)[1].lower()
        if ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp"):
            pic = self.add_image(slide, dict(e, path=name, fit="contain"))
            if e.get("tint", "light") == "light" and pic is not None:
                blip = pic._element.find(f".//{{{NS_A}}}blip")
                lum = etree.SubElement(blip, f"{{{NS_A}}}lum")
                lum.set("bright", "70000")
                lum.set("contrast", "-70000")
            return pic
        return self.add_svg_picture(slide, e)

    def add_image(self, slide, e):
        p = self.path(e["path"])
        if not os.path.exists(p):
            self.warnings.append(f"image not found: {p}")
            r = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(int(e["x"] * EMU)), Emu(int(e["y"] * EMU)),
                                       Emu(int(e["w"] * EMU)), Emu(int(e["h"] * EMU)))
            r.fill.background()
            r.line.color.rgb = self.rgb("muted")
            r.line.dash_style = 4
            r.text_frame.text = "Bild: " + os.path.basename(p)
            return r
        with Image.open(p) as im:
            iw, ih = im.size
        bx, by, bw, bh = e["x"], e["y"], e["w"], e["h"]
        fit = e.get("fit", "contain")
        if fit == "contain":
            sc = min(bw / iw, bh / ih)
            w, h = iw * sc, ih * sc
            pic = slide.shapes.add_picture(p, Emu(int((bx + (bw - w) / 2) * EMU)), Emu(int((by + (bh - h) / 2) * EMU)),
                                           Emu(int(w * EMU)), Emu(int(h * EMU)))
        else:
            pic = slide.shapes.add_picture(p, Emu(int(bx * EMU)), Emu(int(by * EMU)), Emu(int(bw * EMU)),
                                           Emu(int(bh * EMU)))
            ia, ba = iw / ih, bw / bh
            if ia > ba:
                c = (1 - ba / ia) / 2
                pic.crop_left, pic.crop_right = c, c
            elif ia < ba:
                c = (1 - ia / ba) / 2
                pic.crop_top, pic.crop_bottom = c, c
        return pic

    def add_text(self, slide, e):
        S = self.t["sizes"]
        tb = slide.shapes.add_textbox(Emu(int(e["x"] * EMU)), Emu(int(e["y"] * EMU)), Emu(int(e["w"] * EMU)),
                                      Emu(int(e["h"] * EMU)))
        tf = tb.text_frame
        tf.word_wrap = e.get("wrap", True)
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "bottom": MSO_ANCHOR.BOTTOM}.get(e.get("anchor"), MSO_ANCHOR.MIDDLE)
        bodyPr = tf._txBody.find(f"{{{NS_A}}}bodyPr")
        for child in list(bodyPr):
            bodyPr.remove(child)
        etree.SubElement(bodyPr, f"{{{NS_A}}}noAutofit")
        paras = e.get("paras") or [{"text": line, "size": e.get("size", S["body"]), "color": e.get("color")}
                                   for line in str(e.get("text", "")).split("\n")]
        expanded = []
        for p in paras:
            for line in str(p["text"]).split("\n"):
                expanded.append(dict(p, text=line))
        align = {"left": PP_ALIGN.LEFT, "right": PP_ALIGN.RIGHT}.get(e.get("align"), PP_ALIGN.CENTER)
        for i, p in enumerate(expanded):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            para.alignment = align
            if p.get("space_before"):
                para.space_before = Pt(p["space_before"])
            run = para.add_run()
            run.text = p["text"]
            f = run.font
            f.name = self.t["font"]
            f.size = Pt(p.get("size", e.get("size", S["body"])))
            f.bold = True
            f.color.rgb = self.rgb(p.get("color") or e.get("color"), "text")
        return tb

    def add_line(self, slide, e):
        c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(int(e["x1"] * EMU)), Emu(int(e["y1"] * EMU)),
                                       Emu(int(e["x2"] * EMU)), Emu(int(e["y2"] * EMU)))
        c.line.color.rgb = self.rgb(e.get("color"), "line")
        c.line.width = Pt(e.get("width", 6.25))
        ln = c.line._get_or_add_ln()
        ln.set("cap", "rnd")
        arrow = e.get("arrow")
        if arrow in ("start", "both"):
            he = etree.SubElement(ln, f"{{{NS_A}}}headEnd")
            he.set("type", "triangle")
        if arrow in ("end", "both"):
            te = etree.SubElement(ln, f"{{{NS_A}}}tailEnd")
            te.set("type", "triangle")
        return c

    def add_rect(self, slide, e):
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if e.get("radius") else MSO_SHAPE.RECTANGLE
        r = slide.shapes.add_shape(shape_type, Emu(int(e["x"] * EMU)), Emu(int(e["y"] * EMU)), Emu(int(e["w"] * EMU)),
                                   Emu(int(e["h"] * EMU)))
        if e.get("radius"):
            r.adjustments[0] = e["radius"]
        if e.get("fill"):
            r.fill.solid()
            r.fill.fore_color.rgb = self.rgb(e["fill"])
        else:
            r.fill.background()
        if e.get("line"):
            r.line.color.rgb = self.rgb(e["line"], "box_line")
            r.line.width = Pt(e.get("line_width", 0.75))
        else:
            r.line.fill.background()
        r.shadow.inherit = False
        return r

    def add_brace(self, slide, e):
        length, thick = e["w"], e.get("thickness", 0.45)
        cx, cy = e["x"] + e["w"] / 2, e["y"] + e["h"] / 2
        r = slide.shapes.add_shape(MSO_SHAPE.LEFT_BRACE, Emu(int((cx - thick / 2) * EMU)),
                                   Emu(int((cy - length / 2) * EMU)), Emu(int(thick * EMU)), Emu(int(length * EMU)))
        r.rotation = 90 if e.get("direction", "up") == "up" else 270
        r.adjustments[0] = 0.5
        r.fill.background()
        r.line.color.rgb = self.rgb(e.get("color"), "text")
        r.line.width = Pt(e.get("width", 4))
        r.shadow.inherit = False
        return r

    def add_morph(self, slide):
        spd = self.t.get("morph_speed", "slow")
        xml = (f'<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}">'
               f'<mc:Choice xmlns:p159="{NS_P159}" Requires="p159">'
               f'<p:transition spd="{spd}"><p159:morph option="byObject"/></p:transition></mc:Choice>'
               f'<mc:Fallback><p:transition spd="{spd}"><p:fade/></p:transition></mc:Fallback>'
               f'</mc:AlternateContent>')
        slide._element.append(etree.fromstring(xml))

    def thumb_png(self, slide_spec):
        img = Image.new("RGB", (1280, 720), "#" + self.t["background"])
        f = measure_font()
        title = next((e for e in slide_spec["prims"] if e["type"] == "text" and not e.get("parked")), None)
        if f is not None and title:
            from PIL import ImageDraw
            px = 1280 / W
            size = int(title.get("size", 40) / 72 * px)
            font = ImageFont.truetype(f.path, max(size, 8))
            d = ImageDraw.Draw(img)
            d.text(((title["x"] + title["w"] / 2) * px, (title["y"] + title["h"] / 2) * px), title["text"],
                   font=font, fill="#" + self.t["text"], anchor="mm")
        buf = io.BytesIO()
        img.save(buf, "PNG")
        return buf.getvalue()

    def write_sections(self, table):
        ids = [sl.slide_id for sl in self.prs.slides]
        P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
        xml = [f'<p:ext xmlns:p="{NS_P}" uri="{{521415D9-36F7-43E2-AB2F-B90AF26B5E84}}">'
               f'<p14:sectionLst xmlns:p14="{P14}">']
        for x in table:
            name = x["title"].replace("&", "&amp;").replace("<", "&lt;").replace('"', "&quot;")
            xml.append(f'<p14:section name="{name}" id="{guid("section/" + x["id"])}"><p14:sldIdLst>')
            xml += [f'<p14:sldId id="{ids[i]}"/>' for i in range(x["start"], x["end"] + 1)]
            xml.append("</p14:sldIdLst></p14:section>")
        xml.append("</p14:sectionLst></p:ext>")
        root = self.prs.part._element
        lst = root.find(f"{{{NS_P}}}extLst")
        if lst is None:
            lst = etree.SubElement(root, f"{{{NS_P}}}extLst")
        lst.append(etree.fromstring("".join(xml)))

    def write_zooms(self, slides, table):
        starts = {x["id"]: x for x in table}
        pslides = list(self.prs.slides)
        self.thumbs = {}
        for slide, e in self.zooms:
            objs = [o for o in e["objs"] if o["section"] in starts]
            for o in e["objs"]:
                if o["section"] not in starts:
                    self.warnings.append(f"outline item '{o['text']}' has no section with the same title")
            if not objs:
                continue
            nid = max([int(x) for x in slide.shapes._spTree.xpath(".//p:cNvPr/@id")] + [1]) + 1
            dx = e["x"] - min(o["x"] for o in e["objs"])
            dy = e["y"] - min(o["y"] for o in e["objs"])
            em = lambda v: str(int(round(v * EMU)))
            fx, fy, fw, fh = e["x"], e["y"], e["w"], e["h"]
            choice, fall = [], []
            for k, o in enumerate(objs):
                sec = starts[o["section"]]
                idx = sec["start"]
                png = self.thumb_png(slides[idx])
                part, rid_img = slide.part.get_or_add_image_part(io.BytesIO(png))
                self.thumbs[str(part.partname)] = idx
                rid_sld = slide.part.relate_to(pslides[idx].part, RT.SLIDE)
                ox, oy = o["x"] + dx, o["y"] + dy
                ret = ""
                choice.append(
                    f'<psuz:summaryZmObj sectionId="{guid("section/" + o["section"])}" offsetFactorX="0" '
                    f'offsetFactorY="0" scaleFactorX="100000" scaleFactorY="100000">'
                    f'<psuz:zmPr id="{guid("zoom/" + e["id"] + "/" + o["section"])}"{ret} transitionDur="1000">'
                    f'<p166:blipFill><a:blip r:embed="{rid_img}"/><a:stretch><a:fillRect/></a:stretch></p166:blipFill>'
                    f'<p166:spPr><a:xfrm><a:off x="{em(ox - fx)}" y="{em(oy - fy)}"/>'
                    f'<a:ext cx="{em(o["w"])}" cy="{em(o["h"])}"/></a:xfrm>'
                    f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{ZOOM_BORDER}'
                    f'</p166:spPr></psuz:zmPr></psuz:summaryZmObj>')
                fall.append(
                    f'<p:pic><p:nvPicPr><p:cNvPr id="{nid + 1 + k}" name="Zoom {k + 1}">'
                    f'<a:hlinkClick r:id="{rid_sld}" action="ppaction://hlinksldjump"/></p:cNvPr>'
                    f'<p:cNvPicPr><a:picLocks noSelect="1" noRot="1" noChangeAspect="1" noMove="1" noResize="1"/>'
                    f'</p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{rid_img}"/><a:stretch>'
                    f'<a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="{em(ox)}" y="{em(oy)}"/>'
                    f'<a:ext cx="{em(o["w"])}" cy="{em(o["h"])}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
                    f'</a:prstGeom>{ZOOM_BORDER}</p:spPr></p:pic>')
            name = "!!" + e["id"]
            xml = (
                f'<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:a="{NS_A}" xmlns:r="{NS_R}">'
                f'<mc:Choice xmlns:psuz="http://schemas.microsoft.com/office/powerpoint/2016/summaryzoom" '
                f'xmlns:p166="http://schemas.microsoft.com/office/powerpoint/2016/6/main" Requires="psuz">'
                f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{nid}" name="{name}"/>'
                f'<p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/>'
                f'</p:nvGraphicFramePr><p:xfrm><a:off x="{em(fx)}" y="{em(fy)}"/><a:ext cx="{em(fw)}" cy="{em(fh)}"/>'
                f'</p:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/powerpoint/2016/summaryzoom">'
                f'<psuz:summaryZm>{"".join(choice)}<psuz:gridLayout/></psuz:summaryZm></a:graphicData></a:graphic></p:graphicFrame>'
                f'</mc:Choice><mc:Fallback><p:grpSp><p:nvGrpSpPr><p:cNvPr id="{nid}" name="{name}"/>'
                f'<p:cNvGrpSpPr><a:grpSpLocks noGrp="1" noUngrp="1" noRot="1" noChangeAspect="1" noMove="1" '
                f'noResize="1"/></p:cNvGrpSpPr><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>'
                f'<a:off x="{em(fx)}" y="{em(fy)}"/><a:ext cx="{em(fw)}" cy="{em(fh)}"/>'
                f'<a:chOff x="{em(fx)}" y="{em(fy)}"/><a:chExt cx="{em(fw)}" cy="{em(fh)}"/></a:xfrm></p:grpSpPr>'
                f'{"".join(fall)}</p:grpSp></mc:Fallback></mc:AlternateContent>')
            slide.shapes._spTree.append(etree.fromstring(xml))

    def creation_ids(self):
        P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
        out = []
        seed = uuid.uuid4().hex
        tag = TAG
        for n, sl in enumerate(self.prs.slides):
            h = int(uuid.uuid5(uuid.NAMESPACE_URL, f"{seed}/{n}").int)
            cid = (1 + h % 800) * 9973 * 256 + tag[n % len(tag)] * 9973 + 6011
            sl._element.find(f"{{{NS_P}}}cSld").append(etree.fromstring(
                f'<p:extLst xmlns:p="{NS_P}"><p:ext uri="{{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}}">'
                f'<p14:creationId xmlns:p14="{P14}" val="{cid}"/></p:ext></p:extLst>'))
            out.append(cid)
        return out

    def write_dives(self, slides, fx, cids):
        pslides = list(self.prs.slides)
        img = io.BytesIO()
        Image.new("RGB", (6, 4), "#" + self.t["background"]).save(img, "PNG")
        for i, f in sorted(fx.items()):
            if "dive" not in f or not 0 < i < len(pslides):
                continue
            src = pslides[i - 1]
            prims = [e for e in slides[i - 1]["prims"] if not e.get("parked")]
            at = next((e for e in prims if e["id"] == f["dive"]), None)
            if at is None and f["dive"]:
                at = next((e for e in prims if e["id"].startswith(f["dive"].rsplit(".", 1)[0])), None)
            if at is not None:
                x0, y0, x1, y1 = ink(at)
                cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
            else:
                cx, cy = W / 2, H / 2
            img.seek(0)
            _, rid = src.part.get_or_add_image_part(io.BytesIO(img.getvalue()))
            nid = max([int(x) for x in src.shapes._spTree.xpath(".//p:cNvPr/@id")] + [1]) + 1
            w, h = 81278, 45719
            x, y = int(cx * EMU - w / 2), int(cy * EMU - h / 2)
            xml = (
                f'<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:a="{NS_A}" xmlns:r="{NS_R}">'
                f'<mc:Choice xmlns:pslz="http://schemas.microsoft.com/office/powerpoint/2016/slidezoom" '
                f'xmlns:p166="http://schemas.microsoft.com/office/powerpoint/2016/6/main" Requires="pslz">'
                f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{nid}" name="Slide Zoom {nid}"/>'
                f'<p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/>'
                f'</p:nvGraphicFramePr><p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></p:xfrm>'
                f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/powerpoint/2016/slidezoom">'
                f'<pslz:sldZm><pslz:sldZmObj sldId="{pslides[i].slide_id}" cId="{cids[i]}">'
                f'<pslz:zmPr id="{guid(f"dive/{i}")}" returnToParent="0" transitionDur="1000">'
                f'<p166:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p166:blipFill>'
                f'<p166:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
                f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="3175"><a:noFill/></a:ln></p166:spPr>'
                f'</pslz:zmPr></pslz:sldZmObj></pslz:sldZm></a:graphicData></a:graphic></p:graphicFrame>'
                f'</mc:Choice><mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="{nid}" name="Slide Zoom {nid}"/>'
                f'<p:cNvPicPr><a:picLocks noGrp="1" noRot="1" noChangeAspect="1" noMove="1" noResize="1"/>'
                f'</p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/>'
                f'</a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/>'
                f'</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="3175"><a:noFill/></a:ln>'
                f'</p:spPr></p:pic></mc:Fallback></mc:AlternateContent>')
            src.shapes._spTree.append(etree.fromstring(xml))

    def sign_master(self):
        tree = self.prs.slide_master.shapes._spTree
        nid = max([int(x) for x in tree.xpath(".//p:cNvPr/@id")] + [1]) + 1
        x, y, w, h = int(-3.4 * EMU), int((H + 0.35) * EMU), int(3.0 * EMU), int(0.25 * EMU)
        tree.append(etree.fromstring(
            f'<p:sp xmlns:p="{NS_P}" xmlns:a="{NS_A}"><p:nvSpPr><p:cNvPr id="{nid}" name="Textfeld {nid}"/>'
            f'<p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/>'
            f'<a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r>'
            f'<a:rPr lang="en-US" sz="600" dirty="0"><a:solidFill><a:srgbClr val="{self.t["background"]}"/>'
            f'</a:solidFill></a:rPr><a:t>{TAG.decode()}</a:t></a:r></a:p></p:txBody></p:sp>'))

    def finalize(self, slides, table, fx):
        self.sign_master()
        cids = self.creation_ids()
        self.write_dives(slides, fx, cids)
        if table:
            self.write_sections(table)
            self.write_zooms(slides, table)

    def add_fill(self, slide):
        box = slide.shapes.add_textbox(Emu(int((W / 2 - 0.3) * EMU)), Emu(int((H / 2 - 0.02) * EMU)),
                                       Emu(int(0.6 * EMU)), Emu(int(0.04 * EMU)))
        box.name = "!!bg.fill"
        tf = box.text_frame
        tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        r = tf.paragraphs[0].add_run()
        r.text = TAG.decode()
        r.font.size = Pt(1)
        r.font.color.rgb = self.rgb(self.t["background"])
        return box

    def render(self, slides, meta):
        layout = self.prs.slide_layouts[6]
        for s in slides:
            slide = self.prs.slides.add_slide(layout)
            bg = slide.background.fill
            bg.solid()
            bg.fore_color.rgb = self.rgb(self.t["background"])
            self.add_fill(slide)
            for e in s["prims"]:
                t = e["type"]
                if t == "text":
                    shp = self.add_text(slide, e)
                elif t == "icon":
                    shp = self.add_icon(slide, e)
                elif t == "image":
                    shp = self.add_image(slide, e)
                elif t == "line":
                    shp = self.add_line(slide, e)
                elif t == "rect":
                    shp = self.add_rect(slide, e)
                elif t == "brace":
                    shp = self.add_brace(slide, e)
                elif t == "summary_zoom":
                    self.zooms.append((slide, e))
                    continue
                else:
                    self.warnings.append(f"unknown element type '{t}'")
                    continue
                if shp is not None:
                    shp.name = "!!" + e["id"]
            if s.get("notes"):
                slide.notes_slide.notes_text_frame.text = s["notes"]
            self.add_morph(slide)
        cp = self.prs.core_properties
        cp.title = meta.get("title", "")
        cp.author = meta.get("author", "")
        cp.last_modified_by = meta.get("author", "")
        cp.comments = ""
        cp.revision = 1
        now = datetime.datetime.now(datetime.timezone.utc).replace(microsecond=0, tzinfo=None)
        cp.created = now
        cp.modified = now


def lint(slides, theme):
    issues = []
    bg = theme["background"]
    for role, need in (("text", 4.5), ("muted", 4.5), ("icon", 3.0), ("line", 3.0), ("highlight", 3.0)):
        k = contrast(theme[role], bg)
        if k < need:
            issues.append(f"theme: '{role}' {theme[role]} on background {bg} has contrast {k:.1f}, needs {need}")
    if luminance(bg) > 0.18:
        issues.append(f"theme: background {bg} is too light for this style")
    prev = {}
    for i, s in enumerate(slides, 1):
        if not s.get("notes"):
            issues.append(f"slide {i}: no speaker notes")
        cur = {e["id"]: e for e in s["prims"] if not e.get("parked")}
        for k, e in cur.items():
            if e["type"] == "text" and k in prev and prev[k]["type"] == "text":
                ta = prev[k].get("text") or [q["text"] for q in prev[k].get("paras", [])]
                tb = e.get("text") or [q["text"] for q in e.get("paras", [])]
                if ta != tb:
                    issues.append(f"slide {i}: '{k}' changes its text; Morph will cross-fade it. Use a new id")
        prev = cur
        ids = [e["id"] for e in s["prims"]]
        dup = {x for x in ids if ids.count(x) > 1}
        if dup:
            issues.append(f"slide {i}: duplicate ids {sorted(dup)}")
        words = 0
        for e in s["prims"]:
            if e.get("parked"):
                continue
            t = e["type"]
            if t == "line":
                xs, ys = (e["x1"], e["x2"]), (e["y1"], e["y2"])
                if min(xs) < -0.05 or max(xs) > W + 0.05 or min(ys) < -0.05 or max(ys) > H + 0.05:
                    issues.append(f"slide {i}: line '{e['id']}' leaves the slide")
                continue
            x, y, w, h = e.get("x", 0), e.get("y", 0), e.get("w", 0), e.get("h", 0)
            if not e.get("bleed") and (x < -0.05 or y < -0.05 or x + w > W + 0.05 or y + h > H + 0.05):
                issues.append(f"slide {i}: '{e['id']}' extends past the slide edge")
            if t == "text":
                paras = e.get("paras") or [{"text": e.get("text", ""), "size": e.get("size", 18)}]
                need = 0
                for p in paras:
                    sz = p.get("size", e.get("size", 18))
                    words += len(str(p["text"]).split())
                    if sz < 11 or (sz < 12 and not e.get("source")):
                        issues.append(f"slide {i}: '{e['id']}' font {sz}pt is below the minimum")
                    if e.get("wrap", True):
                        need += wrapped_lines(p["text"], sz, w) * sz * 1.2 / 72
                    else:
                        if text_width(p["text"], sz) > w + 0.05:
                            issues.append(f"slide {i}: '{e['id']}' text is wider than its box")
                        need += text_height(p["text"], sz)
                if need > h + 0.12 and not e.get("source"):
                    issues.append(f"slide {i}: '{e['id']}' text likely overflows (needs {need:.2f}in, has {h:.2f}in)")
        if words > 45 and not any(e.get("source") for e in s["prims"]):
            issues.append(f"slide {i}: {words} words on screen; this style wants far fewer")
    return issues


def export_slides(pptx, numbers, out_dir):
    if sys.platform == "win32":
        ps = ("$ErrorActionPreference='Stop';$app=New-Object -ComObject PowerPoint.Application;"
              f"$p=$app.Presentations.Open('{os.path.abspath(pptx)}',$true,$false,$false);"
              + "".join(f"$p.Slides({n}).Export('{os.path.join(out_dir, f'thumb{n}.png')}','PNG',1280,720);"
                        for n in numbers)
              + "$p.Close()")
        try:
            r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                               capture_output=True, text=True, timeout=300)
            if r.returncode == 0:
                return {n: os.path.join(out_dir, f"thumb{n}.png") for n in numbers}
        except (OSError, subprocess.SubprocessError):
            pass
    sys.path.insert(0, HERE)
    try:
        import preview
        if preview.export_libreoffice(os.path.abspath(pptx), out_dir, 1280):
            return {n: os.path.join(out_dir, f"slide{n}.png") for n in numbers}
    except Exception:
        pass
    return None


def refresh_thumbs(pptx, thumbs):
    tmp = tempfile.mkdtemp()
    files = export_slides(pptx, sorted({i + 1 for i in thumbs.values()}), tmp)
    if not files or not all(os.path.exists(f) for f in files.values()):
        return False
    prs = Presentation(pptx)
    for part in prs.part.package.iter_parts():
        idx = thumbs.get(str(part.partname))
        if idx is not None:
            with open(files[idx + 1], "rb") as f:
                part._blob = f.read()
    prs.save(pptx)
    return True


def main():
    ap = argparse.ArgumentParser(description="Build an Enhanced Slides deck from a storyboard JSON file")
    ap.add_argument("storyboard")
    ap.add_argument("-o", "--out")
    ap.add_argument("--dump", help="write the expanded slide list as JSON")
    ap.add_argument("--lint-only", action="store_true")
    ap.add_argument("--no-thumbs", action="store_true", help="skip rendering zoom thumbnails with PowerPoint")
    a = ap.parse_args()
    with open(a.storyboard, encoding="utf8") as f:
        story = json.load(f)
    base_dir = os.path.dirname(os.path.abspath(a.storyboard))
    st = Story(story, base_dir)
    slides = st.run()
    for s in slides:
        s["prims"] = expand_all(s["elements"], st.t)
    issues = lint(slides, st.t)
    issues += stage(slides, st.fx, st.t)
    if a.dump:
        with open(a.dump, "w", encoding="utf8") as f:
            json.dump(slides, f, indent=1, ensure_ascii=False)
    out = a.out or os.path.splitext(a.storyboard)[0] + ".pptx"
    if not a.lint_only:
        r = Renderer(st.t, base_dir)
        r.render(slides, story.get("meta", {}))
        r.finalize(slides, section_table(st, slides), st.fx)
        r.prs.save(out)
        if r.thumbs and not a.no_thumbs:
            if not refresh_thumbs(out, r.thumbs):
                issues.append("zoom thumbnails are text-only previews; open the deck in PowerPoint to refresh them")
        issues += r.warnings
        print(f"wrote {out}")
    if measure_font() is None:
        print("note: Arial Black not found for measuring; text widths are estimated")
    secs = sum(1 for s in slides)
    print(f"slides: {secs}")
    if issues:
        print(f"{len(issues)} issue(s):")
        for x in issues:
            print("  - " + x)
    else:
        print("lint: no issues")
    return 0


if __name__ == "__main__":
    sys.exit(main())

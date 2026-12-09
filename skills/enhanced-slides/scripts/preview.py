import argparse
import glob
import os
import re
import shutil
import subprocess
import sys
import tempfile

from PIL import Image, ImageDraw


def natural_key(p):
    nums = re.findall(r"\d+", os.path.basename(p))
    return int(nums[-1]) if nums else 0


def export_powerpoint(pptx, out_dir, width):
    ps = (
        "$ErrorActionPreference='Stop';"
        "$app=New-Object -ComObject PowerPoint.Application;"
        f"$p=$app.Presentations.Open('{pptx}',$true,$false,$false);"
        f"$p.Export('{out_dir}','PNG',{width},{int(width * 9 / 16)});"
        "$p.Close();$app.Quit()"
    )
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], capture_output=True, text=True)
    return r.returncode == 0


def find_soffice():
    for c in ["soffice", "libreoffice", r"C:\Program Files\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"]:
        p = shutil.which(c) or (c if os.path.exists(c) else None)
        if p:
            return p
    return None


def export_libreoffice(pptx, out_dir, width):
    so = find_soffice()
    if not so:
        return False
    tmp = tempfile.mkdtemp()
    subprocess.run([so, "--headless", "--convert-to", "pdf", "--outdir", tmp, pptx], capture_output=True)
    pdfs = glob.glob(os.path.join(tmp, "*.pdf"))
    if not pdfs:
        return False
    try:
        import fitz
        doc = fitz.open(pdfs[0])
        for i, page in enumerate(doc, 1):
            z = width / page.rect.width
            page.get_pixmap(matrix=fitz.Matrix(z, z)).save(os.path.join(out_dir, f"slide{i}.png"))
        return True
    except ImportError:
        pass
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-png", "-scale-to-x", str(width), "-scale-to-y", "-1", pdfs[0],
                        os.path.join(out_dir, "slide")], capture_output=True)
        return True
    return False


def contact_sheets(files, out_dir, name, cols=4, per=20, tw=400):
    th = int(tw * 9 / 16)
    sheets = []
    for k in range(0, len(files), per):
        chunk = files[k:k + per]
        rows = (len(chunk) + cols - 1) // cols
        sheet = Image.new("RGB", (cols * tw + (cols + 1) * 6, rows * (th + 22) + 6), "white")
        d = ImageDraw.Draw(sheet)
        for i, f in enumerate(chunk):
            im = Image.open(f).convert("RGB").resize((tw, th))
            x = 6 + (i % cols) * (tw + 6)
            y = 6 + (i // cols) * (th + 22)
            d.text((x + 2, y), str(k + i + 1), fill="red")
            sheet.paste(im, (x, y + 16))
        p = os.path.join(out_dir, f"{name}_sheet{k // per + 1}.jpg")
        sheet.save(p, quality=85)
        sheets.append(os.path.abspath(p))
    return sheets


def main():
    ap = argparse.ArgumentParser(description="Render a deck to PNGs and contact sheets")
    ap.add_argument("pptx")
    ap.add_argument("--out", help="output directory (default: <deck>_preview next to the deck)")
    ap.add_argument("--width", type=int, default=1280)
    a = ap.parse_args()
    pptx = os.path.abspath(a.pptx)
    out = os.path.abspath(a.out or os.path.splitext(pptx)[0] + "_preview")
    os.makedirs(out, exist_ok=True)
    for f in glob.glob(os.path.join(out, "*")):
        if os.path.isfile(f):
            os.remove(f)
    ok = False
    if sys.platform == "win32":
        ok = export_powerpoint(pptx, out, a.width)
    if not ok:
        ok = export_libreoffice(pptx, out, a.width)
    if not ok:
        print("No renderer found. Install Microsoft PowerPoint (Windows) or LibreOffice.")
        return 1
    files = sorted([f for f in glob.glob(os.path.join(out, "*")) if f.lower().endswith(".png")], key=natural_key)
    print(f"{len(files)} slide images in {out}")
    for s in contact_sheets(files, out, "deck"):
        print(s)
    return 0


if __name__ == "__main__":
    sys.exit(main())

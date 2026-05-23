"""Render v9 PPTX → JPG for visual QA"""
import os
import win32com.client
from PIL import Image

SRC = r"C:\Users\Oo\Desktop\zzz\说课\03_输出\v9_可编辑_说课课件.pptx"
PNG_DIR = r"C:\Users\Oo\Desktop\zzz\说课\03_输出\v9_qa_png"
os.makedirs(PNG_DIR, exist_ok=True)

ppt = win32com.client.DispatchEx("PowerPoint.Application")
ppt.Visible = 1
try:
    pres = ppt.Presentations.Open(SRC, WithWindow=False)
    n = pres.Slides.Count
    print(f"Rendering {n} slides")
    for i in range(1, n + 1):
        out = os.path.join(PNG_DIR, f"slide{i:02d}.png")
        pres.Slides(i).Export(out, "PNG", 1920, 1080)
    pres.Close()
finally:
    ppt.Quit()

# PNG -> JPG
files = sorted(f for f in os.listdir(PNG_DIR) if f.endswith(".png"))
for f in files:
    im = Image.open(os.path.join(PNG_DIR, f)).convert("RGB")
    im.thumbnail((1600, 900), Image.LANCZOS)
    out = f.replace(".png", ".jpg")
    im.save(os.path.join(PNG_DIR, out), "JPEG", quality=88, optimize=True)

# Drop PNGs
for f in files:
    try:
        os.remove(os.path.join(PNG_DIR, f))
    except OSError:
        pass

print("v9 QA images done")

"""Render v2 PPT to PNG for QA + grid."""
import os, math
import win32com.client
from PIL import Image

src = r"C:\Users\Oo\Desktop\zzz\说课\03_输出\v2_暖色食物_说课课件.pptx"
out_dir = r"C:\Users\Oo\Desktop\zzz\说课\03_输出\v2_qa_png"
os.makedirs(out_dir, exist_ok=True)

ppt = win32com.client.DispatchEx("PowerPoint.Application")
ppt.Visible = 1
try:
    pres = ppt.Presentations.Open(src, WithWindow=False)
    n = pres.Slides.Count
    print(f"Total slides: {n}")
    for i in range(1, n + 1):
        out_file = os.path.join(out_dir, f"slide{i:02d}.png")
        pres.Slides(i).Export(out_file, "PNG", 1600, 900)
    pres.Close()
finally:
    ppt.Quit()
print("rendered all slides")

# build grid
files = sorted(f for f in os.listdir(out_dir) if f.endswith(".png"))
imgs = [Image.open(os.path.join(out_dir, f)).convert("RGB") for f in files]
cols, thumb_w = 4, 480
aspect = imgs[0].height / imgs[0].width
thumb_h = int(thumb_w * aspect)
rows = math.ceil(len(imgs) / cols)
grid = Image.new("RGB", (cols * thumb_w + (cols - 1) * 8,
                        rows * thumb_h + (rows - 1) * 8), (220, 220, 220))
for i, im in enumerate(imgs):
    r, c = divmod(i, cols)
    grid.paste(im.resize((thumb_w, thumb_h), Image.LANCZOS),
               (c * (thumb_w + 8), r * (thumb_h + 8)))
out_grid = r"C:\Users\Oo\Desktop\zzz\说课\03_输出\v2_grid.jpg"
grid.save(out_grid, quality=85)
print(f"saved grid {out_grid}")

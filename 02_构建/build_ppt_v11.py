"""Build PPT: render 16 SVGs to high-DPI PNG via Playwright (Chromium),
then insert each as full-bleed image into a 13.333x7.5 inch 16:9 slide.

版本号通过 _version.bump_version() 递增，PNG 渲染目录与 PPTX 文件名带 v 号。
同步覆盖 latest_说课课件.pptx 与 latest_render_png/。

Why Playwright: cairosvg failed to import (Cairo lib issue on this machine),
no Inkscape/rsvg-convert installed. Playwright Chromium is already available
and renders SVG perfectly with web fonts.
"""
import asyncio
import base64
import re
import sys
import shutil
from pathlib import Path

from playwright.async_api import async_playwright
from pptx import Presentation
from pptx.util import Inches

# 共享版本号模块
sys.path.insert(0, str(Path(__file__).parent))
from _version import bump_version, ARCHIVE_DIR

PROJ = Path(r"C:\Users\Oo\Desktop\zzz\说课\projects\eat_well_speaking_ppt169_20260522")
SVG_DIR = PROJ / "svg_final"
IMG_DIR = PROJ / "images"
OUT_DIR = Path(r"C:\Users\Oo\Desktop\zzz\说课\03_输出")

VERSION = bump_version()
PNG_DIR = OUT_DIR / f"v{VERSION}_render_png"
PNG_DIR.mkdir(parents=True, exist_ok=True)
ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)

PPTX_OUT = OUT_DIR / f"v{VERSION}_说课课件.pptx"
PPTX_LATEST = OUT_DIR / "latest_说课课件.pptx"
PNG_LATEST = OUT_DIR / "latest_render_png"

# 渲染分辨率: 1280x720 viewBox → 2x scale = 2560x1440（清晰但文件可控）
SCALE = 2
W, H = 1280, 720
RW, RH = W * SCALE, H * SCALE


def inline_image_refs(svg_text: str) -> str:
    """Replace href="../images/xxx.png" with base64 data URI so Playwright
    (which loads via set_content without base URL) can render the image.
    """
    def replace(match):
        attr = match.group(1)
        path = match.group(2)
        if path.startswith("../images/"):
            full = IMG_DIR / path[len("../images/"):]
        elif path.startswith("images/"):
            full = IMG_DIR / path[len("images/"):]
        elif Path(path).is_absolute():
            full = Path(path)
        else:
            return match.group(0)
        if not full.exists():
            print(f"  warn: image not found: {full}")
            return match.group(0)
        ext = full.suffix.lower().lstrip(".")
        mime = {"png": "png", "jpg": "jpeg", "jpeg": "jpeg",
                "gif": "gif", "webp": "webp"}.get(ext, "png")
        with open(full, "rb") as f:
            data = base64.b64encode(f.read()).decode("ascii")
        return f'{attr}="data:image/{mime};base64,{data}"'

    pattern = r'(href|xlink:href)="([^"]+\.(?:png|jpg|jpeg|gif|webp))"'
    return re.sub(pattern, replace, svg_text, flags=re.IGNORECASE)


async def render_svgs():
    svg_files = sorted(SVG_DIR.glob("*.svg"))
    print(f"Found {len(svg_files)} SVGs in {SVG_DIR}")

    async with async_playwright() as pw:
        browser = await pw.chromium.launch()
        ctx = await browser.new_context(
            viewport={"width": RW, "height": RH},
            device_scale_factor=1,
        )
        page = await ctx.new_page()

        for svg_path in svg_files:
            svg_text = svg_path.read_text(encoding="utf-8")
            svg_text = inline_image_refs(svg_text)
            html = f"""<!DOCTYPE html><html><head><meta charset="utf-8">
<style>
  html,body{{margin:0;padding:0;background:#fff;}}
  body{{width:{RW}px;height:{RH}px;overflow:hidden;}}
  svg{{display:block;width:{RW}px;height:{RH}px;}}
</style>
</head><body>{svg_text}</body></html>"""
            await page.set_content(html)
            await page.wait_for_load_state("networkidle")
            # 等字体就绪
            await page.evaluate("document.fonts ? document.fonts.ready : null")
            png_path = PNG_DIR / (svg_path.stem + ".png")
            await page.screenshot(path=str(png_path), full_page=False, type="png",
                                  clip={"x": 0, "y": 0, "width": RW, "height": RH})
            kb = png_path.stat().st_size / 1024
            print(f"  {svg_path.name} -> {png_path.name}  {kb:.0f} KB")

        await browser.close()


def build_pptx():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    BLANK = prs.slide_layouts[6]

    pngs = sorted(PNG_DIR.glob("*.png"))
    print(f"\nBuilding PPTX v{VERSION} with {len(pngs)} slides")
    for png in pngs:
        slide = prs.slides.add_slide(BLANK)
        slide.shapes.add_picture(str(png), 0, 0, width=prs.slide_width, height=prs.slide_height)
        print(f"  + {png.name}")

    prs.save(str(PPTX_OUT))
    # 同步 latest 副本
    shutil.copyfile(PPTX_OUT, PPTX_LATEST)
    if PNG_LATEST.exists():
        shutil.rmtree(PNG_LATEST)
    shutil.copytree(PNG_DIR, PNG_LATEST)

    kb = PPTX_OUT.stat().st_size / 1024
    print(f"\nSaved: {PPTX_OUT}  ({kb:.0f} KB)")
    print(f"  -> latest: {PPTX_LATEST.name}  +  {PNG_LATEST.name}/")


async def main():
    await render_svgs()
    build_pptx()


if __name__ == "__main__":
    asyncio.run(main())

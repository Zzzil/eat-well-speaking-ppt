"""Build PPTX with timestamped version tag.

变更：v10/v11 这种手动序号容易乱（覆盖、命名不一致、找不到上一版）。
改成：每次 build 输出 v{N}_说课课件.pptx + 同步归档到 _archive/。
最新版同时复制为 latest_说课课件.pptx 作为稳定入口。

输出文件：
  03_输出/
    v{N}_说课课件.pptx        # 当次版本（不可覆盖，按时间累加）
    latest_说课课件.pptx       # 始终指向最新版本（覆盖）
    v{N}_render_png/          # 当次渲染产物
    _archive/
      v{N}_说课课件.pptx       # 同时归档一份
      v{N}_changelog.md        # 单行说明
"""
import asyncio
import base64
import re
import shutil
from datetime import datetime
from pathlib import Path

from playwright.async_api import async_playwright
from pptx import Presentation
from pptx.util import Inches

PROJ = Path(r"C:\Users\Oo\Desktop\zzz\说课\projects\eat_well_speaking_ppt169_20260522")
SVG_DIR = PROJ / "svg_final"
IMG_DIR = PROJ / "images"
OUT_DIR = Path(r"C:\Users\Oo\Desktop\zzz\说课\03_输出")
ARCHIVE_DIR = OUT_DIR / "_archive"
ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)


def next_version() -> int:
    """扫描 03_输出/ 和 _archive/ 找出现有最大 v 号 + 1"""
    pattern = re.compile(r"^v(\d+)_说课课件\.pptx$")
    versions = []
    for d in [OUT_DIR, ARCHIVE_DIR]:
        for f in d.glob("v*_说课课件.pptx"):
            m = pattern.match(f.name)
            if m:
                versions.append(int(m.group(1)))
    return (max(versions) + 1) if versions else 1


VERSION = next_version()
PNG_DIR = OUT_DIR / f"v{VERSION}_render_png"
PNG_DIR.mkdir(parents=True, exist_ok=True)
PPTX_OUT = OUT_DIR / f"v{VERSION}_说课课件.pptx"
PPTX_LATEST = OUT_DIR / "latest_说课课件.pptx"
PPTX_ARCHIVE = ARCHIVE_DIR / f"v{VERSION}_说课课件.pptx"
CHANGELOG = ARCHIVE_DIR / f"v{VERSION}_changelog.md"

# 渲染分辨率: 1280x720 viewBox → 2x scale = 2560x1440
SCALE = 2
W, H = 1280, 720
RW, RH = W * SCALE, H * SCALE


def inline_image_refs(svg_text: str) -> str:
    """Replace href="../images/xxx.png" with base64 data URI."""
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
    print(f"\nBuilding PPTX with {len(pngs)} slides")
    for png in pngs:
        slide = prs.slides.add_slide(BLANK)
        slide.shapes.add_picture(str(png), 0, 0,
                                 width=prs.slide_width, height=prs.slide_height)

    prs.save(str(PPTX_OUT))
    kb = PPTX_OUT.stat().st_size / 1024
    print(f"\nSaved: {PPTX_OUT}  ({kb:.0f} KB)")

    # 归档 + latest 别名
    shutil.copy2(PPTX_OUT, PPTX_ARCHIVE)
    shutil.copy2(PPTX_OUT, PPTX_LATEST)
    print(f"Archived: {PPTX_ARCHIVE}")
    print(f"Latest:   {PPTX_LATEST}")

    # 写 changelog
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    changelog_text = (
        f"# v{VERSION} · {timestamp}\n\n"
        f"- PPTX: `v{VERSION}_说课课件.pptx`\n"
        f"- 渲染源: `svg_final/` 16 张 SVG\n"
        f"- PNG 中间产物: `v{VERSION}_render_png/`\n"
    )
    CHANGELOG.write_text(changelog_text, encoding="utf-8")
    print(f"Changelog: {CHANGELOG}")


async def main():
    print(f"=== Build v{VERSION} ===\n")
    await render_svgs()
    build_pptx()
    print(f"\n=== Done v{VERSION} ===")


if __name__ == "__main__":
    asyncio.run(main())

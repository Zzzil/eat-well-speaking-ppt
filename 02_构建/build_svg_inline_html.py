"""把 16 张 SVG 内联成一个 HTML 文件预览。
SVG 用 finalize_svg 后的产物（svg_final/），图标已嵌入、图片已 base64 化。

版本号通过 _version.current_version() 读取（不递增），与最近一次 PPTX build 同步。

输出：
  03_输出/latest_preview.html        # 始终最新版（覆盖）
  03_输出/_archive/v{N}_preview.html # 当次版本归档（与 PPTX 版本号同步）
"""
import os
import re
import base64
import sys
from pathlib import Path

# 共享版本号模块
sys.path.insert(0, str(Path(__file__).parent))
from _version import current_version, ARCHIVE_DIR

PROJ = Path(r"C:\Users\Oo\Desktop\zzz\说课\projects\eat_well_speaking_ppt169_20260522")
SVG_DIR = PROJ / "svg_final"  # finalize 后的 SVG（图标和图片已嵌入）
IMG_DIR = PROJ / "images"
OUT_DIR = Path(r"C:\Users\Oo\Desktop\zzz\说课\03_输出")
ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)
LATEST = OUT_DIR / "latest_preview.html"


VERSION = current_version()
ARCHIVED = ARCHIVE_DIR / f"v{VERSION}_preview.html"

# 如果 svg_final 不存在/空，回退到 svg_output
if not SVG_DIR.exists() or not list(SVG_DIR.glob("*.svg")):
    SVG_DIR = PROJ / "svg_output"

# 标题映射
slide_titles = {
    1: "封面 · Eat Well",
    2: "PART 01 · 整体设计思路",
    3: "PART 01 · 语篇研读 What/Why/How",
    4: "PART 02 · 学情分析",
    5: "PART 03 · 教学目标 · 核心素养四维",
    6: "PART 03 · 教学重点 · 教学难点",
    7: "PART 04 · 教学过程 · 整体框架",
    8: "PART 04 · Step 1 Leading in",
    9: "PART 04 · Step 2 Pre-reading",
    10: "PART 04 · Step 3a Fast reading",
    11: "PART 04 · Step 3b Careful Para 2",
    12: "PART 04 · Step 3c Para 3 & 4 + Retell",
    13: "PART 04 · Step 3d Para 5 + Deep thinking",
    14: "PART 04 · Step 4 Post-reading",
    15: "PART 05 · 教学评价 + 板书设计",
    16: "Thank You",
}


def inline_image_refs(svg_text, base_dir):
    """把 svg 里 href="../images/xxx.png" 这种引用替换为 base64 data URI"""
    # base_dir 是 SVG 文件路径（如 .../svg_final/08_xxx.svg）
    # ../images/foo.png 相对于 svg 所在目录 → svg_final 的兄弟目录 images/
    svg_parent = base_dir.parent  # .../svg_final/

    def replace(match):
        attr = match.group(1)  # href / xlink:href
        path = match.group(2)
        # 解析相对路径
        if path.startswith("../images/"):
            full = svg_parent.parent / "images" / path[len("../images/"):]
        elif path.startswith("images/"):
            full = svg_parent.parent / path
        elif Path(path).is_absolute():
            full = Path(path)
        else:
            return match.group(0)
        if not full.exists():
            print(f"  warn: image not found: {full}")
            return match.group(0)
        ext = full.suffix.lower().lstrip(".")
        mime = {"png": "png", "jpg": "jpeg", "jpeg": "jpeg",
                "gif": "gif", "webp": "webp", "svg": "svg+xml"}.get(ext, "png")
        with open(full, "rb") as f:
            data = base64.b64encode(f.read()).decode("ascii")
        return f'{attr}="data:image/{mime};base64,{data}"'

    pattern = r'(href|xlink:href)="([^"]+\.(?:png|jpg|jpeg|gif|webp))"'
    return re.sub(pattern, replace, svg_text, flags=re.IGNORECASE)


def load_svg(svg_path):
    """读 SVG，把内嵌外部图片转 base64，返回干净的 <svg>...</svg>"""
    text = svg_path.read_text(encoding="utf-8")
    # 移除 <?xml ?> 声明（HTML 里不需要）
    text = re.sub(r"<\?xml[^?]*\?>\s*", "", text)
    # 内联图片
    text = inline_image_refs(text, svg_path)
    return text


# 按文件名前缀的两位数字排序读取
svg_files = sorted(SVG_DIR.glob("*.svg"))
print(f"Loading {len(svg_files)} SVGs from {SVG_DIR}")
slide_data = []
for svg_path in svg_files:
    m = re.match(r"^(\d{2})_", svg_path.name)
    if not m:
        continue
    idx = int(m.group(1))
    title = slide_titles.get(idx, svg_path.stem)
    print(f"  {idx:2d}: {svg_path.name}")
    svg_inline = load_svg(svg_path)
    slide_data.append((idx, title, svg_inline, svg_path.name))

slide_data.sort()

# 拼装 HTML
sections = []
for idx, title, svg_inline, fname in slide_data:
    sections.append(f"""
    <section class="slide" id="s{idx}">
      <div class="slide-meta">
        <span class="num">{idx:02d} / {len(slide_data)}</span>
        <h2>{title}</h2>
        <span class="src">{fname}</span>
      </div>
      <div class="slide-canvas">
        {svg_inline}
      </div>
    </section>""")

nav_html = "\n".join(
    f'      <a href="#s{idx}" class="nav-item">'
    f'<span class="dot"></span>'
    f'<span class="nav-num">{idx:02d}</span>'
    f'<span class="nav-text">{title}</span></a>'
    for idx, title, _, _ in slide_data)

html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>Eat Well 说课课件 · SVG 内联预览</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
  * {{ box-sizing: border-box; }}
  :root {{
    --tomato: #E24A33; --tomato-d: #A8331C;
    --orange: #FF8C42; --butter: #FFC84D;
    --cream: #FFF7E9; --cream-d: #FCE9C9;
    --navy: #294266; --pink: #FFA89E; --teal: #29A8A0;
    --charcoal: #333; --grey: #777;
  }}
  html, body {{ margin: 0; background: var(--cream); color: var(--charcoal);
    font-family: "PingFang SC", "Microsoft YaHei", "Helvetica Neue", sans-serif; }}
  body {{ display: flex; min-height: 100vh; }}
  aside {{ width: 320px; flex-shrink: 0; background: var(--navy);
    color: white; position: sticky; top: 0; height: 100vh; overflow-y: auto;
    padding: 24px 0; }}
  aside header {{ padding: 0 24px 18px;
    border-bottom: 1px solid rgba(255,255,255,.12); }}
  aside h1 {{ font-size: 22px; margin: 0 0 4px; color: white;
    font-family: Georgia, serif; }}
  aside .sub {{ font-size: 11px; color: var(--butter); letter-spacing: 1px; }}
  aside .meta {{ font-size: 11px; color: rgba(255,255,255,.6);
    margin-top: 12px; line-height: 1.6; }}
  nav {{ padding: 14px 0; }}
  .nav-item {{ display: flex; align-items: center; padding: 10px 24px;
    color: rgba(255,255,255,.78); text-decoration: none; font-size: 13px;
    border-left: 3px solid transparent; transition: all .15s; gap: 10px; }}
  .nav-item:hover {{ background: rgba(255,255,255,.06); color: white; }}
  .nav-item.active {{ background: rgba(255,200,77,.12);
    border-left-color: var(--butter); color: white; }}
  .nav-item .dot {{ width: 6px; height: 6px; border-radius: 50%;
    background: var(--orange); flex-shrink: 0; }}
  .nav-item.active .dot {{ background: var(--butter); }}
  .nav-num {{ font-family: Georgia, serif; color: var(--butter);
    font-size: 11px; font-weight: bold; min-width: 20px; }}
  .nav-text {{ flex: 1; }}

  main {{ flex: 1; padding: 32px 48px 80px; max-width: calc(100vw - 320px); }}
  .hero {{ background: linear-gradient(135deg, var(--tomato), var(--orange));
    color: white; padding: 32px; border-radius: 16px; margin-bottom: 28px;
    box-shadow: 0 8px 24px rgba(226,74,51,.18); }}
  .hero h1 {{ font-family: Georgia, serif; font-size: 38px; margin: 0 0 8px; }}
  .hero p {{ margin: 0; opacity: .92; font-size: 15px; line-height: 1.6; }}
  .hero .badge {{ display: inline-block; background: var(--butter);
    color: var(--tomato-d); padding: 3px 10px; border-radius: 4px;
    font-size: 11px; font-weight: bold; letter-spacing: .5px; margin-bottom: 14px; }}

  .slide {{ margin-bottom: 36px; background: white;
    border-radius: 12px; overflow: hidden;
    box-shadow: 0 4px 14px rgba(41,66,102,.08);
    transition: transform .2s; }}
  .slide:hover {{ transform: translateY(-2px);
    box-shadow: 0 8px 28px rgba(41,66,102,.14); }}
  .slide-meta {{ display: flex; align-items: center; padding: 14px 20px;
    border-bottom: 2px solid var(--cream-d); gap: 14px; }}
  .slide-meta .num {{ background: var(--tomato); color: white;
    padding: 4px 10px; border-radius: 4px; font-family: Georgia, serif;
    font-size: 13px; font-weight: bold; }}
  .slide-meta h2 {{ margin: 0; font-size: 17px; color: var(--navy); flex: 1; }}
  .slide-meta .src {{ font-family: Consolas, monospace;
    font-size: 11px; color: var(--grey); }}
  .slide-canvas {{ background: var(--cream); padding: 14px;
    display: flex; justify-content: center; }}
  /* 内联 SVG 自适应宽度 + 保持原始 16:9 比例 */
  .slide-canvas svg {{ width: 100%; height: auto; max-width: 1280px;
    display: block; border-radius: 6px;
    box-shadow: 0 2px 8px rgba(0,0,0,.08); }}

  footer {{ text-align: center; color: var(--grey); padding: 24px 0;
    font-size: 12px; border-top: 1px solid var(--cream-d); margin-top: 40px; }}

  @media (max-width: 900px) {{
    body {{ flex-direction: column; }}
    aside {{ width: 100%; height: auto; position: relative; max-height: 240px; }}
    main {{ padding: 20px; max-width: 100%; }}
    .hero h1 {{ font-size: 28px; }}
  }}
</style>
</head>
<body>
  <aside>
    <header>
      <h1>Eat Well</h1>
      <div class="sub">SPEAKING LESSON · v{VERSION} · INLINE SVG</div>
      <div class="meta">
        人教版七下 Unit 4 · Section B 1a-1d<br>
        莲河中学 · 蔡燕慧<br>
        共 {len(slide_data)} 张 · SVG 矢量内联（缩放无损）
      </div>
    </header>
    <nav>
{nav_html}
    </nav>
  </aside>
  <main>
    <div class="hero">
      <span class="badge">v{VERSION} · SVG 矢量内联预览</span>
      <h1>说课课件 · Eat Well</h1>
      <p>每张幻灯片直接以 SVG 矢量形式渲染在页面里 · 缩放清晰 · 文字 / 形状 / 图标全部可在浏览器中检查</p>
    </div>

{''.join(sections)}

    <footer>
      共 {len(slide_data)} 张 SVG 直接内联 · 浏览器矢量渲染<br>
      原始 SVG：<code>{SVG_DIR.relative_to(Path(r'C:\\Users\\Oo\\Desktop\\zzz\\说课'))}</code><br>
      可编辑 PPTX：<code>03_输出/latest_说课课件.pptx</code>（最新版） · <code>v{VERSION}_说课课件.pptx</code>（本次版本）
    </footer>
  </main>
  <script>
    const obs = new IntersectionObserver((entries) => {{
      entries.forEach(e => {{
        const id = e.target.id;
        const link = document.querySelector(`.nav-item[href="#${{id}}"]`);
        if (e.isIntersecting && link) {{
          document.querySelectorAll('.nav-item.active').forEach(a =>
            a.classList.remove('active'));
          link.classList.add('active');
        }}
      }});
    }}, {{ rootMargin: '-20% 0px -60% 0px' }});
    document.querySelectorAll('section.slide').forEach(s => obs.observe(s));
  </script>
</body>
</html>
"""

LATEST.write_text(html, encoding="utf-8")
ARCHIVED.write_text(html, encoding="utf-8")
size_kb = LATEST.stat().st_size / 1024
print(f"\nHTML written:")
print(f"  Latest:   {LATEST}")
print(f"  Archived: {ARCHIVED}")
print(f"Size: {size_kb:.1f} KB · matched to PPTX v{VERSION}")

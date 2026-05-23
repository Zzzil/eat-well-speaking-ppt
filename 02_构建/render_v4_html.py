"""Render v4 PPTX → PNG and create HTML preview."""
import os, math
import win32com.client
from PIL import Image

BASE = r"C:\Users\Oo\Desktop\zzz\说课"
SRC = os.path.join(BASE, "03_输出", "v4_说课课件.pptx")
PNG_DIR = os.path.join(BASE, "03_输出", "v4_qa_png")
HTML_PATH = os.path.join(BASE, "03_输出", "v4_preview.html")
os.makedirs(PNG_DIR, exist_ok=True)

ppt = win32com.client.DispatchEx("PowerPoint.Application")
ppt.Visible = 1
try:
    pres = ppt.Presentations.Open(SRC, WithWindow=False)
    n = pres.Slides.Count
    print(f"Rendering {n} slides…")
    for i in range(1, n + 1):
        out = os.path.join(PNG_DIR, f"slide{i:02d}.png")
        pres.Slides(i).Export(out, "PNG", 1920, 1080)
    pres.Close()
finally:
    ppt.Quit()

# Convert each PNG → JPG (smaller, embeddable)
files = sorted(f for f in os.listdir(PNG_DIR) if f.endswith(".png"))
jpg_files = []
for f in files:
    im = Image.open(os.path.join(PNG_DIR, f)).convert("RGB")
    im.thumbnail((1600, 900), Image.LANCZOS)
    out = f.replace(".png", ".jpg")
    im.save(os.path.join(PNG_DIR, out), "JPEG", quality=88, optimize=True)
    jpg_files.append(out)

slide_titles = [
    "封面 · Eat Well",                # 1
    "目录",                          # 2
    "PART 01 · 教材及教法",            # 3
    "教材分析 · What/Why/How",         # 4
    "教法学法",                      # 5
    "PART 02 · 学情分析",              # 6
    "学情分析 · 已有/困难/策略",       # 7
    "PART 03 · 教学目标",              # 8
    "教学目标 · 核心素养四维",         # 9
    "教学重难点",                    # 10
    "PART 04 · 教学过程",              # 11
    "教学过程 · 整体框架",             # 12
    "Step 1 · Leading-in",            # 13
    "Step 2 · Pre-reading",           # 14
    "Step 3 · While-reading",         # 15
    "Step 4 · Post-reading",          # 16
    "教学评价 · 教-学-评一体化",       # 17
    "PART 05 · 教学反思",              # 18
    "板书设计 · 汉堡分层",             # 19
    "教学反思 · 亮点/不足/改进",       # 20
    "Thank You",                      # 21
]
assert len(slide_titles) == len(jpg_files), \
    f"title count {len(slide_titles)} != slide count {len(jpg_files)}"

slides_html = []
for i, (jpg, title) in enumerate(zip(jpg_files, slide_titles), 1):
    rel = f"v4_qa_png/{jpg}"
    slides_html.append(f"""
    <section class="slide" id="s{i}">
      <div class="slide-meta">
        <span class="num">{i:02d} / {len(jpg_files)}</span>
        <h2>{title}</h2>
      </div>
      <div class="slide-img">
        <img loading="lazy" src="{rel}" alt="Slide {i} — {title}">
      </div>
    </section>""")

nav_html = "\n".join(
    f'      <a href="#s{i}" class="nav-item"><span class="dot"></span>'
    f'<span class="nav-num">{i:02d}</span><span class="nav-text">{t}</span></a>'
    for i, t in enumerate(slide_titles, 1))

html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>Eat Well 说课课件 · v4 预览</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
  * {{ box-sizing: border-box; }}
  :root {{
    --tomato:   #E24A33;
    --tomato-d: #A8331C;
    --orange:   #FF8C42;
    --butter:   #FFC84D;
    --cream:    #FFF7E9;
    --cream-d:  #FCE9C9;
    --navy:     #294266;
    --pink:     #FFA89E;
    --teal:     #29A8A0;
    --charcoal: #333;
    --grey:     #777;
  }}
  html, body {{ margin: 0; background: var(--cream); color: var(--charcoal);
    font-family: "PingFang SC", "Microsoft YaHei", "Helvetica Neue", sans-serif; }}
  body {{ display: flex; min-height: 100vh; }}

  aside {{ width: 300px; flex-shrink: 0; background: var(--navy);
    color: white; position: sticky; top: 0; height: 100vh; overflow-y: auto;
    padding: 24px 0; }}
  aside header {{ padding: 0 24px 18px; border-bottom: 1px solid rgba(255,255,255,.12); }}
  aside h1 {{ font-size: 22px; margin: 0 0 4px; color: white;
    font-family: Georgia, serif; }}
  aside .sub {{ font-size: 11px; color: var(--butter); letter-spacing: 1px; }}
  aside .meta {{ font-size: 11px; color: rgba(255,255,255,.6); margin-top: 12px; line-height: 1.6; }}
  nav {{ padding: 14px 0; }}
  .nav-item {{ display: flex; align-items: center; padding: 9px 24px;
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

  main {{ flex: 1; padding: 32px 48px 80px; max-width: calc(100vw - 300px); }}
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
    box-shadow: 0 4px 14px rgba(41,66,102,.08); transition: transform .2s; }}
  .slide:hover {{ transform: translateY(-2px); box-shadow: 0 8px 28px rgba(41,66,102,.14); }}
  .slide-meta {{ display: flex; align-items: center; padding: 14px 20px;
    border-bottom: 2px solid var(--cream-d); gap: 14px; }}
  .slide-meta .num {{ background: var(--tomato); color: white;
    padding: 4px 10px; border-radius: 4px; font-family: Georgia, serif;
    font-size: 13px; font-weight: bold; }}
  .slide-meta h2 {{ margin: 0; font-size: 17px; color: var(--navy); }}
  .slide-img {{ background: var(--cream); padding: 14px; }}
  .slide-img img {{ width: 100%; height: auto; display: block;
    border-radius: 6px; box-shadow: 0 2px 8px rgba(0,0,0,.08); }}

  footer {{ text-align: center; color: var(--grey); padding: 24px 0;
    font-size: 12px; border-top: 1px solid var(--cream-d); margin-top: 40px; }}

  @media (max-width: 900px) {{
    body {{ flex-direction: column; }}
    aside {{ width: 100%; height: auto; position: relative;
      max-height: 240px; }}
    main {{ padding: 20px; max-width: 100%; }}
    .hero h1 {{ font-size: 28px; }}
  }}
</style>
</head>
<body>
  <aside>
    <header>
      <h1>Eat Well</h1>
      <div class="sub">SPEAKING LESSON · v4</div>
      <div class="meta">
        人教版七下 Unit 4 · Section B 1a-1d<br>
        莲河中学 · 蔡燕慧<br>
        共 {len(jpg_files)} 张 · 5 PART 结构
      </div>
    </header>
    <nav>
{nav_html}
    </nav>
  </aside>

  <main>
    <div class="hero">
      <span class="badge">v4 · 5 PART 结构 · 字号放大版</span>
      <h1>说课课件 · Eat Well</h1>
      <p>对照参考说课结构重构 · PART 01-05 完整框架 · 重点突出教学目标 / 教学流程与设计意图 / 教学评价</p>
    </div>

{''.join(slides_html)}

    <footer>
      共 {len(jpg_files)} 张 · 已用 PowerPoint 渲染 · 1600×900 JPG 预览<br>
      原文件位于 <code>03_输出/v4_说课课件.pptx</code>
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

with open(HTML_PATH, "w", encoding="utf-8") as f:
    f.write(html)
print(f"HTML: {HTML_PATH}")

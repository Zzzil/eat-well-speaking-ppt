"""Build 说课 PPT v4 — 食物主题英语阅读课说课
Topic: Unit 4 Eat Well Section B 1a-1d (莲河中学 蔡燕慧 教学设计)
对照参考说课 PDF 重构为 5 PART 结构（教材教法 / 学情 / 教学目标 / 教学过程 / 教学反思），
字号整体放大 ~30%，重点突出教学目标 / 教学流程与设计意图 / 教学评价
"""
import os
import math
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

BASE = r"C:\Users\Oo\Desktop\zzz\说课"
READING_DIR = os.path.join(BASE, "01_阅读课截图")
OUT_PATH = os.path.join(BASE, "03_输出", "v4_说课课件.pptx")

# ===== 食物主题暖色调色板 =====
PRIMARY = RGBColor(0xE2, 0x4A, 0x33)        # tomato red 番茄红 (主)
PRIMARY_DARK = RGBColor(0xA8, 0x33, 0x21)   # 深番茄
ORANGE = RGBColor(0xFF, 0x8C, 0x42)         # sun orange 阳光橙
BUTTER = RGBColor(0xFF, 0xC8, 0x4D)         # butter yellow 黄油黄
CREAM = RGBColor(0xFF, 0xF7, 0xE9)          # warm cream bg
CREAM_DARK = RGBColor(0xFC, 0xE9, 0xC9)
NAVY = RGBColor(0x29, 0x42, 0x66)           # deep navy 深蓝
NAVY_LIGHT = RGBColor(0x46, 0x6A, 0x96)
TEAL = RGBColor(0x29, 0xA8, 0xA0)           # mint-teal accent
PINK = RGBColor(0xFF, 0xA8, 0x9E)           # soft strawberry pink
CHARCOAL = RGBColor(0x33, 0x33, 0x33)
GREY = RGBColor(0x77, 0x77, 0x77)
LIGHT_GREY = RGBColor(0xE8, 0xE2, 0xD4)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# ====== Backwards-compat aliases used throughout the file ======
# v1 used 4 accent slots; we remap them to warm food palette so no v1 line
# refers to a green color anymore. Each visual role keeps its identity:
#   PRIMARY (was forest green)  -> tomato red
#   MOSS    (was moss green)    -> teal (cool-side accent for variety)
#   GOLD    (was warm gold)     -> butter yellow (kept warm)
#   CORAL   (was coral)         -> orange  (food / energy)
MOSS = TEAL
GOLD = BUTTER
CORAL = ORANGE

FONT_TITLE_CN = "微软雅黑"
FONT_TITLE_EN = "Georgia"
FONT_BODY_CN = "微软雅黑"
FONT_BODY_EN = "Calibri"

# ===== Setup presentation 16:9 =====
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]


# ===== helpers =====
def add_rect(slide, x, y, w, h, fill, line=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(0.5)
    s.shadow.inherit = False
    return s


def add_round(slide, x, y, w, h, fill, line=None, corner=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(0.75)
    s.shadow.inherit = False
    return s


def add_oval(slide, x, y, w, h, fill, line=None):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(0.75)
    s.shadow.inherit = False
    return s


def add_text(slide, x, y, w, h, text, *, size=17, bold=False, italic=False,
             color=CHARCOAL, font=FONT_BODY_CN, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(2)
    tf.margin_right = Pt(2)
    tf.margin_top = Pt(2)
    tf.margin_bottom = Pt(2)
    tf.vertical_anchor = anchor
    if isinstance(text, str):
        lines = [text]
    else:
        lines = text
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = line
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
    return tb


def bg_cream(slide):
    add_rect(slide, 0, 0, SW, SH, CREAM)


# ===================================================================
#  Food-themed decorative icons (vector built from primitives only —
#  pure shapes, no external images, so they always render).
# ===================================================================
def food_apple(slide, cx, cy, size, body=PRIMARY, leaf=ORANGE,
               stem=NAVY):
    """Apple at center (cx, cy) with overall diameter = size (in inches)."""
    s = Inches(size)
    half = Inches(size / 2)
    # body (full circle)
    add_oval(slide, Inches(cx - size / 2), Inches(cy - size / 2 + size * 0.05),
             s, s, body)
    # highlight
    add_oval(slide, Inches(cx - size * 0.30), Inches(cy - size * 0.25),
             Inches(size * 0.18), Inches(size * 0.18),
             RGBColor(0xFF, 0xC4, 0xB7))
    # stem (small rect)
    add_rect(slide, Inches(cx - size * 0.04), Inches(cy - size * 0.55),
             Inches(size * 0.08), Inches(size * 0.18), stem)
    # leaf — small ellipse
    add_oval(slide, Inches(cx + size * 0.02), Inches(cy - size * 0.62),
             Inches(size * 0.32), Inches(size * 0.18), leaf)


def food_donut(slide, cx, cy, size, body=PINK, sprinkle=BUTTER):
    """Donut: outer ring + inner hole + sprinkle dots."""
    s = Inches(size)
    add_oval(slide, Inches(cx - size / 2), Inches(cy - size / 2),
             s, s, body)
    # hole
    add_oval(slide, Inches(cx - size * 0.18), Inches(cy - size * 0.18),
             Inches(size * 0.36), Inches(size * 0.36), CREAM)
    # sprinkles
    sp_positions = [(-0.30, -0.10), (-0.05, -0.30),
                    (0.20, -0.20), (0.30, 0.05),
                    (0.05, 0.28), (-0.25, 0.20)]
    for dx, dy in sp_positions:
        add_oval(slide, Inches(cx + size * dx),
                 Inches(cy + size * dy),
                 Inches(size * 0.10), Inches(size * 0.05), sprinkle)


def food_burger(slide, cx, cy, size, top_bun=BUTTER, lettuce=ORANGE,
                meat=PRIMARY_DARK, bottom_bun=BUTTER):
    """Burger stack."""
    w = Inches(size)
    layer = Inches(size * 0.22)
    # top bun (rounded)
    add_round(slide, Inches(cx - size / 2), Inches(cy - size * 0.5),
              w, Inches(size * 0.32), top_bun)
    # lettuce
    add_rect(slide, Inches(cx - size / 2 + size * 0.02),
             Inches(cy - size * 0.18), Inches(size * 0.96),
             Inches(size * 0.10), lettuce)
    # meat
    add_round(slide, Inches(cx - size / 2 + size * 0.02),
              Inches(cy - size * 0.06), Inches(size * 0.96),
              Inches(size * 0.20), meat)
    # bottom bun
    add_round(slide, Inches(cx - size / 2), Inches(cy + size * 0.18),
              w, Inches(size * 0.30), bottom_bun)


def food_cherry(slide, cx, cy, size, fruit=PRIMARY, stem=NAVY):
    """Two cherries with stems."""
    add_oval(slide, Inches(cx - size * 0.55), Inches(cy + size * 0.05),
             Inches(size * 0.40), Inches(size * 0.40), fruit)
    add_oval(slide, Inches(cx + size * 0.10), Inches(cy + size * 0.0),
             Inches(size * 0.40), Inches(size * 0.40), fruit)
    # stems
    add_rect(slide, Inches(cx - size * 0.30), Inches(cy - size * 0.40),
             Inches(size * 0.04), Inches(size * 0.45), stem)
    add_rect(slide, Inches(cx + size * 0.28), Inches(cy - size * 0.40),
             Inches(size * 0.04), Inches(size * 0.45), stem)


def food_carrot(slide, cx, cy, size, body=ORANGE, top=TEAL):
    """Carrot — triangle approximated by ISOSCELES_TRIANGLE rotated."""
    s = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE,
                               Inches(cx - size * 0.35),
                               Inches(cy - size * 0.20),
                               Inches(size * 0.70),
                               Inches(size * 0.85))
    s.fill.solid()
    s.fill.fore_color.rgb = body
    s.line.fill.background()
    s.shadow.inherit = False
    # rotate so it points down
    s.rotation = 180
    # leaves: 3 small triangles
    for dx in [-0.18, 0.0, 0.18]:
        leaf = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE,
                                      Inches(cx + size * dx - size * 0.10),
                                      Inches(cy - size * 0.50),
                                      Inches(size * 0.20),
                                      Inches(size * 0.30))
        leaf.fill.solid()
        leaf.fill.fore_color.rgb = top
        leaf.line.fill.background()
        leaf.shadow.inherit = False


def food_dot_pattern(slide, cx, cy, w, h, color, count=12):
    """Scattered tiny dots within a rectangle to add texture."""
    import random
    rng = random.Random(hash((cx, cy, w, h, count)) & 0xFFFFFFFF)
    for _ in range(count):
        dx = rng.uniform(0, w)
        dy = rng.uniform(0, h)
        sz = rng.uniform(0.06, 0.14)
        add_oval(slide, Inches(cx + dx), Inches(cy + dy),
                 Inches(sz), Inches(sz), color)


def page_footer(slide, idx, total, section=""):
    # Footer bar
    add_rect(slide, 0, Inches(7.05), SW, Inches(0.45), PRIMARY_DARK)
    add_text(slide, Inches(0.4), Inches(7.08), Inches(7), Inches(0.4),
             "说课课件 · Unit 4 Eat Well · Section B 1a-1d  |  莲河中学",
             size=15, color=WHITE, anchor=MSO_ANCHOR.MIDDLE, font=FONT_BODY_CN)
    if section:
        add_text(slide, Inches(7.5), Inches(7.08), Inches(3.5), Inches(0.4),
                 section, size=15, color=GOLD, anchor=MSO_ANCHOR.MIDDLE,
                 align=PP_ALIGN.RIGHT, font=FONT_BODY_CN, italic=True)
    add_text(slide, Inches(11.4), Inches(7.08), Inches(1.6), Inches(0.4),
             f"{idx} / {total}", size=15, color=WHITE,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, font=FONT_BODY_EN)


def page_header(slide, cn_title, en_title=None, section_idx=None):
    """页头 — 紧凑版（高度只占 0~1.4in），让正文从 y=1.45 起即可。"""
    if section_idx is not None:
        # 左侧 PART · 0X 标签
        add_round(slide, Inches(0.55), Inches(0.50), Inches(1.45),
                  Inches(0.55), GOLD)
        add_text(slide, Inches(0.55), Inches(0.50), Inches(1.45),
                 Inches(0.55), f"PART · 0{section_idx}",
                 size=14, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        # 主标题 — 与 PART 标签同行
        add_text(slide, Inches(2.15), Inches(0.40), Inches(9.0),
                 Inches(0.65), cn_title, size=26, bold=True,
                 color=PRIMARY_DARK, font=FONT_TITLE_CN,
                 anchor=MSO_ANCHOR.MIDDLE)
        if en_title:
            add_text(slide, Inches(2.15), Inches(1.00), Inches(9.0),
                     Inches(0.30), en_title, size=12, italic=True,
                     color=GREY, font=FONT_TITLE_EN,
                     anchor=MSO_ANCHOR.MIDDLE)
    else:
        add_text(slide, Inches(0.55), Inches(0.45), Inches(11.4),
                 Inches(0.55), cn_title, size=26, bold=True,
                 color=PRIMARY_DARK, font=FONT_TITLE_CN,
                 anchor=MSO_ANCHOR.MIDDLE)
        if en_title:
            add_text(slide, Inches(0.55), Inches(1.00), Inches(11.4),
                     Inches(0.30), en_title, size=12, italic=True,
                     color=GREY, font=FONT_TITLE_EN,
                     anchor=MSO_ANCHOR.MIDDLE)
    # 标题下分隔线
    add_rect(slide, Inches(0.55), Inches(1.32), Inches(0.8),
             Inches(0.05), GOLD)
    # 装饰圆点行（右上）
    for i, c in enumerate([PRIMARY, ORANGE, BUTTER, PINK, TEAL]):
        add_oval(slide, Inches(11.5 + i * 0.30), Inches(0.65),
                 Inches(0.20), Inches(0.20), c)


# =========================================================
#  Slide 1 — Cover
# =========================================================
def slide_cover():
    slide = prs.slides.add_slide(BLANK)
    # full-bleed warm split: navy left, cream right
    add_rect(slide, 0, 0, SW, SH, NAVY)
    # right cream panel
    add_rect(slide, Inches(7.6), 0, SW - Inches(7.6), SH, CREAM)
    # decorative warm circles on left (food bokeh feel)
    add_oval(slide, Inches(-1.5), Inches(-1.5), Inches(4), Inches(4),
             PRIMARY)
    add_oval(slide, Inches(5.0), Inches(5.5), Inches(2.5), Inches(2.5),
             BUTTER)
    add_oval(slide, Inches(0.5), Inches(5.5), Inches(1.2), Inches(1.2),
             ORANGE)
    add_oval(slide, Inches(6.6), Inches(0.3), Inches(0.7), Inches(0.7),
             PINK)

    # Top brand strip
    add_text(slide, Inches(0.6), Inches(0.5), Inches(6), Inches(0.4),
             "PRESENTATION · ENGLISH READING LESSON",
             size=14, color=BUTTER, font=FONT_TITLE_EN, italic=True)
    # Big title
    add_text(slide, Inches(0.6), Inches(1.4), Inches(7), Inches(1.2),
             "Eat Well", size=72, bold=True, color=WHITE,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(0.6), Inches(2.65), Inches(7), Inches(0.6),
             "—— 健康饮食 主题 阅读课 说课",
             size=30, color=WHITE, font=FONT_TITLE_CN, bold=False)
    # subtitle line
    add_rect(slide, Inches(0.6), Inches(3.5), Inches(0.6), Inches(0.04),
             BUTTER)
    add_text(slide, Inches(0.6), Inches(3.65), Inches(7), Inches(0.5),
             "人教版 七年级下册  Unit 4 Eat Well  Section B 1a-1d",
             size=18, color=CREAM_DARK, font=FONT_BODY_CN)
    add_text(slide, Inches(0.6), Inches(4.15), Inches(7), Inches(0.4),
             "Reading: A Healthy Helper Wanted",
             size=17, italic=True, color=BUTTER, font=FONT_BODY_EN)

    # Food icon row at bottom of left panel — adds a friendly, edible vibe
    food_apple(slide, 1.2, 6.3, 0.85, body=PRIMARY,
               leaf=TEAL, stem=NAVY)
    food_burger(slide, 2.7, 6.3, 1.0, top_bun=BUTTER, lettuce=TEAL,
                meat=PRIMARY_DARK, bottom_bun=BUTTER)
    food_donut(slide, 4.1, 6.3, 0.95, body=PINK, sprinkle=BUTTER)
    food_carrot(slide, 5.4, 6.3, 0.85, body=ORANGE, top=TEAL)
    food_cherry(slide, 6.6, 6.3, 0.9, fruit=PRIMARY, stem=NAVY)

    # Right cream panel — info card
    add_round(slide, Inches(8.0), Inches(2.0), Inches(5.0), Inches(3.5),
              WHITE)
    add_rect(slide, Inches(8.0), Inches(2.0), Inches(0.15), Inches(3.5),
             PRIMARY)
    add_text(slide, Inches(8.45), Inches(2.2), Inches(4.4), Inches(0.4),
             "SPEAKER · 说课人",
             size=13, color=GREY, font=FONT_TITLE_EN, italic=True)
    add_text(slide, Inches(8.45), Inches(2.55), Inches(4.4), Inches(0.6),
             "蔡 燕 慧",
             size=30, bold=True, color=PRIMARY_DARK, font=FONT_TITLE_CN)
    add_text(slide, Inches(8.45), Inches(3.25), Inches(4.4), Inches(0.4),
             "厦门市莲河中学 · 英语教师",
             size=17, color=CHARCOAL, font=FONT_BODY_CN)
    # divider
    add_rect(slide, Inches(8.45), Inches(3.85), Inches(4.0), Inches(0.02),
             LIGHT_GREY)
    # info rows
    rows = [
        ("教材", "人教版 · 七年级下册"),
        ("课型", "Reading 阅读课"),
        ("课时", "1 课时（45 min）"),
        ("学段", "初中起始年级"),
    ]
    for i, (k, v) in enumerate(rows):
        y = Inches(4.0 + i * 0.32)
        add_text(slide, Inches(8.45), y, Inches(1.0), Inches(0.3), k,
                 size=14, color=PRIMARY, font=FONT_BODY_CN, bold=True,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(9.5), y, Inches(3.4), Inches(0.3), v,
                 size=14, color=CHARCOAL, font=FONT_BODY_CN,
                 anchor=MSO_ANCHOR.MIDDLE)

    # bottom date
    add_text(slide, Inches(8.0), Inches(6.5), Inches(5.0), Inches(0.4),
             "2026 ·  Lianhe Middle School",
             size=13, color=GREY, font=FONT_TITLE_EN, italic=True,
             align=PP_ALIGN.CENTER)


# =========================================================
#  Slide 2 — Contents
# =========================================================
SECTIONS = [
    ("教材分析", "Textbook Analysis"),
    ("学情分析", "Student Analysis"),
    ("教学目标", "Teaching Objectives"),
    ("教学重难点", "Key & Difficult Points"),
    ("教法学法", "Teaching Methods"),
    ("教学过程", "Teaching Procedures"),
    ("教学评价", "Teaching Evaluation"),
    ("板书设计", "Blackboard Design"),
]


def slide_contents():
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    # left strip
    add_rect(slide, 0, 0, Inches(0.5), SH, PRIMARY_DARK)
    # title
    add_text(slide, Inches(0.9), Inches(0.7), Inches(8), Inches(0.6),
             "目  录", size=36, bold=True, color=PRIMARY_DARK,
             font=FONT_TITLE_CN)
    add_text(slide, Inches(0.9), Inches(1.3), Inches(8), Inches(0.4),
             "C O N T E N T S", size=17, color=ORANGE,
             font=FONT_TITLE_EN, italic=True)
    # decorative line
    add_rect(slide, Inches(0.9), Inches(1.85), Inches(0.8), Inches(0.04),
             ORANGE)

    # right-top decorative cluster (above first menu items, won't collide)
    add_oval(slide, Inches(10.7), Inches(0.55), Inches(1.8), Inches(1.8),
             PRIMARY)
    add_text(slide, Inches(10.7), Inches(0.55), Inches(1.8), Inches(1.8),
             "Eat\nWell", size=30, bold=True, color=WHITE,
             font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
    # food icons orbiting the badge
    food_donut(slide, 12.65, 0.85, 0.5, body=PINK, sprinkle=BUTTER)
    food_apple(slide, 10.55, 2.3, 0.55, body=PRIMARY,
               leaf=TEAL, stem=NAVY)

    # 8 entries in 2 columns
    col_w = Inches(5.5)
    row_h = Inches(0.75)
    for i, (cn, en) in enumerate(SECTIONS):
        col = i // 4
        row = i % 4
        x = Inches(0.9 + col * 5.9)
        y = Inches(2.6 + row * 0.85)
        # number circle
        add_oval(slide, x, y, Inches(0.6), Inches(0.6), PRIMARY)
        add_text(slide, x, y, Inches(0.6), Inches(0.6),
                 f"0{i+1}", size=17, bold=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(0.85), y, Inches(4.5),
                 Inches(0.32), cn, size=23, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(0.85), y + Inches(0.34), Inches(4.5),
                 Inches(0.28), en, size=14, italic=True, color=GREY,
                 font=FONT_TITLE_EN, anchor=MSO_ANCHOR.MIDDLE)
    page_footer(slide, 2, TOTAL, "目录 Contents")


# =========================================================
#  Section divider helper
# =========================================================
def slide_divider(idx, cn, en, tagline):
    slide = prs.slides.add_slide(BLANK)
    add_rect(slide, 0, 0, SW, SH, NAVY)
    # decorative shapes
    add_oval(slide, Inches(-2), Inches(4.5), Inches(5), Inches(5), PRIMARY)
    add_oval(slide, Inches(10), Inches(-2), Inches(5), Inches(5),
             ORANGE)
    add_oval(slide, Inches(11.5), Inches(5.5), Inches(1.4), Inches(1.4),
             BUTTER)
    add_oval(slide, Inches(2.5), Inches(0.8), Inches(0.8), Inches(0.8),
             PINK)
    # huge index
    add_text(slide, Inches(1.0), Inches(1.5), Inches(4), Inches(3),
             f"0{idx}", size=180, bold=True, color=BUTTER,
             font=FONT_TITLE_EN, anchor=MSO_ANCHOR.TOP)
    # underline accent
    add_rect(slide, Inches(5.5), Inches(2.6), Inches(0.6), Inches(0.06),
             BUTTER)
    # cn/en
    add_text(slide, Inches(5.5), Inches(2.8), Inches(7), Inches(0.9),
             cn, size=44, bold=True, color=WHITE, font=FONT_TITLE_CN)
    add_text(slide, Inches(5.5), Inches(3.7), Inches(7), Inches(0.5),
             en, size=26, italic=True, color=CREAM_DARK, font=FONT_TITLE_EN)
    add_text(slide, Inches(5.5), Inches(4.4), Inches(7), Inches(1.0),
             tagline, size=17, color=CREAM_DARK, font=FONT_BODY_CN)

    # Per-section food icon — gives each chapter a memorable mascot
    section_icons = {
        1: ("apple",   PRIMARY,    "教材分析像挑选食材"),
        2: ("cherry",  PRIMARY,    "学情就像了解口味"),
        3: ("burger",  BUTTER,     "目标好比美味分层"),
        4: ("donut",   PINK,       "重难点是甜甜圈中心"),
        5: ("carrot",  ORANGE,     "教法学法 像精挑食材"),
        6: ("burger",  BUTTER,     "教学过程层层叠加"),
        7: ("apple",   PRIMARY,    "评价好比品尝反馈"),
        8: ("burger",  BUTTER,     "板书像汉堡分层结构"),
    }
    if idx in section_icons:
        kind, _, _ = section_icons[idx]
        # Lower-left big icon
        if kind == "apple":
            food_apple(slide, 8.4, 6.2, 1.6, body=PRIMARY,
                       leaf=TEAL, stem=BUTTER)
        elif kind == "cherry":
            food_cherry(slide, 8.4, 6.2, 1.6, fruit=PRIMARY, stem=TEAL)
        elif kind == "burger":
            food_burger(slide, 8.4, 6.2, 1.7, top_bun=BUTTER,
                        lettuce=TEAL, meat=PRIMARY_DARK,
                        bottom_bun=BUTTER)
        elif kind == "donut":
            food_donut(slide, 8.4, 6.2, 1.6, body=PINK, sprinkle=BUTTER)
        elif kind == "carrot":
            food_carrot(slide, 8.4, 6.2, 1.6, body=ORANGE, top=TEAL)


# =========================================================
#  Section 1: 教材分析
# =========================================================
def slide_textbook_overview(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "单元定位与语篇研读",
                "Textbook Analysis & Text Study", section_idx=1)
    # left: positioning card
    add_round(slide, Inches(0.65), Inches(1.5), Inches(5.6), Inches(2.0),
              WHITE)
    add_rect(slide, Inches(0.65), Inches(1.5), Inches(0.12), Inches(2.0),
             PRIMARY)
    add_text(slide, Inches(0.95), Inches(1.6), Inches(5.2), Inches(0.4),
             "UNIT POSITIONING · 单元定位",
             size=14, italic=True, color=PRIMARY, font=FONT_TITLE_EN)
    add_text(slide, Inches(0.95), Inches(1.95), Inches(5.2), Inches(0.5),
             "围绕「健康饮食」的主题语境",
             size=23, bold=True, color=PRIMARY_DARK, font=FONT_TITLE_CN)
    add_text(slide, Inches(0.95), Inches(2.5), Inches(5.2), Inches(1.0),
             ["主题群：人与自我 — 生活与学习",
              "主线：how to eat well",
              "活动观：学习理解 → 应用实践 → 迁移创新"],
             size=15, color=CHARCOAL, font=FONT_BODY_CN)

    # right: language study top
    add_round(slide, Inches(6.55), Inches(1.5), Inches(6.2), Inches(2.0),
              WHITE)
    add_rect(slide, Inches(6.55), Inches(1.5), Inches(0.12), Inches(2.0),
             CORAL)
    add_text(slide, Inches(6.85), Inches(1.6), Inches(5.8), Inches(0.4),
             "TEXT TYPE & TOPIC · 文本与主题",
             size=14, italic=True, color=CORAL, font=FONT_TITLE_EN)
    add_text(slide, Inches(6.85), Inches(1.95), Inches(5.8), Inches(0.5),
             "诊所简报类健康科普文",
             size=23, bold=True, color=PRIMARY_DARK, font=FONT_TITLE_CN)
    add_text(slide, Inches(6.85), Inches(2.5), Inches(5.8), Inches(1.0),
             ["体裁：健康科普 · 短文",
              "话题：不良饮食习惯 · 危害 · 改善建议",
              "结构：总—分—总（What-Why-How）"],
             size=15, color=CHARCOAL, font=FONT_BODY_CN)

    # bottom three What/Why/How cards
    titles = [("What", "讲了什么", PRIMARY,
              "诊所简报类健康科普文，介绍 3 种不良饮食习惯（常吃快餐 / 不吃早餐 / 过量甜食）及危害与改善建议。"),
              ("Why", "为什么写", CORAL,
              "帮助学生认清不良饮食危害，树立科学饮食观念，落实 \"健康第一\" 的育人理念。"),
              ("How", "怎么写的", GOLD,
              "采用「总—分—总」结构，举例 + 因果分析，语言简洁，适合七年级学生模仿表达。")]
    for i, (en, cn, c, body) in enumerate(titles):
        x = Inches(0.65 + i * 4.18)
        add_round(slide, x, Inches(3.7), Inches(4.0), Inches(3.15), WHITE)
        # color tab
        add_rect(slide, x, Inches(3.7), Inches(4.0), Inches(0.45), c)
        add_text(slide, x + Inches(0.2), Inches(3.7), Inches(2.0),
                 Inches(0.45), en, size=23, bold=True, color=WHITE,
                 font=FONT_TITLE_EN, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(2.0), Inches(3.7), Inches(1.8),
                 Inches(0.45), cn, size=15, color=WHITE, font=FONT_BODY_CN,
                 anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT, italic=True)
        # body
        add_text(slide, x + Inches(0.25), Inches(4.3), Inches(3.55),
                 Inches(2.4), body, size=15, color=CHARCOAL,
                 font=FONT_BODY_CN)
    # decorative apple peeking from top-right corner of left card
    food_apple(slide, 6.05, 1.85, 0.55, body=PRIMARY, leaf=TEAL,
               stem=BUTTER)
    page_footer(slide, idx_total[0], idx_total[1], "01 教材分析 Textbook")


# =========================================================
#  Section 2: 学情分析
# =========================================================
def slide_students(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "我校七年级学生 学情分析",
                "Student Analysis", section_idx=2)

    # Left big card "已有基础"
    add_round(slide, Inches(0.65), Inches(1.6), Inches(4.0), Inches(5.3),
              WHITE)
    add_rect(slide, Inches(0.65), Inches(1.6), Inches(4.0), Inches(0.55),
             PRIMARY)
    add_text(slide, Inches(0.65), Inches(1.6), Inches(4.0), Inches(0.55),
             "✓  已有基础",
             size=20, bold=True, color=WHITE, font=FONT_TITLE_CN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    items_l = [
        ("词汇储备", "已掌握常见食物词汇\nfood / fruit / vegetable …"),
        ("简单表达", "I like… / I don't like…"),
        ("学习动机", "对食物话题感兴趣"),
    ]
    for i, (h, b) in enumerate(items_l):
        y = Inches(2.4 + i * 1.5)
        add_oval(slide, Inches(0.85), y, Inches(0.4), Inches(0.4), MOSS)
        add_text(slide, Inches(0.85), y, Inches(0.4), Inches(0.4),
                 f"{i+1}", size=15, bold=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(1.4), y - Inches(0.05), Inches(3.2),
                 Inches(0.35), h, size=17, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN)
        add_text(slide, Inches(1.4), y + Inches(0.32), Inches(3.2),
                 Inches(1.0), b, size=14, color=CHARCOAL,
                 font=FONT_BODY_CN)

    # Middle card "存在困难"
    add_round(slide, Inches(4.85), Inches(1.6), Inches(4.0), Inches(5.3),
              WHITE)
    add_rect(slide, Inches(4.85), Inches(1.6), Inches(4.0), Inches(0.55),
             CORAL)
    add_text(slide, Inches(4.85), Inches(1.6), Inches(4.0), Inches(0.55),
             "⚠  存在困难",
             size=20, bold=True, color=WHITE, font=FONT_TITLE_CN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    items_m = [
        ("词汇受限", "habit / improve / fast food\n等新词输出较弱"),
        ("逻辑梳理", "不善梳理「习惯-危害-建议」逻辑链"),
        ("理性判断", "对饮食选择缺乏理性判断"),
    ]
    for i, (h, b) in enumerate(items_m):
        y = Inches(2.4 + i * 1.5)
        add_oval(slide, Inches(5.05), y, Inches(0.4), Inches(0.4), CORAL)
        add_text(slide, Inches(5.05), y, Inches(0.4), Inches(0.4),
                 f"{i+1}", size=15, bold=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(5.6), y - Inches(0.05), Inches(3.2),
                 Inches(0.35), h, size=17, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN)
        add_text(slide, Inches(5.6), y + Inches(0.32), Inches(3.2),
                 Inches(1.0), b, size=14, color=CHARCOAL,
                 font=FONT_BODY_CN)

    # Right card "教学策略"
    add_round(slide, Inches(9.05), Inches(1.6), Inches(3.7), Inches(5.3),
              WHITE)
    add_rect(slide, Inches(9.05), Inches(1.6), Inches(3.7), Inches(0.55),
             GOLD)
    add_text(slide, Inches(9.05), Inches(1.6), Inches(3.7), Inches(0.55),
             "★  应对策略",
             size=20, bold=True, color=WHITE, font=FONT_TITLE_CN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    strategies = [
        ("图片支架", "Visual support"),
        ("表格梳理", "Graphic organizer"),
        ("关键词支架", "Key-word scaffolds"),
        ("任务驱动", "Task-driven"),
        ("重复操练", "Repeated practice"),
        ("正向评价", "Positive feedback"),
    ]
    for i, (cn, en) in enumerate(strategies):
        y = Inches(2.4 + i * 0.7)
        add_rect(slide, Inches(9.25), y + Inches(0.18), Inches(0.18),
                 Inches(0.18), GOLD)
        add_text(slide, Inches(9.55), y, Inches(3.0), Inches(0.32),
                 cn, size=16, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(9.55), y + Inches(0.32), Inches(3.0),
                 Inches(0.28), en, size=13, italic=True, color=GREY,
                 font=FONT_TITLE_EN, anchor=MSO_ANCHOR.MIDDLE)
    # food mascots beside each card header
    food_apple(slide, 4.35, 1.85, 0.40, body=PRIMARY, leaf=BUTTER,
               stem=NAVY)
    food_donut(slide, 8.55, 1.85, 0.40, body=PINK, sprinkle=BUTTER)
    food_cherry(slide, 12.4, 1.85, 0.45, fruit=PRIMARY, stem=NAVY)
    page_footer(slide, idx_total[0], idx_total[1], "02 学情分析 Students")


# =========================================================
#  Section 3: 教学目标
# =========================================================
def slide_objectives(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教学目标 · 紧扣英语学科核心素养",
                "Teaching Objectives — Core Competencies",
                section_idx=3)
    # tagline
    add_text(slide, Inches(0.65), Inches(1.45), Inches(12.5), Inches(0.36),
             "依据《义务教育英语课程标准（2022 年版 2025 修订）》，从 4 个维度设计目标",
             size=15, color=GREY, italic=True, font=FONT_BODY_CN)

    cards = [
        ("语言能力", "Language",
         "Language Ability", PRIMARY,
         ["掌握核心词汇 habit / fast food / improve",
          "提取 3 种不良饮食习惯及建议",
          "运用 Why not…? / We can… 句型"]),
        ("思维品质", "Thinking",
         "Thinking Quality", CORAL,
         ["据标题、图片预测文本",
          "梳理「习惯-危害-原因-建议」逻辑链",
          "理解 \"You are what you eat\" 内涵"]),
        ("文化意识", "Culture",
         "Cultural Awareness", GOLD,
         ["反思自身饮食习惯",
          "树立科学饮食、关爱身体意识"]),
        ("学习能力", "Learning",
         "Learning Ability", MOSS,
         ["在支持下完成阅读任务",
          "利用思维导图复述文章",
          "建立英语阅读自信"]),
    ]
    for i, (cn, _, en, c, items) in enumerate(cards):
        col, row = i % 2, i // 2
        x = Inches(0.65 + col * 6.25)
        y = Inches(1.95 + row * 2.55)
        add_round(slide, x, y, Inches(6.0), Inches(2.4), WHITE)
        # left color band
        add_rect(slide, x, y, Inches(0.18), Inches(2.4), c)
        # food mascot replaces plain number badge — gives each goal a face
        mascots = ["apple", "donut", "cherry", "carrot"]
        cx_in = (x + Inches(0.65)) / 914400
        cy_in = (y + Inches(0.5)) / 914400
        if mascots[i] == "apple":
            food_apple(slide, cx_in, cy_in, 0.55, body=c, leaf=TEAL,
                       stem=NAVY)
        elif mascots[i] == "donut":
            food_donut(slide, cx_in, cy_in, 0.55, body=c, sprinkle=BUTTER)
        elif mascots[i] == "cherry":
            food_cherry(slide, cx_in, cy_in, 0.6, fruit=c, stem=NAVY)
        elif mascots[i] == "carrot":
            food_carrot(slide, cx_in, cy_in, 0.55, body=c, top=NAVY)
        # CN title
        add_text(slide, x + Inches(1.15), y + Inches(0.2), Inches(4.7),
                 Inches(0.4), cn, size=23, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(1.15), y + Inches(0.6), Inches(4.7),
                 Inches(0.3), en, size=14, italic=True, color=GREY,
                 font=FONT_TITLE_EN, anchor=MSO_ANCHOR.MIDDLE)
        # bullets
        bullets = [f"·  {b}" for b in items]
        add_text(slide, x + Inches(0.4), y + Inches(1.0), Inches(5.5),
                 Inches(1.35), bullets, size=14, color=CHARCOAL,
                 font=FONT_BODY_CN)
    page_footer(slide, idx_total[0], idx_total[1],
                "03 教学目标 Objectives")


# =========================================================
#  Section 4: 重难点
# =========================================================
def slide_keypoints(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教学重点与难点",
                "Key Points & Difficult Points", section_idx=4)
    # left key point
    add_round(slide, Inches(0.65), Inches(1.7), Inches(6.0), Inches(4.7),
              WHITE)
    add_rect(slide, Inches(0.65), Inches(1.7), Inches(6.0), Inches(0.6),
             PRIMARY)
    add_text(slide, Inches(0.65), Inches(1.7), Inches(6.0), Inches(0.6),
             "教学重点  ·  KEY POINT",
             size=20, bold=True, color=WHITE, font=FONT_TITLE_CN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, Inches(1.0), Inches(2.6), Inches(5.4), Inches(0.5),
             "信息提取 + 结构把握",
             size=26, bold=True, color=PRIMARY_DARK, font=FONT_TITLE_CN)
    add_rect(slide, Inches(1.0), Inches(3.15), Inches(0.5), Inches(0.04),
             GOLD)
    add_text(slide, Inches(1.0), Inches(3.3), Inches(5.4), Inches(2.5),
             "提取并梳理文中三种不良饮食习惯及相关建议\n"
             "把握文章 「总—分—总」 主旨与结构",
             size=17, color=CHARCOAL, font=FONT_BODY_CN)
    # icon row
    for i, t in enumerate(["Habit", "Result", "Reason", "Advice"]):
        x = Inches(1.0 + i * 1.3)
        add_round(slide, x, Inches(5.3), Inches(1.1), Inches(0.55), MOSS)
        add_text(slide, x, Inches(5.3), Inches(1.1), Inches(0.55), t,
                 size=14, bold=True, color=WHITE, font=FONT_TITLE_EN,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # right difficult point
    add_round(slide, Inches(6.85), Inches(1.7), Inches(6.0), Inches(4.7),
              WHITE)
    add_rect(slide, Inches(6.85), Inches(1.7), Inches(6.0), Inches(0.6),
             CORAL)
    add_text(slide, Inches(6.85), Inches(1.7), Inches(6.0), Inches(0.6),
             "教学难点  ·  DIFFICULT POINTS",
             size=20, bold=True, color=WHITE, font=FONT_TITLE_CN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    diffs = [
        ("01", "借助思维导图\n有条理地复述课文",
         "Retell the article with mind-map support"),
        ("02", "结合生活实际\n用简单英语提出健康饮食建议",
         "Use simple English to give healthy-eating advice"),
    ]
    for i, (num, cn, en) in enumerate(diffs):
        y = Inches(2.5 + i * 1.85)
        add_oval(slide, Inches(7.1), y + Inches(0.1), Inches(0.7),
                 Inches(0.7), CORAL)
        add_text(slide, Inches(7.1), y + Inches(0.1), Inches(0.7),
                 Inches(0.7), num, size=23, bold=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(7.95), y, Inches(4.7), Inches(1.0),
                 cn, size=17, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN)
        add_text(slide, Inches(7.95), y + Inches(0.95), Inches(4.7),
                 Inches(0.5), en, size=14, italic=True, color=GREY,
                 font=FONT_TITLE_EN)
    # 食物 mascot：重点 = 汉堡（结构分层），难点 = 甜甜圈（中间空心 = 待突破）
    food_burger(slide, 6.30, 2.05, 0.45, top_bun=BUTTER, lettuce=TEAL,
                meat=PRIMARY_DARK, bottom_bun=BUTTER)
    food_donut(slide, 12.50, 2.05, 0.45, body=PINK, sprinkle=BUTTER)
    page_footer(slide, idx_total[0], idx_total[1],
                "04 重难点 Key & Difficult")


# =========================================================
#  Section 5: 教法学法
# =========================================================
def slide_methods(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教法 与 学法",
                "Teaching Methods & Learning Strategies",
                section_idx=5)

    # Top quote/banner
    add_round(slide, Inches(0.65), Inches(1.55), Inches(12.1), Inches(0.85),
              CREAM_DARK)
    add_text(slide, Inches(1.0), Inches(1.6), Inches(11.5), Inches(0.4),
             "理论依据 · 《义务教育英语课程标准（2022 年版 2025 修订）》",
             size=14, italic=True, color=PRIMARY, font=FONT_BODY_CN)
    add_text(slide, Inches(1.0), Inches(1.95), Inches(11.5), Inches(0.4),
             "以英语学习活动观为指导，遵循 「学习理解 → 应用实践 → 迁移创新」 的层次推进",
             size=17, bold=True, color=PRIMARY_DARK, font=FONT_BODY_CN)

    # Two columns: 教法 / 学法
    # Left
    add_round(slide, Inches(0.65), Inches(2.65), Inches(6.0), Inches(4.2),
              WHITE)
    add_rect(slide, Inches(0.65), Inches(2.65), Inches(0.18), Inches(4.2),
             PRIMARY)
    add_text(slide, Inches(0.95), Inches(2.85), Inches(5.6), Inches(0.5),
             "教法  ·  TEACHING",
             size=23, bold=True, color=PRIMARY_DARK, font=FONT_TITLE_CN)
    add_rect(slide, Inches(0.95), Inches(3.4), Inches(0.5), Inches(0.04),
             GOLD)
    methods = [
        ("情境教学法", "AI 招募「健康小助手」情境，激发参与"),
        ("任务驱动法", "层级任务：扫读 → 精读 → 复述 → 输出"),
        ("支架式教学", "图片 / 表格 / 思维导图 / 句型支架支撑"),
        ("活动观引领", "围绕主题意义探究开展三层活动"),
    ]
    for i, (h, b) in enumerate(methods):
        y = Inches(3.55 + i * 0.72)
        add_oval(slide, Inches(0.95), y + Inches(0.08), Inches(0.32),
                 Inches(0.32), MOSS)
        add_text(slide, Inches(0.95), y + Inches(0.08), Inches(0.32),
                 Inches(0.32), str(i + 1), size=14, bold=True,
                 color=WHITE, font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(1.4), y, Inches(5.0), Inches(0.34),
                 h, size=16, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN)
        add_text(slide, Inches(1.4), y + Inches(0.34), Inches(5.0),
                 Inches(0.34), b, size=13, color=CHARCOAL,
                 font=FONT_BODY_CN)

    # Right
    add_round(slide, Inches(6.85), Inches(2.65), Inches(6.0), Inches(4.2),
              WHITE)
    add_rect(slide, Inches(6.85), Inches(2.65), Inches(0.18), Inches(4.2),
             CORAL)
    add_text(slide, Inches(7.15), Inches(2.85), Inches(5.6), Inches(0.5),
             "学法  ·  LEARNING",
             size=23, bold=True, color=PRIMARY_DARK, font=FONT_TITLE_CN)
    add_rect(slide, Inches(7.15), Inches(3.4), Inches(0.5), Inches(0.04),
             GOLD)
    learning = [
        ("预测策略", "据标题、图片预测文本主旨"),
        ("略读 / 精读", "fast reading 抓大意，careful reading 抓细节"),
        ("可视化思维", "用思维导图整合「Habit-Result-Reason-Advice」"),
        ("合作探究", "同伴互助、组内复述、相互评价"),
    ]
    for i, (h, b) in enumerate(learning):
        y = Inches(3.55 + i * 0.72)
        add_oval(slide, Inches(7.15), y + Inches(0.08), Inches(0.32),
                 Inches(0.32), CORAL)
        add_text(slide, Inches(7.15), y + Inches(0.08), Inches(0.32),
                 Inches(0.32), str(i + 1), size=14, bold=True,
                 color=WHITE, font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(7.6), y, Inches(5.0), Inches(0.34),
                 h, size=16, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN)
        add_text(slide, Inches(7.6), y + Inches(0.34), Inches(5.0),
                 Inches(0.34), b, size=13, color=CHARCOAL,
                 font=FONT_BODY_CN)
    # 食物 mascot：教法 = 胡萝卜（精挑食材），学法 = 樱桃（成对协作）
    food_carrot(slide, 6.25, 3.05, 0.50, body=ORANGE, top=TEAL)
    food_cherry(slide, 12.45, 3.05, 0.55, fruit=PRIMARY, stem=NAVY)
    page_footer(slide, idx_total[0], idx_total[1],
                "05 教法学法 Methods")


# =========================================================
#  Section 6: 教学过程 — overview + 4 step pages
# =========================================================
def slide_procedures_overview(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教学过程 整体框架",
                "Teaching Procedures Overview", section_idx=6)
    add_text(slide, Inches(0.65), Inches(1.45), Inches(12.5), Inches(0.36),
             "围绕「招募健康小助手」主线任务，按 Pre → While → Post 三阶段层级推进",
             size=15, color=GREY, italic=True, font=FONT_BODY_CN)

    # Horizontal flow with 4 stages
    stages = [
        ("Step 1", "Leading-in", "导入激趣", "≈ 5 min", PRIMARY,
         "AI 招募 · 食物分类"),
        ("Step 2", "Pre-reading", "读前预测", "≈ 3 min", MOSS,
         "看图猜题 · 激活背景"),
        ("Step 3", "While-reading", "读中梳理", "≈ 25 min", CORAL,
         "扫读 + 精读 + 复述"),
        ("Step 4", "Post-reading", "读后输出", "≈ 12 min", GOLD,
         "深思 · 升华 · 作业"),
    ]
    box_w = Inches(2.95)
    gap = Inches(0.18)
    start_x = Inches(0.55)
    y_box = Inches(1.95)
    for i, (st, en, cn, dur, c, tag) in enumerate(stages):
        x = start_x + (box_w + gap) * i
        # Card
        add_round(slide, x, y_box, box_w, Inches(2.6), WHITE)
        add_rect(slide, x, y_box, box_w, Inches(0.65), c)
        add_text(slide, x, y_box, box_w, Inches(0.32), st,
                 size=14, italic=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, y_box + Inches(0.3), box_w, Inches(0.36),
                 en, size=17, bold=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, y_box + Inches(0.85), box_w, Inches(0.5),
                 cn, size=28, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, y_box + Inches(1.4), box_w, Inches(0.36),
                 dur, size=14, italic=True, color=GREY,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_rect(slide, x + Inches(1.3), y_box + Inches(1.85),
                 Inches(0.35), Inches(0.04), c)
        add_text(slide, x, y_box + Inches(1.95), box_w, Inches(0.5),
                 tag, size=15, color=CHARCOAL, font=FONT_BODY_CN,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # Bottom: design philosophy banner
    add_round(slide, Inches(0.65), Inches(4.85), Inches(12.1),
              Inches(2.0), WHITE)
    add_rect(slide, Inches(0.65), Inches(4.85), Inches(0.18),
             Inches(2.0), GOLD)
    add_text(slide, Inches(1.0), Inches(5.0), Inches(11.6), Inches(0.4),
             "DESIGN PHILOSOPHY · 设计逻辑",
             size=14, italic=True, color=GOLD, font=FONT_TITLE_EN)
    add_text(slide, Inches(1.0), Inches(5.35), Inches(11.6), Inches(0.5),
             "学习理解  →  应用实践  →  迁移创新",
             size=26, bold=True, color=PRIMARY_DARK, font=FONT_TITLE_CN)
    add_text(slide, Inches(1.0), Inches(5.95), Inches(11.6), Inches(0.8),
             "围绕主题意义探究主线，以「招募健康小助手」任务情境贯穿全课；通过表格、思维导图、句型支架，逐层"
             "推动学生从信息提取（learn）→ 内化表达（practice）→ 反思迁移（create），落实育人价值。",
             size=15, color=CHARCOAL, font=FONT_BODY_CN)
    # Food icon row above stage cards — small mascots paired with each step
    food_apple(slide, 1.55, 4.7, 0.30, body=PRIMARY, leaf=TEAL,
               stem=BUTTER)
    food_donut(slide, 4.65, 4.7, 0.30, body=PINK, sprinkle=BUTTER)
    food_burger(slide, 7.75, 4.7, 0.32, top_bun=BUTTER, lettuce=TEAL,
                meat=PRIMARY_DARK, bottom_bun=BUTTER)
    food_cherry(slide, 10.85, 4.7, 0.32, fruit=PRIMARY, stem=NAVY)
    page_footer(slide, idx_total[0], idx_total[1],
                "06 教学过程 Procedures")


def step_page(step_no, step_en, cn_title, color, activities,
              intent, ref_image_files, idx_total):
    """A single Step page with screenshot embed.

    activities: list of (sub_no, activity_text)
    intent: list of intent bullet strings
    ref_image_files: list[str] images to show on right side
    """
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, f"Step {step_no}  ·  {cn_title}",
                f"{step_en} — Activities & Design Intent",
                section_idx=6)

    # left activity panel
    add_round(slide, Inches(0.65), Inches(1.55), Inches(6.0), Inches(5.3),
              WHITE)
    add_rect(slide, Inches(0.65), Inches(1.55), Inches(6.0), Inches(0.55),
             color)
    add_text(slide, Inches(0.95), Inches(1.55), Inches(5.5), Inches(0.55),
             f"Step {step_no} · {step_en}",
             size=17, bold=True, color=WHITE, font=FONT_TITLE_EN,
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, Inches(0.95), Inches(1.55), Inches(5.5), Inches(0.55),
             cn_title, size=15, color=WHITE, font=FONT_BODY_CN,
             anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT, italic=True)

    # ---- Adaptive layout, fully constrained inside the left card ----
    # Card occupies y = 1.55 → 6.85 (h = 5.30 in).
    # Header strip (color band) takes the top 0.55 in (y 1.55→2.10).
    # Available content area below header: y 2.10 → 6.85 (h = 4.75 in).
    n_acts = len(activities)
    n_int = len(intent)
    CARD_TOP = 1.55
    CARD_BOTTOM = 6.85
    CONTENT_TOP = 2.20  # leaves a small breath after the header band
    CONTENT_BOTTOM = 6.75
    SECTION_TITLE_H = 0.34   # for both ACTIVITIES and DESIGN INTENT titles
    INNER_GAP = 0.20         # gap between activities block and intent block
    INTENT_LINE_H = 0.30
    INTENT_PADDING = 0.10

    intent_body_h = n_int * INTENT_LINE_H + INTENT_PADDING
    intent_block_h = SECTION_TITLE_H + 0.12 + intent_body_h  # 0.12 = pad

    avail_for_acts_block = (CONTENT_BOTTOM - CONTENT_TOP) - INNER_GAP - intent_block_h
    acts_block_top = CONTENT_TOP
    acts_title_h = SECTION_TITLE_H
    acts_rows_top = acts_block_top + acts_title_h
    avail_rows = avail_for_acts_block - acts_title_h
    if avail_rows < 0.3 * n_acts:
        # extreme case: shrink intent to fit
        avail_rows = 0.32 * n_acts
    row_h = max(0.32, min(0.55, avail_rows / max(n_acts, 1)))
    acts_font = 10.5 if n_acts >= 6 else 11

    # ACTIVITIES title
    add_text(slide, Inches(0.95), Inches(acts_block_top),
             Inches(5.5), Inches(acts_title_h),
             "教学活动 · ACTIVITIES",
             size=14, bold=True, color=color, font=FONT_TITLE_EN,
             italic=True, anchor=MSO_ANCHOR.MIDDLE)
    # Activity rows
    for i, act in enumerate(activities):
        y = Inches(acts_rows_top + i * row_h)
        add_oval(slide, Inches(0.95), y + Inches(0.04), Inches(0.28),
                 Inches(0.28), color)
        add_text(slide, Inches(0.95), y + Inches(0.04), Inches(0.28),
                 Inches(0.28), str(i + 1), size=13, bold=True,
                 color=WHITE, font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(1.35), y, Inches(5.15), Inches(row_h),
                 act, size=acts_font, color=CHARCOAL,
                 font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)

    # Intent block — placed below activities with INNER_GAP
    intent_top = acts_rows_top + n_acts * row_h + INNER_GAP
    # If somehow overflows, shift up minimally (clamp)
    if intent_top + intent_block_h > CONTENT_BOTTOM:
        intent_top = CONTENT_BOTTOM - intent_block_h
    intent_y = Inches(intent_top)
    add_rect(slide, Inches(0.95), intent_y, Inches(0.4), Inches(0.04),
             GOLD)
    add_text(slide, Inches(0.95), intent_y + Inches(0.06), Inches(5.5),
             Inches(0.30),
             "设计意图 · DESIGN INTENT",
             size=14, bold=True, color=GOLD, font=FONT_TITLE_EN,
             italic=True)
    intent_lines = [f"·  {b}" for b in intent]
    intent_size = 10 if n_int >= 5 else 10.5
    add_text(slide, Inches(0.95), intent_y + Inches(SECTION_TITLE_H + 0.06),
             Inches(5.5), Inches(intent_body_h),
             intent_lines, size=intent_size, color=CHARCOAL,
             font=FONT_BODY_CN)

    # right side: courseware screenshot showcase
    add_round(slide, Inches(6.85), Inches(1.55), Inches(6.0), Inches(5.3),
              WHITE)
    add_rect(slide, Inches(6.85), Inches(1.55), Inches(0.18), Inches(5.3),
             color)
    add_text(slide, Inches(7.15), Inches(1.7), Inches(5.6), Inches(0.4),
             "COURSEWARE · 课件实拍",
             size=14, italic=True, color=color, font=FONT_TITLE_EN)
    add_text(slide, Inches(7.15), Inches(2.05), Inches(5.6), Inches(0.4),
             f"对应阅读课课件 ({len(ref_image_files)} 张截图)",
             size=14, color=GREY, font=FONT_BODY_CN)

    # arrange screenshots
    n = len(ref_image_files)
    if n == 1:
        slide.shapes.add_picture(
            os.path.join(READING_DIR, ref_image_files[0]),
            Inches(7.15), Inches(2.55), width=Inches(5.5),
            height=Inches(4.05))
    elif n == 2:
        slide.shapes.add_picture(
            os.path.join(READING_DIR, ref_image_files[0]),
            Inches(7.15), Inches(2.55), width=Inches(5.5),
            height=Inches(1.95))
        slide.shapes.add_picture(
            os.path.join(READING_DIR, ref_image_files[1]),
            Inches(7.15), Inches(4.65), width=Inches(5.5),
            height=Inches(1.95))
    elif n == 3:
        slide.shapes.add_picture(
            os.path.join(READING_DIR, ref_image_files[0]),
            Inches(7.15), Inches(2.55), width=Inches(5.5),
            height=Inches(1.95))
        slide.shapes.add_picture(
            os.path.join(READING_DIR, ref_image_files[1]),
            Inches(7.15), Inches(4.65), width=Inches(2.65),
            height=Inches(1.95))
        slide.shapes.add_picture(
            os.path.join(READING_DIR, ref_image_files[2]),
            Inches(10.0), Inches(4.65), width=Inches(2.65),
            height=Inches(1.95))
    else:
        # 2x2
        positions = [
            (Inches(7.15), Inches(2.55)),
            (Inches(10.0), Inches(2.55)),
            (Inches(7.15), Inches(4.65)),
            (Inches(10.0), Inches(4.65)),
        ]
        for pos, fn in zip(positions, ref_image_files[:4]):
            slide.shapes.add_picture(
                os.path.join(READING_DIR, fn), pos[0], pos[1],
                width=Inches(2.65), height=Inches(1.95))

    page_footer(slide, idx_total[0], idx_total[1],
                f"06 教学过程 · Step {step_no}")


# =========================================================
#  Section 7: 教学评价
# =========================================================
def slide_evaluation(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教学评价 · 「教—学—评」一体化",
                "Teaching Evaluation — Integrated Assessment",
                section_idx=7)

    # principle banner
    add_round(slide, Inches(0.65), Inches(1.5), Inches(12.1), Inches(0.7),
              CREAM_DARK)
    add_text(slide, Inches(1.0), Inches(1.55), Inches(11.5), Inches(0.3),
             "EVALUATION PRINCIPLE · 评价原则",
             size=13, italic=True, color=PRIMARY,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(1.0), Inches(1.83), Inches(11.5), Inches(0.4),
             "以核心素养为导向 · 过程性 + 激励性 + 多元化 · 贯穿学习全流程",
             size=17, bold=True, color=PRIMARY_DARK, font=FONT_BODY_CN)

    # three columns: 课前 / 课中 / 课后
    cols = [
        ("课前预习", "Pre-class", PRIMARY,
         "诊断学情 · 激活已知",
         [("评价内容", "食物词汇掌握 / 健康食物分类 / 预习导学案完成度"),
          ("评价方式", "导学案批改 + 思维导图自评"),
          ("评价主体", "教师诊断 + 学生自评")]),
        ("课中过程", "In-class", CORAL,
         "关注参与 · 实时反馈",
         [("评价内容", "课堂参与 · 信息提取 · 表达准确性 · 逻辑思维"),
          ("评价方式", "观察记录 + 即时口头反馈 + 表格评分"),
          ("评价主体", "教师 + 同伴 + 学生自评")]),
        ("课后展示", "Post-class", GOLD,
         "成果输出 · 分层巩固",
         [("评价内容", "复述完整度 · 思维导图质量 · 作业完成度"),
          ("评价方式", "复述展示评分 + 分层作业批改"),
          ("评价主体", "教师 + 小组互评")]),
    ]
    for i, (cn, en, c, tag, items) in enumerate(cols):
        x = Inches(0.65 + i * 4.18)
        add_round(slide, x, Inches(2.30), Inches(4.0), Inches(4.50), WHITE)
        add_rect(slide, x, Inches(2.30), Inches(4.0), Inches(0.7), c)
        add_text(slide, x, Inches(2.30), Inches(4.0), Inches(0.32),
                 en, size=14, italic=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, Inches(2.55), Inches(4.0), Inches(0.45), cn,
                 size=26, bold=True, color=WHITE, font=FONT_TITLE_CN,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        # tagline
        add_text(slide, x + Inches(0.25), Inches(3.15), Inches(3.5),
                 Inches(0.36), tag, size=15, italic=True, color=c,
                 font=FONT_BODY_CN, align=PP_ALIGN.CENTER)
        for j, (k, v) in enumerate(items):
            yy = Inches(3.70 + j * 0.95)
            add_rect(slide, x + Inches(0.25), yy, Inches(0.18),
                     Inches(0.18), c)
            add_text(slide, x + Inches(0.5), yy - Inches(0.04),
                     Inches(3.3), Inches(0.3), k, size=15, bold=True,
                     color=PRIMARY_DARK, font=FONT_TITLE_CN)
            add_text(slide, x + Inches(0.5), yy + Inches(0.25),
                     Inches(3.3), Inches(0.65), v, size=13,
                     color=CHARCOAL, font=FONT_BODY_CN)
    # 食物图标 — 评价像「品尝食物」：每列配不同食物点缀
    food_apple(slide, 4.2, 2.78, 0.36, body=PRIMARY, leaf=BUTTER,
               stem=NAVY)
    food_donut(slide, 8.4, 2.78, 0.36, body=PINK, sprinkle=BUTTER)
    food_carrot(slide, 12.55, 2.78, 0.36, body=ORANGE, top=NAVY)
    page_footer(slide, idx_total[0], idx_total[1],
                "07 教学评价 Evaluation")


# =========================================================
#  Section 7b: 评价标准量规
# =========================================================
def slide_rubric(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "复述任务 · 评价量规",
                "Retelling Rubric — Performance Levels",
                section_idx=7)

    add_text(slide, Inches(0.65), Inches(1.45), Inches(12.5),
             Inches(0.36),
             "Step 4 复述活动配套量规 · 学生互评 + 教师终评",
             size=15, color=GREY, italic=True, font=FONT_BODY_CN)

    headers = ["评价维度", "★★★ 优秀", "★★ 良好", "★ 待提高"]
    rows = [
        ("内容完整",
         "完整呈现 3 种不良饮食习惯 + 危害 + 建议",
         "覆盖 2 种习惯，结构基本完整",
         "仅 1 种习惯，结构松散"),
        ("逻辑清晰",
         "「Habit-Result-Reason-Advice」逻辑清晰",
         "逻辑大致正确，个别衔接生硬",
         "逻辑不清，跳跃明显"),
        ("语言表达",
         "目标句型运用准确，发音清晰",
         "句型基本正确，少量错误",
         "句型混乱，错误较多"),
        ("态度合作",
         "积极参与 · 主动评价同伴",
         "认真参与 · 配合小组",
         "参与度不足"),
    ]

    # table dimensions
    tx, ty = Inches(0.65), Inches(2.0)
    col_widths = [Inches(2.0), Inches(3.55), Inches(3.55), Inches(3.0)]
    row_h = Inches(0.85)

    # header row
    cur_x = tx
    add_rect(slide, tx, ty, sum(col_widths, Inches(0)), Inches(0.55),
             PRIMARY)
    for i, h in enumerate(headers):
        add_text(slide, cur_x, ty, col_widths[i], Inches(0.55),
                 h, size=17, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        cur_x = cur_x + col_widths[i]

    # data rows
    for ri, row in enumerate(rows):
        ry = ty + Inches(0.55) + row_h * ri
        bg = WHITE if ri % 2 == 0 else CREAM_DARK
        add_rect(slide, tx, ry, sum(col_widths, Inches(0)),
                 row_h, bg)
        cur_x = tx
        # dimension cell with side bar
        add_rect(slide, cur_x, ry, Inches(0.12), row_h, GOLD)
        add_text(slide, cur_x + Inches(0.2), ry, col_widths[0],
                 row_h, row[0], size=16, bold=True,
                 color=PRIMARY_DARK, font=FONT_TITLE_CN,
                 anchor=MSO_ANCHOR.MIDDLE)
        cur_x = cur_x + col_widths[0]
        for j in range(3):
            add_text(slide, cur_x + Inches(0.15), ry,
                     col_widths[j + 1] - Inches(0.3), row_h,
                     row[j + 1], size=14, color=CHARCOAL,
                     font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)
            cur_x = cur_x + col_widths[j + 1]

    # bottom note
    add_round(slide, Inches(0.65), Inches(6.05), Inches(12.1),
              Inches(0.85), CREAM_DARK)
    add_text(slide, Inches(0.95), Inches(6.05), Inches(11.8),
             Inches(0.85),
             "★ 评价回馈机制：用激励性话语 (Good job! / You really tried!) 强化正向反馈，"
             "鼓励每位学生有效输出。",
             size=14, italic=True, color=PRIMARY_DARK,
             font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)
    page_footer(slide, idx_total[0], idx_total[1],
                "07 教学评价 Rubric")


# =========================================================
#  Section 8: 板书设计
# =========================================================
def slide_blackboard(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "板书设计 · 汉堡分层结构",
                "Blackboard Design — Burger-shaped Logic Map",
                section_idx=8)

    # left explanation
    add_round(slide, Inches(0.65), Inches(1.55), Inches(5.0), Inches(5.3),
              WHITE)
    add_rect(slide, Inches(0.65), Inches(1.55), Inches(0.18), Inches(5.3),
             GOLD)
    add_text(slide, Inches(0.95), Inches(1.7), Inches(4.5), Inches(0.4),
             "DESIGN INTENT · 设计巧思",
             size=14, italic=True, color=GOLD, font=FONT_TITLE_EN)
    add_text(slide, Inches(0.95), Inches(2.05), Inches(4.5), Inches(1.2),
             "用「汉堡」分层结构对应 教学逻辑线，"
             "贴合 Eat Well 饮食主题，让健康饮食概念变得直观、可视化。",
             size=15, color=CHARCOAL, font=FONT_BODY_CN)
    add_rect(slide, Inches(0.95), Inches(3.4), Inches(0.5), Inches(0.04),
             PRIMARY)
    add_text(slide, Inches(0.95), Inches(3.55), Inches(4.5), Inches(0.4),
             "三层逻辑：What → Why → How",
             size=17, bold=True, color=PRIMARY_DARK, font=FONT_TITLE_CN)
    layers = [
        ("Top Bun · What",
         "What is healthy eating?", PRIMARY),
        ("Filling · Why",
         "3 poor habits → results → reasons", CORAL),
        ("Bottom Bun · How",
         "Advice + Eat well = food + habits", MOSS),
    ]
    for i, (h, b, c) in enumerate(layers):
        y = Inches(4.05 + i * 0.85)
        add_rect(slide, Inches(0.95), y + Inches(0.12), Inches(0.18),
                 Inches(0.18), c)
        add_text(slide, Inches(1.25), y, Inches(4.2), Inches(0.4),
                 h, size=16, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_EN)
        add_text(slide, Inches(1.25), y + Inches(0.4), Inches(4.2),
                 Inches(0.4), b, size=14, color=CHARCOAL,
                 font=FONT_BODY_CN, italic=True)

    # right: visual burger blackboard mockup
    # outer board
    add_rect(slide, Inches(5.95), Inches(1.55), Inches(7.0), Inches(5.3),
             PRIMARY_DARK)
    add_text(slide, Inches(5.95), Inches(1.7), Inches(7.0), Inches(0.45),
             "Eat Well  ·  How can we eat well?",
             size=26, bold=True, color=WHITE, font=FONT_TITLE_EN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    burger_x = Inches(6.55)
    burger_w = Inches(5.8)
    # top bun
    add_round(slide, burger_x, Inches(2.35), burger_w, Inches(0.85), GOLD)
    add_text(slide, burger_x, Inches(2.35), burger_w, Inches(0.85),
             "WHAT  ·  Healthy eating?",
             size=18, bold=True, color=WHITE, font=FONT_TITLE_EN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # lettuce
    add_rect(slide, burger_x, Inches(3.25), burger_w, Inches(0.35), MOSS)
    # meat (why)
    add_rect(slide, burger_x, Inches(3.65), burger_w, Inches(1.5), CORAL)
    add_text(slide, burger_x, Inches(3.65), burger_w, Inches(0.45),
             "WHY  ·  3 poor habits → results / reasons",
             size=16, bold=True, color=WHITE, font=FONT_TITLE_EN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # 3 sub-pills
    pill_y = Inches(4.2)
    pills = ["fast food", "no breakfast", "too many sweets"]
    for i, p in enumerate(pills):
        px = burger_x + Inches(0.25) + Inches(i * 1.85)
        add_round(slide, px, pill_y, Inches(1.65), Inches(0.6), WHITE)
        add_text(slide, px, pill_y, Inches(1.65), Inches(0.6), p,
                 size=14, bold=True, color=CORAL, font=FONT_TITLE_EN,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # cheese
    add_rect(slide, burger_x, Inches(5.2), burger_w, Inches(0.3), GOLD)
    # bottom bun
    add_round(slide, burger_x, Inches(5.55), burger_w, Inches(0.85),
              GOLD)
    add_text(slide, burger_x, Inches(5.55), burger_w, Inches(0.85),
             "HOW  ·  food  +  good habits",
             size=18, bold=True, color=WHITE, font=FONT_TITLE_EN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    page_footer(slide, idx_total[0], idx_total[1],
                "08 板书设计 Blackboard")


# =========================================================
#  Section 9: 教学反思（仿参考 PDF 第 4 页 — 亮点 / 不足 / 改进）
# =========================================================
def slide_reflection(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教学反思 · 亮点 · 不足 · 改进",
                "Reflection — Highlights · Gaps · Actions",
                section_idx=5)

    cards = [
        ("亮点", "HIGHLIGHTS", PRIMARY, "💡",
         ["以「健康饮食」主题情境贯穿全课，活动设计趣味与思辨并重",
          "汉堡板书可视化文章逻辑，降低学生输出难度",
          "嵌入思维导图 + 表格支架，落实「学习理解 → 应用实践」"]),
        ("不足", "GAPS", ORANGE, "⚠",
         ["复述任务对部分基础薄弱学生仍有难度",
          "课堂评价多依赖教师观察，缺乏多元量化指标"]),
        ("改进", "ACTIONS", TEAL, "★",
         ["复述环节增设「重音/语调」分级提示卡，分层支撑",
          "引入「饮食习惯互评表」（准确性 / 流畅度 / 表达力）",
          "课后分层作业增加食物视频任务，强化生活迁移"]),
    ]
    for i, (cn, en, c, emoji, items) in enumerate(cards):
        x = Inches(0.55 + i * 4.20)
        # main card
        add_round(slide, x, Inches(2.20), Inches(4.10), Inches(4.65),
                  WHITE)
        # header band
        add_rect(slide, x, Inches(2.20), Inches(4.10), Inches(0.85), c)
        add_text(slide, x, Inches(2.20), Inches(4.10), Inches(0.85),
                 cn, size=26, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        # tagline
        add_text(slide, x, Inches(3.15), Inches(4.10), Inches(0.4),
                 en, size=14, italic=True, color=c,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER)
        # bullets
        for j, b in enumerate(items):
            yy = Inches(3.75 + j * 0.95)
            add_oval(slide, x + Inches(0.3), yy + Inches(0.12),
                     Inches(0.18), Inches(0.18), c)
            add_text(slide, x + Inches(0.6), yy, Inches(3.4),
                     Inches(0.85), b, size=15, color=CHARCOAL,
                     font=FONT_BODY_CN)
    page_footer(slide, idx_total[0], idx_total[1],
                "05 教学反思 Reflection")


# =========================================================
#  Final slide — Thank You
# =========================================================
def slide_thanks(idx_total):
    slide = prs.slides.add_slide(BLANK)
    add_rect(slide, 0, 0, SW, SH, NAVY)
    # decorative
    add_oval(slide, Inches(-2), Inches(-2), Inches(5), Inches(5),
             PRIMARY)
    add_oval(slide, Inches(10.5), Inches(5), Inches(4), Inches(4),
             ORANGE)
    add_oval(slide, Inches(2), Inches(5.5), Inches(1), Inches(1),
             BUTTER)
    add_oval(slide, Inches(11.5), Inches(0.6), Inches(0.8), Inches(0.8),
             PINK)
    # centered text
    add_text(slide, 0, Inches(2.4), SW, Inches(1.4),
             "Thank You", size=88, bold=True, color=WHITE,
             font=FONT_TITLE_EN, align=PP_ALIGN.CENTER)
    add_text(slide, 0, Inches(3.8), SW, Inches(0.6),
             "敬请各位评委专家批评指正",
             size=26, color=CREAM_DARK, font=FONT_TITLE_CN,
             align=PP_ALIGN.CENTER)
    add_rect(slide, Inches(6.2), Inches(4.65), Inches(0.9), Inches(0.04),
             BUTTER)
    add_text(slide, 0, Inches(4.85), SW, Inches(0.4),
             "You are what you eat.",
             size=20, italic=True, color=BUTTER, font=FONT_TITLE_EN,
             align=PP_ALIGN.CENTER)
    # food row across the bottom — playful, student-friendly
    food_apple(slide, 3.4, 6.0, 0.8, body=PRIMARY, leaf=TEAL,
               stem=BUTTER)
    food_burger(slide, 4.7, 6.0, 0.9, top_bun=BUTTER, lettuce=TEAL,
                meat=PRIMARY_DARK, bottom_bun=BUTTER)
    food_donut(slide, 6.0, 6.0, 0.85, body=PINK, sprinkle=BUTTER)
    food_carrot(slide, 7.2, 6.0, 0.8, body=ORANGE, top=TEAL)
    food_cherry(slide, 8.4, 6.0, 0.85, fruit=PRIMARY, stem=BUTTER)
    add_text(slide, 0, Inches(6.85), SW, Inches(0.4),
             "厦门市莲河中学  ·  蔡 燕 慧",
             size=15, color=CREAM_DARK, font=FONT_BODY_CN,
             align=PP_ALIGN.CENTER)


# =========================================================
#  ASSEMBLE — total = 2 cover/contents + 8 dividers
#  + 1 textbook + 1 students + 1 objectives + 1 keypoints
#  + 1 methods + 1 procedure-overview + 4 step pages
#  + 2 evaluation pages + 1 blackboard + 1 thanks
# =========================================================

# step page content prepared from teaching design
STEP1_ACTS = [
    "Watch a video：观看视频",
    "招募 A Healthy Helper Wanted",
    "看图分类：healthy / unhealthy food",
]
STEP1_INTENT = [
    "AI 招募情境贯穿全课，激发学习兴趣",
    "激活已有食物词汇储备",
]

STEP2_ACTS = [
    "据标题、配图预测文章主旨",
    "Make a prediction by picture and title",
]
STEP2_INTENT = [
    "训练读前预测策略",
    "扫清阅读障碍，做好理解准备",
]

STEP3_ACTS = [
    "Fast reading：扫读 → 找关键句 → 判断结构",
    "Find 3 poor eating habits",
    "Careful reading：填表 Habit-Result-Reason-Advice",
    "Retell：If you…You will…Why not…?",
    "理解 \"You are what you eat.\" 谚语",
]
STEP3_INTENT = [
    "训练略读 + 精读策略，落实信息筛选",
    "表格支架渗透语篇结构",
    "从信息提取到语言内化的进阶",
]

STEP4_ACTS = [
    "Retell：根据思维导图复述课文",
    "Show & evaluate：展示与互评",
    "Make a summary：学生自主总结",
    "Homework：课后分层巩固单",
]
STEP4_INTENT = [
    "思维导图降低输出难度",
    "分层任务实现全员有效输出",
    "再次升华 \"You are what you eat.\"",
]


def main():
    global TOTAL
    # v4 — 5 PART 结构（对照参考说课 PDF）
    # PART 01 教材教法 / PART 02 学情分析 / PART 03 教学目标
    # PART 04 教学过程（Pre/While/Post + 教学评价）/ PART 05 教学反思
    slides_plan = [
        "cover",                # 1
        "contents",             # 2
        # PART 01
        ("divider", 1, "教材及教法", "Textbook & Teaching Method",
         "深入研读语篇  ·  把握 What-Why-How"),  # 3
        "textbook",             # 4 教材分析
        "methods",              # 5 教法学法
        # PART 02
        ("divider", 2, "学情分析", "Student Analysis",
         "立足学情  ·  找准教学起点与挑战"),       # 6
        "students",             # 7
        # PART 03
        ("divider", 3, "教学目标", "Teaching Objectives",
         "围绕英语学科核心素养  ·  分维度设计"),  # 8
        "objectives",           # 9 教学目标
        "keypoints",            # 10 重难点
        # PART 04
        ("divider", 4, "教学过程", "Teaching Procedures",
         "「招募健康小助手」主线  ·  Pre-While-Post 三阶设计"),  # 11
        "procedures_overview",  # 12 教学过程总览
        "step1",                # 13
        "step2",                # 14
        "step3",                # 15
        "step4",                # 16
        "evaluation",           # 17 教学评价
        # PART 05
        ("divider", 5, "教学反思", "Reflection",
         "亮点  ·  不足  ·  改进措施"),            # 18
        "blackboard",           # 19 板书设计
        "reflection",           # 20 教学反思（新增）
        "thanks",               # 21 致谢
    ]
    TOTAL = len(slides_plan)

    cur = 0
    for entry in slides_plan:
        cur += 1
        idx_total = (cur, TOTAL)
        if entry == "cover":
            slide_cover()
        elif entry == "contents":
            slide_contents()
        elif isinstance(entry, tuple) and entry[0] == "divider":
            slide_divider(entry[1], entry[2], entry[3], entry[4])
        elif entry == "textbook":
            slide_textbook_overview(idx_total)
        elif entry == "students":
            slide_students(idx_total)
        elif entry == "objectives":
            slide_objectives(idx_total)
        elif entry == "keypoints":
            slide_keypoints(idx_total)
        elif entry == "methods":
            slide_methods(idx_total)
        elif entry == "procedures_overview":
            slide_procedures_overview(idx_total)
        elif entry == "step1":
            step_page(1, "Leading-in", "导入激趣 · Lead-in",
                      PRIMARY, STEP1_ACTS, STEP1_INTENT,
                      ["slide01.png", "slide04.png"],
                      idx_total)
        elif entry == "step2":
            step_page(2, "Pre-reading", "读前预测 · Pre-reading",
                      MOSS, STEP2_ACTS, STEP2_INTENT,
                      ["slide05.png", "slide06.png"],
                      idx_total)
        elif entry == "step3":
            step_page(3, "While-reading", "读中梳理 · While-reading",
                      CORAL, STEP3_ACTS, STEP3_INTENT,
                      ["slide09.png", "slide11.png", "slide16.png",
                       "slide20.png"],
                      idx_total)
        elif entry == "step4":
            step_page(4, "Post-reading", "读后输出 · Post-reading",
                      GOLD, STEP4_ACTS, STEP4_INTENT,
                      ["slide22.png", "slide24.png"],
                      idx_total)
        elif entry == "evaluation":
            slide_evaluation(idx_total)
        elif entry == "blackboard":
            slide_blackboard(idx_total)
        elif entry == "reflection":
            slide_reflection(idx_total)
        elif entry == "thanks":
            slide_thanks(idx_total)

    prs.save(OUT_PATH)
    print(f"Saved: {OUT_PATH}")
    print(f"Total slides: {TOTAL}")


if __name__ == "__main__":
    main()

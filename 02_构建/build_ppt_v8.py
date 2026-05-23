"""Build 说课 PPT v8 — v7 修订版
v7 → v8 修订：
1. 去掉 step 页右上角「COURSEWARE · 阅读课件实拍」副标签 + 张数标注
   截图直接占满右卡（顶 1.65 → 底 6.85）
2. 所有 11pt 字号 → 13pt（页脚、副标 EN、徽标小注）
3. slide 3 What/Why/How 中文小注 14pt → 18pt 加粗
4. slide 5 教学目标 4 维正文 12pt → 14pt（思维品质 113 字最长）
5. PART 标签 14pt → 16pt
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

BASE = r"C:\Users\Oo\Desktop\zzz\说课"
READING_DIR = os.path.join(BASE, "01_阅读课截图")
OUT_PATH = os.path.join(BASE, "03_输出", "v8_说课课件.pptx")

# ===== 配色 =====
PRIMARY = RGBColor(0xE2, 0x4A, 0x33)
PRIMARY_DARK = RGBColor(0xA8, 0x33, 0x21)
ORANGE = RGBColor(0xFF, 0x8C, 0x42)
BUTTER = RGBColor(0xFF, 0xC8, 0x4D)
CREAM = RGBColor(0xFF, 0xF7, 0xE9)
CREAM_DARK = RGBColor(0xFC, 0xE9, 0xC9)
NAVY = RGBColor(0x29, 0x42, 0x66)
TEAL = RGBColor(0x29, 0xA8, 0xA0)
PINK = RGBColor(0xFF, 0xA8, 0x9E)
CHARCOAL = RGBColor(0x33, 0x33, 0x33)
GREY = RGBColor(0x77, 0x77, 0x77)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_TITLE_CN = "微软雅黑"
FONT_TITLE_EN = "Georgia"
FONT_BODY_CN = "微软雅黑"
FONT_BODY_EN = "Calibri"

# Backwards-compat alias used in helpers
GOLD = BUTTER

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


def add_round(slide, x, y, w, h, fill, line=None):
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


def add_text(slide, x, y, w, h, text, *, size=15, bold=False, italic=False,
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


# 全局当前 PART 索引（由 main 设置；header 读取）
CURRENT_PART = None
TOTAL = 16


def page_header(slide, title, subtitle=None):
    """页头 — 模仿参考 PDF：左上角圆角 PART · 0X 标签 + 主标题"""
    if CURRENT_PART is not None:
        add_round(slide, Inches(0.55), Inches(0.42), Inches(1.65),
                  Inches(0.62), GOLD)
        add_text(slide, Inches(0.55), Inches(0.42), Inches(1.65),
                 Inches(0.62), f"PART · 0{CURRENT_PART}",
                 size=16, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(2.35), Inches(0.40), Inches(9.0),
                 Inches(0.65), title, size=28, bold=True,
                 color=PRIMARY_DARK, font=FONT_TITLE_CN,
                 anchor=MSO_ANCHOR.MIDDLE)
        if subtitle:
            add_text(slide, Inches(2.35), Inches(1.05), Inches(9.0),
                     Inches(0.32), subtitle, size=13, italic=True,
                     color=GREY, font=FONT_TITLE_EN,
                     anchor=MSO_ANCHOR.MIDDLE)
    else:
        add_text(slide, Inches(0.55), Inches(0.45), Inches(11.4),
                 Inches(0.55), title, size=28, bold=True,
                 color=PRIMARY_DARK, font=FONT_TITLE_CN,
                 anchor=MSO_ANCHOR.MIDDLE)
    add_rect(slide, Inches(0.55), Inches(1.32), Inches(0.8),
             Inches(0.05), GOLD)
    # 右上角小圆点装饰
    for i, c in enumerate([PRIMARY, ORANGE, BUTTER, PINK, TEAL]):
        add_oval(slide, Inches(11.5 + i * 0.30), Inches(0.65),
                 Inches(0.20), Inches(0.20), c)


def page_footer(slide, idx, total, section=""):
    add_rect(slide, 0, Inches(7.05), SW, Inches(0.45), PRIMARY_DARK)
    add_text(slide, Inches(0.4), Inches(7.08), Inches(7), Inches(0.4),
             "说课课件 · Unit 4 Eat Well · Section B 1a-1d  |  莲河中学",
             size=13, color=WHITE, anchor=MSO_ANCHOR.MIDDLE,
             font=FONT_BODY_CN)
    if section:
        add_text(slide, Inches(7.5), Inches(7.08), Inches(3.5),
                 Inches(0.4), section, size=13, color=BUTTER,
                 anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT,
                 font=FONT_BODY_CN, italic=True)
    add_text(slide, Inches(11.4), Inches(7.08), Inches(1.6), Inches(0.4),
             f"{idx} / {total}", size=13, color=WHITE,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE,
             font=FONT_BODY_EN)


# ===== 食物 mascots =====
def food_apple(slide, cx, cy, size, body=PRIMARY):
    s = Inches(size)
    add_oval(slide, Inches(cx - size / 2), Inches(cy - size / 2 + size * 0.05),
             s, s, body)
    add_oval(slide, Inches(cx - size * 0.30), Inches(cy - size * 0.25),
             Inches(size * 0.18), Inches(size * 0.18),
             RGBColor(0xFF, 0xC4, 0xB7))
    add_rect(slide, Inches(cx - size * 0.04), Inches(cy - size * 0.55),
             Inches(size * 0.08), Inches(size * 0.18), NAVY)
    add_oval(slide, Inches(cx + size * 0.02), Inches(cy - size * 0.62),
             Inches(size * 0.32), Inches(size * 0.18), TEAL)


def food_burger(slide, cx, cy, size):
    w = Inches(size)
    add_round(slide, Inches(cx - size / 2), Inches(cy - size * 0.5),
              w, Inches(size * 0.32), BUTTER)
    add_rect(slide, Inches(cx - size / 2 + size * 0.02),
             Inches(cy - size * 0.18), Inches(size * 0.96),
             Inches(size * 0.10), TEAL)
    add_round(slide, Inches(cx - size / 2 + size * 0.02),
              Inches(cy - size * 0.06), Inches(size * 0.96),
              Inches(size * 0.20), PRIMARY_DARK)
    add_round(slide, Inches(cx - size / 2), Inches(cy + size * 0.18),
              w, Inches(size * 0.30), BUTTER)


def food_donut(slide, cx, cy, size, body=PINK):
    s = Inches(size)
    add_oval(slide, Inches(cx - size / 2), Inches(cy - size / 2),
             s, s, body)
    add_oval(slide, Inches(cx - size * 0.18), Inches(cy - size * 0.18),
             Inches(size * 0.36), Inches(size * 0.36), CREAM)
    for dx, dy in [(-0.30, -0.10), (-0.05, -0.30), (0.20, -0.20),
                    (0.30, 0.05), (0.05, 0.28), (-0.25, 0.20)]:
        add_oval(slide, Inches(cx + size * dx),
                 Inches(cy + size * dy),
                 Inches(size * 0.10), Inches(size * 0.05), BUTTER)


def food_cherry(slide, cx, cy, size):
    add_oval(slide, Inches(cx - size * 0.55), Inches(cy + size * 0.05),
             Inches(size * 0.40), Inches(size * 0.40), PRIMARY)
    add_oval(slide, Inches(cx + size * 0.10), Inches(cy + size * 0.0),
             Inches(size * 0.40), Inches(size * 0.40), PRIMARY)
    add_rect(slide, Inches(cx - size * 0.30), Inches(cy - size * 0.40),
             Inches(size * 0.04), Inches(size * 0.45), NAVY)
    add_rect(slide, Inches(cx + size * 0.28), Inches(cy - size * 0.40),
             Inches(size * 0.04), Inches(size * 0.45), NAVY)


def food_carrot(slide, cx, cy, size):
    s = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE,
                               Inches(cx - size * 0.35),
                               Inches(cy - size * 0.20),
                               Inches(size * 0.70),
                               Inches(size * 0.85))
    s.fill.solid()
    s.fill.fore_color.rgb = ORANGE
    s.line.fill.background()
    s.shadow.inherit = False
    s.rotation = 180
    for dx in [-0.18, 0.0, 0.18]:
        leaf = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE,
                                      Inches(cx + size * dx - size * 0.10),
                                      Inches(cy - size * 0.50),
                                      Inches(size * 0.20),
                                      Inches(size * 0.30))
        leaf.fill.solid()
        leaf.fill.fore_color.rgb = TEAL
        leaf.line.fill.background()
        leaf.shadow.inherit = False


# ===========================================================
# Slide 1 — Cover (含 5 PART 列表，仿参考 PDF 第 1 页)
# ===========================================================
def slide_cover(idx_total):
    slide = prs.slides.add_slide(BLANK)
    add_rect(slide, 0, 0, SW, SH, NAVY)
    add_oval(slide, Inches(-1.5), Inches(-1.5), Inches(4), Inches(4), PRIMARY)
    add_oval(slide, Inches(11), Inches(5.5), Inches(3), Inches(3), ORANGE)
    add_oval(slide, Inches(11), Inches(-1), Inches(2), Inches(2), BUTTER)

    # 左侧大标题
    add_text(slide, Inches(0.7), Inches(0.6), Inches(8), Inches(0.5),
             "PRESENTATION · ENGLISH READING LESSON",
             size=12, italic=True, color=BUTTER, font=FONT_TITLE_EN)
    add_text(slide, Inches(0.7), Inches(1.3), Inches(8), Inches(1.3),
             "Eat Well", size=80, bold=True, color=WHITE,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(0.7), Inches(2.65), Inches(8), Inches(0.6),
             "—— 健康饮食 主题 阅读课说课",
             size=24, color=WHITE, font=FONT_TITLE_CN)
    add_rect(slide, Inches(0.7), Inches(3.50), Inches(0.8),
             Inches(0.06), BUTTER)
    add_text(slide, Inches(0.7), Inches(3.7), Inches(8), Inches(0.4),
             "人教版七年级下册  Unit 4 Eat Well · Section B 1a-1d",
             size=15, color=CREAM_DARK, font=FONT_BODY_CN)
    add_text(slide, Inches(0.7), Inches(4.20), Inches(8), Inches(0.4),
             "Reading: A Healthy Helper Wanted",
             size=14, italic=True, color=BUTTER, font=FONT_BODY_EN)

    # 右侧 5 PART 列表（仿 PDF 第 1 页竖排目录）
    add_round(slide, Inches(8.7), Inches(1.1), Inches(4.0), Inches(5.6),
              WHITE)
    add_rect(slide, Inches(8.7), Inches(1.1), Inches(4.0), Inches(0.55),
             PRIMARY)
    add_text(slide, Inches(8.7), Inches(1.1), Inches(4.0), Inches(0.55),
             "C O N T E N T S", size=14, bold=True, color=WHITE,
             font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
    parts = [
        ("01", "教材及教法", "Textbook & Method"),
        ("02", "学情分析", "Student Analysis"),
        ("03", "教学目标", "Teaching Objectives"),
        ("04", "教学过程", "Teaching Procedures"),
        ("05", "教学评价", "Teaching Evaluation"),
    ]
    for i, (num, cn, en) in enumerate(parts):
        y = Inches(1.85 + i * 0.95)
        # 圆形 PART · 0X 章节标识
        add_oval(slide, Inches(8.95), y, Inches(0.7), Inches(0.7),
                 BUTTER)
        add_text(slide, Inches(8.95), y, Inches(0.7), Inches(0.7),
                 num, size=18, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(9.85), y - Inches(0.05), Inches(2.7),
                 Inches(0.4), cn, size=16, bold=True,
                 color=PRIMARY_DARK, font=FONT_TITLE_CN)
        add_text(slide, Inches(9.85), y + Inches(0.36), Inches(2.7),
                 Inches(0.3), en, size=12, italic=True, color=GREY,
                 font=FONT_TITLE_EN)

    # 底部说课人信息
    add_text(slide, Inches(0.7), Inches(6.55), Inches(8), Inches(0.35),
             "厦门市莲河中学  ·  蔡 燕 慧",
             size=14, color=CREAM_DARK, font=FONT_BODY_CN)


# ===========================================================
# PART 01 - Page A: 单元主题分析
# ===========================================================
def slide_unit_theme(idx_total):
    """PART 01-A · 整体设计思路（教学设计第 1 节原文）"""
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "整体设计思路",
                "Overall Design Rationale")

    # 上半：单元主题
    add_round(slide, Inches(0.55), Inches(1.55), Inches(12.30),
              Inches(2.40), WHITE)
    add_rect(slide, Inches(0.55), Inches(1.55), Inches(0.18),
             Inches(2.40), PRIMARY)
    add_text(slide, Inches(0.85), Inches(1.65), Inches(11.5),
             Inches(0.4),
             "UNIT THEME · 单元主题",
             size=12, italic=True, color=PRIMARY,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(0.85), Inches(2.00), Inches(11.5),
             Inches(0.5),
             "Eat Well —— 健康饮食",
             size=22, bold=True, color=PRIMARY_DARK,
             font=FONT_TITLE_CN)
    # 教学设计原文："本单元主题为 Eat Well（健康饮食），围绕"如何健康饮食"展开"
    add_text(slide, Inches(0.85), Inches(2.65), Inches(11.5),
             Inches(1.30),
             "本单元主题为 Eat Well（健康饮食），围绕「如何健康饮食」展开，\n"
             "围绕 人与自我—生活与学习 主题群，以「健康饮食」为主线",
             size=15, color=CHARCOAL, font=FONT_BODY_CN)

    # 下半：活动观 + 活动设计
    add_round(slide, Inches(0.55), Inches(4.10), Inches(6.05),
              Inches(2.75), WHITE)
    add_rect(slide, Inches(0.55), Inches(4.10), Inches(0.18),
             Inches(2.75), ORANGE)
    add_text(slide, Inches(0.85), Inches(4.20), Inches(5.5),
             Inches(0.4),
             "ACTIVITY VIEW · 英语学习活动观",
             size=12, italic=True, color=ORANGE,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(0.85), Inches(4.55), Inches(5.5),
             Inches(0.5),
             "学思结合  ·  用创为本",
             size=20, bold=True, color=PRIMARY_DARK,
             font=FONT_TITLE_CN)
    add_text(slide, Inches(0.85), Inches(5.15), Inches(5.5),
             Inches(1.55),
             "遵循英语学习活动观，按照\n"
             "  · 学习理解\n"
             "  · 应用实践\n"
             "  · 迁移创新\n"
             "分层设计活动",
             size=14, color=CHARCOAL, font=FONT_BODY_CN)

    add_round(slide, Inches(6.80), Inches(4.10), Inches(6.05),
              Inches(2.75), WHITE)
    add_rect(slide, Inches(6.80), Inches(4.10), Inches(0.18),
             Inches(2.75), TEAL)
    add_text(slide, Inches(7.10), Inches(4.20), Inches(5.5),
             Inches(0.4),
             "TASK CONTEXT · 任务情境",
             size=12, italic=True, color=TEAL,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(7.10), Inches(4.55), Inches(5.5),
             Inches(0.5),
             "招募「健康小助手」",
             size=20, bold=True, color=PRIMARY_DARK,
             font=FONT_TITLE_CN)
    add_text(slide, Inches(7.10), Inches(5.15), Inches(5.5),
             Inches(1.55),
             "AI 教师招募健康小助手任务情境，\n"
             "贯穿「了解不健康食物 → 不良饮食习惯 → 改善饮食」\n"
             "三阶健康小助手培训之旅",
             size=14, color=CHARCOAL, font=FONT_BODY_CN)
    food_apple(slide, 12.7, 1.95, 0.40)
    page_footer(slide, idx_total[0], idx_total[1],
                "01 教材及教法 · 整体设计思路")


# ===========================================================
# PART 01 - Page B: 语篇研读 What/Why/How（教学设计原文）
# ===========================================================
def slide_unit_objectives(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "语篇研读  ·  What / Why / How",
                "Text Study")

    # 三栏 What / Why / How，使用教学设计文档原文
    cols = [
        ("What", "讲了什么", PRIMARY,
         "本文是诊所简报类健康科普文，介绍健康饮食的重要性，"
         "指出常吃快餐、不吃早餐、过量吃甜食三种不良饮食习惯"
         "及其危害，并给出改善建议，点明健康饮食包含「吃健康"
         "食物」和「养成良好饮食习惯」两层含义。"),
        ("Why", "为什么写", ORANGE,
         "帮助学生认清不良饮食的危害，树立科学饮食观念，"
         "提升健康意识与自我管理能力，落实健康第一的"
         "育人理念。"),
        ("How", "怎么写的", TEAL,
         "文章采用 总—分—总 结构，用举例、因果分析"
         "提出观点与建议；语言简洁实用，适合七年级"
         "学生提取信息、模仿表达。"),
    ]
    box_w = Inches(4.10)
    for i, (en, cn, c, body) in enumerate(cols):
        x = Inches(0.55 + i * 4.20)
        add_round(slide, x, Inches(1.55), box_w, Inches(5.30), WHITE)
        # 顶部色块 + 大写英文 + 中文小注
        add_rect(slide, x, Inches(1.55), box_w, Inches(1.20), c)
        add_text(slide, x, Inches(1.55), box_w, Inches(0.45), cn,
                 size=18, bold=True, color=BUTTER,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, Inches(2.00), box_w, Inches(0.65), en,
                 size=42, bold=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        # 正文（教学设计原文）
        add_text(slide, x + Inches(0.30), Inches(3.00),
                 box_w - Inches(0.6), Inches(3.65),
                 body, size=16, color=CHARCOAL,
                 font=FONT_BODY_CN)
    food_apple(slide, 12.7, 1.95, 0.40)
    page_footer(slide, idx_total[0], idx_total[1],
                "01 教材及教法 · 语篇研读")


# ===========================================================
# PART 01 - Page C: 课时定位 + 主题情境 + 教法
# ===========================================================
def slide_lesson_position(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "课时定位 · 主题情境 · 教法说明",
                "Lesson Position · Context · Methodology")

    # 上半：课时定位
    add_round(slide, Inches(0.55), Inches(1.50), Inches(12.3),
              Inches(2.30), WHITE)
    add_rect(slide, Inches(0.55), Inches(1.50), Inches(0.18),
             Inches(2.30), PRIMARY)
    add_text(slide, Inches(0.85), Inches(1.60), Inches(11.5),
             Inches(0.4),
             "LESSON POSITIONING · 课时定位",
             size=12, italic=True, color=PRIMARY,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(0.85), Inches(1.95), Inches(11.5),
             Inches(0.5),
             "本课时为 Section B 阅读课（1a-1d）",
             size=20, bold=True, color=PRIMARY_DARK,
             font=FONT_TITLE_CN)
    add_text(slide, Inches(0.85), Inches(2.50), Inches(11.5),
             Inches(1.20),
             ["承接：Section A 食物词汇与简单表达 (I like / I don't like)",
              "本课：通过诊所简报类科普文学习 3 种不良饮食习惯",
              "拓展：为 Self-Check 综合运用与单元写作做铺垫"],
             size=14, color=CHARCOAL, font=FONT_BODY_CN)

    # 下半：主题情境 + 教法 双栏
    add_round(slide, Inches(0.55), Inches(3.95), Inches(6.05),
              Inches(2.90), WHITE)
    add_rect(slide, Inches(0.55), Inches(3.95), Inches(0.18),
             Inches(2.90), ORANGE)
    add_text(slide, Inches(0.85), Inches(4.05), Inches(5.5),
             Inches(0.4),
             "TASK CONTEXT · 主题情境",
             size=12, italic=True, color=ORANGE,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(0.85), Inches(4.40), Inches(5.5),
             Inches(0.45),
             "招募「健康小助手」",
             size=18, bold=True, color=PRIMARY_DARK,
             font=FONT_TITLE_CN)
    add_text(slide, Inches(0.85), Inches(4.90), Inches(5.5),
             Inches(1.85),
             "AI 教师发布招募任务，贯穿全课：\n"
             "  · 了解不健康食物\n"
             "  · 识别不良饮食习惯\n"
             "  · 提出改善建议",
             size=14, color=CHARCOAL, font=FONT_BODY_CN)

    add_round(slide, Inches(6.80), Inches(3.95), Inches(6.05),
              Inches(2.90), WHITE)
    add_rect(slide, Inches(6.80), Inches(3.95), Inches(0.18),
             Inches(2.90), TEAL)
    add_text(slide, Inches(7.10), Inches(4.05), Inches(5.5),
             Inches(0.4),
             "METHODOLOGY · 教法说明",
             size=12, italic=True, color=TEAL,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(7.10), Inches(4.40), Inches(5.5),
             Inches(0.45),
             "三段式英语学习活动观",
             size=18, bold=True, color=PRIMARY_DARK,
             font=FONT_TITLE_CN)
    add_text(slide, Inches(7.10), Inches(4.90), Inches(5.5),
             Inches(1.85),
             "  · 学习理解（Pre + 扫读 / 词汇激活）\n"
             "  · 应用实践（精读填表 / 复述操练）\n"
             "  · 迁移创新（输出建议 / 反思生活）",
             size=14, color=CHARCOAL, font=FONT_BODY_CN)
    food_burger(slide, 12.4, 1.85, 0.45)
    page_footer(slide, idx_total[0], idx_total[1],
                "01 教材及教法 · 课时定位")


# ===========================================================
# PART 02 — 学情分析（教学设计原文）
# ===========================================================
def slide_students(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "学情分析",
                "Student Analysis · Year 7")

    # 原文："我校七年级学生基础较薄弱，学生已掌握常见食物词汇..."
    # 把原文按语义切成 3 块：已有基础 / 存在困难 / 教学策略
    cards = [
        ("已有基础", "FOUNDATION", PRIMARY,
         "我校七年级学生基础较薄弱。"
         "学生已掌握常见食物词汇，能简单谈论饮食喜好和简单表达。"),
        ("存在困难", "GAPS", ORANGE,
         "但词汇量有限，不善于梳理「习惯—危害—原因—建议」的"
         "逻辑，口头与书面复述能力有待提升，对生活中的饮食选择"
         "缺乏理性判断。"),
        ("教学策略", "STRATEGY", TEAL,
         "需大量图片、表格、关键词等支架支撑，适合以"
         "任务驱动、重复操练、正向评价提升参与度。"),
    ]
    for i, (cn, en, c, body) in enumerate(cards):
        x = Inches(0.55 + i * 4.20)
        add_round(slide, x, Inches(1.55), Inches(4.10), Inches(5.30),
                  WHITE)
        add_rect(slide, x, Inches(1.55), Inches(4.10), Inches(0.95), c)
        add_text(slide, x, Inches(1.60), Inches(4.10), Inches(0.32),
                 en, size=12, italic=True, color=BUTTER,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, Inches(1.95), Inches(4.10), Inches(0.50),
                 cn, size=22, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        # 正文（教学设计原文片段）
        add_text(slide, x + Inches(0.30), Inches(2.75),
                 Inches(3.50), Inches(4.00),
                 body, size=15, color=CHARCOAL,
                 font=FONT_BODY_CN)
    food_cherry(slide, 12.7, 1.95, 0.45)
    page_footer(slide, idx_total[0], idx_total[1],
                "02 学情分析")


# ===========================================================
# PART 03 — 教学目标（核心素养四维）
# ===========================================================
def slide_objectives(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教学目标 · 紧扣英语学科核心素养",
                "Teaching Objectives — Core Competencies")
    add_text(slide, Inches(0.55), Inches(1.50), Inches(12.3),
             Inches(0.4),
             "依据英语学科核心素养，从 4 个维度设计教学目标",
             size=13, italic=True, color=GREY,
             font=FONT_BODY_CN)

    # 内容 = 教学设计文档 §3 教学目标分析 原文（逐字未改）
    cards = [
        ("01 语言能力", "Language Ability", PRIMARY, "apple",
         ["能认读、运用与饮食相关的词汇和短语，"
          "如 habit, fast food, improve 等",
          "能从文中提取 3 种不良饮食习惯、危害及建议",
          "能朗读并运用简单建议句型"]),
        ("02 思维品质", "Thinking Quality", ORANGE, "donut",
         ["能根据标题和图片等多模态信息预测文本内容，"
          "通过快速阅读提取关键信息，把握语篇大意",
          "能借助表格支架梳理「习惯—危害—原因—建议」逻辑关系",
          "能借助思维导图复述课文核心内容，"
          "理解谚语「You are what you eat.」的含义"]),
        ("03 文化意识", "Cultural Awareness", BUTTER, "cherry",
         ["能结合文本反思自身饮食习惯，"
          "用简单英语提出 1-2 条合理的饮食改进建议",
          "了解健康饮食常识，识别不健康食物与不良习惯，"
          "树立科学饮食、关爱身体的意识"]),
        ("04 学习能力", "Learning Ability", TEAL, "carrot",
         ["能在教师和同伴的支持下完成阅读任务，"
          "利用思维导图进行文章复述",
          "能积极参与课堂活动，逐步建立英语阅读的信心，"
          "养成良好的学习习惯"]),
    ]
    for i, (cn, en, c, mascot, items) in enumerate(cards):
        col, row = i % 2, i // 2
        x = Inches(0.47 + col * 6.30)
        y = Inches(2.05 + row * 2.45)
        add_round(slide, x, y, Inches(6.10), Inches(2.35), WHITE)
        add_rect(slide, x, y, Inches(0.18), Inches(2.35), c)
        cx_in = (x + Inches(0.65)) / 914400
        cy_in = (y + Inches(0.55)) / 914400
        if mascot == "apple":
            food_apple(slide, cx_in, cy_in, 0.55, body=c)
        elif mascot == "donut":
            food_donut(slide, cx_in, cy_in, 0.55, body=c)
        elif mascot == "cherry":
            food_cherry(slide, cx_in, cy_in, 0.55)
        elif mascot == "carrot":
            food_carrot(slide, cx_in, cy_in, 0.55)
        add_text(slide, x + Inches(1.20), y + Inches(0.20),
                 Inches(4.7), Inches(0.45),
                 cn, size=17, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(1.20), y + Inches(0.62),
                 Inches(4.7), Inches(0.30),
                 en, size=13, italic=True, color=GREY,
                 font=FONT_TITLE_EN, anchor=MSO_ANCHOR.MIDDLE)
        bullets = [f"·  {b}" for b in items]
        add_text(slide, x + Inches(0.4), y + Inches(1.00),
                 Inches(5.6), Inches(1.30), bullets,
                 size=14, color=CHARCOAL, font=FONT_BODY_CN)
    page_footer(slide, idx_total[0], idx_total[1],
                "03 教学目标")


# ===========================================================
# PART 03 — Page B: 教学重点、难点（教学设计原文）
# ===========================================================
def slide_keypoints(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教学重点 · 教学难点",
                "Key Points & Difficult Points")

    # 教学重点（左卡）— 教学设计原文 1 条，配大字号 + 关键短语提示
    add_round(slide, Inches(0.55), Inches(1.55), Inches(6.05),
              Inches(5.30), WHITE)
    add_rect(slide, Inches(0.55), Inches(1.55), Inches(6.05),
             Inches(0.95), PRIMARY)
    add_text(slide, Inches(0.55), Inches(1.60), Inches(6.05),
             Inches(0.32), "KEY POINT", size=12, italic=True,
             color=BUTTER, font=FONT_TITLE_EN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, Inches(0.55), Inches(1.95), Inches(6.05),
             Inches(0.50), "教学重点", size=24, bold=True,
             color=WHITE, font=FONT_TITLE_CN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # 教学设计原文："提取并梳理文中不良饮食习惯及相关建议，把握文章主旨与结构。"
    add_text(slide, Inches(0.95), Inches(2.85), Inches(0.6),
             Inches(0.55), "1", size=48, bold=True, color=PRIMARY,
             font=FONT_TITLE_EN, anchor=MSO_ANCHOR.TOP)
    add_text(slide, Inches(1.85), Inches(2.85), Inches(4.40),
             Inches(2.20),
             "提取并梳理文中不良饮食习惯及相关建议，\n"
             "把握文章主旨与结构。",
             size=18, color=CHARCOAL, font=FONT_BODY_CN)
    # 关键短语标签（取自教学设计原文核心概念）
    add_rect(slide, Inches(0.95), Inches(5.05), Inches(0.5),
             Inches(0.04), BUTTER)
    add_text(slide, Inches(0.95), Inches(5.20), Inches(5.30),
             Inches(0.4), "KEY CONCEPTS · 重点概念",
             size=13, italic=True, color=PRIMARY,
             font=FONT_TITLE_EN)
    chips = ["不良饮食习惯", "相关建议", "主旨与结构"]
    for k, ch in enumerate(chips):
        add_round(slide, Inches(0.95 + k * 1.75), Inches(5.65),
                  Inches(1.65), Inches(0.55), CREAM_DARK)
        add_text(slide, Inches(0.95 + k * 1.75), Inches(5.65),
                 Inches(1.65), Inches(0.55), ch, size=13,
                 bold=True, color=PRIMARY_DARK, font=FONT_TITLE_CN,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    food_burger(slide, 5.95, 1.95, 0.40)

    # 教学难点（右卡）— 教学设计原文 2 条，更舒展的间距
    add_round(slide, Inches(6.80), Inches(1.55), Inches(6.05),
              Inches(5.30), WHITE)
    add_rect(slide, Inches(6.80), Inches(1.55), Inches(6.05),
             Inches(0.95), ORANGE)
    add_text(slide, Inches(6.80), Inches(1.60), Inches(6.05),
             Inches(0.32), "DIFFICULT POINTS", size=12, italic=True,
             color=BUTTER, font=FONT_TITLE_EN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, Inches(6.80), Inches(1.95), Inches(6.05),
             Inches(0.50), "教学难点", size=24, bold=True,
             color=WHITE, font=FONT_TITLE_CN,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    diffs = [
        ("借助思维导图有条理地复述课文。",
         "MIND MAP RETELLING"),
        ("结合生活实际，用简单英语提出健康饮食建议。",
         "REAL-LIFE ADVICE"),
    ]
    for j, (d, en) in enumerate(diffs):
        y = Inches(2.85 + j * 2.00)
        # 大序号 + 副标 + 正文
        add_text(slide, Inches(7.15), y, Inches(0.7),
                 Inches(0.55), str(j + 1), size=48, bold=True,
                 color=ORANGE, font=FONT_TITLE_EN,
                 anchor=MSO_ANCHOR.TOP)
        add_text(slide, Inches(8.05), y, Inches(4.65),
                 Inches(0.40), en, size=13, italic=True,
                 color=ORANGE, font=FONT_TITLE_EN)
        add_text(slide, Inches(8.05), y + Inches(0.40),
                 Inches(4.65), Inches(1.55),
                 d, size=18, color=CHARCOAL, font=FONT_BODY_CN)
    food_donut(slide, 12.20, 1.95, 0.40)
    page_footer(slide, idx_total[0], idx_total[1],
                "03 教学目标 · 教学重难点")


# ===========================================================
# PART 04 — Page A: 4 步骤总览（仿参考 PDF 横排「一/二/三/四」）
# ===========================================================
def slide_procedures_overview(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教学过程 · 整体框架",
                "Teaching Procedures Overview")

    add_text(slide, Inches(0.55), Inches(1.50), Inches(12.3),
             Inches(0.4),
             "围绕「招募健康小助手」主线任务，按 4 步骤层层递进",
             size=13, italic=True, color=GREY, font=FONT_BODY_CN)

    # 教学步骤名称取自教学设计原文：Step 1 Leading in / Step 2 Pre-reading
    # / Step 3 While-reading / Step 4 Post-reading
    steps = [
        ("Step 1", "Leading in", "导入", PRIMARY,
         "AI 招募健康小助手 · 食物分类"),
        ("Step 2", "Pre-reading", "读前", ORANGE,
         "看图预测  ·  Make a prediction"),
        ("Step 3", "While-reading", "读中", TEAL,
         "扫读 · 精读填表 · 复述"),
        ("Step 4", "Post-reading", "读后", BUTTER,
         "复述  ·  总结  ·  作业"),
    ]
    box_w = Inches(2.95)
    gap = Inches(0.18)
    start_x = Inches(0.55)
    y = Inches(2.05)
    for i, (en_top, en_mid, cn_short, c, tag) in enumerate(steps):
        x = start_x + (box_w + gap) * i
        add_round(slide, x, y, box_w, Inches(3.00), WHITE)
        add_rect(slide, x, y, box_w, Inches(0.85), c)
        # Step 1-4 大字
        add_text(slide, x, y + Inches(0.05), box_w, Inches(0.75),
                 en_top, size=22, bold=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        # 中文短名（导入/读前/读中/读后）
        add_text(slide, x, y + Inches(1.00), box_w, Inches(0.50),
                 cn_short, size=20, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        # 英文阶段名
        add_text(slide, x, y + Inches(1.55), box_w, Inches(0.40),
                 en_mid, size=14, italic=True, color=GREY,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_rect(slide, x + Inches(1.30), y + Inches(2.10),
                 Inches(0.35), Inches(0.04), c)
        add_text(slide, x, y + Inches(2.30), box_w, Inches(0.60),
                 tag, size=13, color=CHARCOAL, font=FONT_BODY_CN,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if i < 3:
            arrow_x = x + box_w + Inches(0.01)
            arrow = slide.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW, arrow_x,
                y + Inches(1.30), Inches(0.16), Inches(0.30))
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = c
            arrow.line.fill.background()
            arrow.shadow.inherit = False

    # 底部活动观主线（教学设计原文：学习理解→应用实践→迁移创新）
    add_round(slide, Inches(0.55), Inches(5.40), Inches(12.3),
              Inches(1.40), CREAM_DARK)
    add_text(slide, Inches(0.85), Inches(5.50), Inches(11.7),
             Inches(0.40),
             "DESIGN PHILOSOPHY · 设计逻辑",
             size=13, italic=True, color=PRIMARY,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(0.85), Inches(5.85), Inches(11.7),
             Inches(0.50),
             "学习理解  →  应用实践  →  迁移创新",
             size=20, bold=True, color=PRIMARY_DARK,
             font=FONT_TITLE_CN, align=PP_ALIGN.CENTER)
    add_text(slide, Inches(0.85), Inches(6.40), Inches(11.7),
             Inches(0.40),
             "遵循 学思结合、用创为本 的英语学习活动观，分层设计活动",
             size=13, color=CHARCOAL, font=FONT_BODY_CN,
             align=PP_ALIGN.CENTER)
    page_footer(slide, idx_total[0], idx_total[1],
                "04 教学过程 · 整体框架")


# ===========================================================
# PART 04 — Step pages (一/二/三/四)
# ===========================================================
def step_page(step_num_cn, step_num_en, cn_title, en_title,
              color, activities, intent, screenshots, idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, f"{step_num_cn}、{cn_title}",
                f"Step {step_num_en} · {en_title}")

    # 左卡：教学活动 + 设计意图
    card_x = Inches(0.55)
    card_w = Inches(6.10)
    add_round(slide, card_x, Inches(1.55), card_w, Inches(5.30), WHITE)
    add_rect(slide, card_x, Inches(1.55), card_w, Inches(0.55), color)
    add_text(slide, card_x + Inches(0.30), Inches(1.55), card_w,
             Inches(0.55),
             f"Step {step_num_en} · {cn_title}",
             size=16, bold=True, color=WHITE,
             font=FONT_TITLE_CN, anchor=MSO_ANCHOR.MIDDLE)

    # ACTIVITIES — 自适应字号 + 行高，让稀疏内容也撑满左卡
    n_acts = len(activities)
    n_int = len(intent)
    CONTENT_TOP = 2.20
    CONTENT_BOTTOM = 6.75
    INNER_GAP = 0.30
    SECTION_TITLE_H = 0.40
    # 总可用 = CONTENT_BOTTOM - CONTENT_TOP - 2 个 SECTION_TITLE_H - INNER_GAP
    total_avail = (CONTENT_BOTTOM - CONTENT_TOP) - 2 * SECTION_TITLE_H - INNER_GAP
    # 按条目数比例分配 acts vs intent 区域
    total_lines = max(n_acts + n_int, 1)
    acts_share = total_avail * (n_acts / total_lines)
    intent_share = total_avail * (n_int / total_lines)
    # 行高：按各自份额平均
    row_h = max(0.40, min(0.75, acts_share / max(n_acts, 1)))
    intent_line_h = max(0.34, min(0.60, intent_share / max(n_int, 1)))
    # 字号：内容越少字越大
    acts_font = 16 if n_acts <= 2 else (15 if n_acts <= 4 else (13 if n_acts <= 5 else 12))
    intent_font = 14 if n_int <= 2 else (13 if n_int <= 3 else 12)

    acts_title_y = CONTENT_TOP
    acts_rows_top = CONTENT_TOP + SECTION_TITLE_H

    add_text(slide, card_x + Inches(0.40), Inches(acts_title_y),
             card_w - Inches(0.5), Inches(SECTION_TITLE_H),
             "教学活动 · ACTIVITIES",
             size=13, bold=True, color=color,
             font=FONT_TITLE_EN, italic=True,
             anchor=MSO_ANCHOR.MIDDLE)
    for i, act in enumerate(activities):
        y = Inches(acts_rows_top + i * row_h)
        add_oval(slide, card_x + Inches(0.40),
                 y + Inches(0.06), Inches(0.32), Inches(0.32), color)
        add_text(slide, card_x + Inches(0.40),
                 y + Inches(0.06), Inches(0.32), Inches(0.32),
                 str(i + 1), size=12, bold=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, card_x + Inches(0.90), y,
                 card_w - Inches(1.05), Inches(row_h), act,
                 size=acts_font, color=CHARCOAL,
                 font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)

    intent_top = acts_rows_top + n_acts * row_h + INNER_GAP
    intent_y = Inches(intent_top)
    add_rect(slide, card_x + Inches(0.40), intent_y,
             Inches(0.50), Inches(0.05), BUTTER)
    add_text(slide, card_x + Inches(0.40),
             intent_y + Inches(0.08),
             card_w - Inches(0.5), Inches(0.34),
             "设计意图 · DESIGN INTENT",
             size=13, bold=True, color=BUTTER,
             font=FONT_TITLE_EN, italic=True)
    for j, b in enumerate(intent):
        yy = intent_y + Inches(SECTION_TITLE_H + j * intent_line_h)
        add_oval(slide, card_x + Inches(0.45), yy + Inches(0.10),
                 Inches(0.18), Inches(0.18), BUTTER)
        add_text(slide, card_x + Inches(0.80), yy,
                 card_w - Inches(0.95), Inches(intent_line_h),
                 b, size=intent_font, color=CHARCOAL,
                 font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)

    # 右卡：阅读课件截图
    rcard_x = Inches(6.85)
    rcard_w = Inches(6.0)
    add_round(slide, rcard_x, Inches(1.55), rcard_w, Inches(5.30), WHITE)
    add_rect(slide, rcard_x, Inches(1.55), Inches(0.18), Inches(5.30),
             color)
    # v8: 去掉「COURSEWARE · 阅读课件实拍」副标 + 张数标注
    # 截图直接从右卡顶部 1.75in 开始占满到 6.80in（高 5.05in）

    # 右卡内可用区域：x=rcard_x+0.20 → rcard_x+rcard_w-0.20，y=1.75 → 6.80
    img_x = rcard_x + Inches(0.20)
    img_y_top = 1.75
    img_y_bottom = 6.80
    img_w_full = rcard_w - Inches(0.40)        # 整宽
    img_h_full = Inches(img_y_bottom - img_y_top)  # 整高 5.05

    n = len(screenshots)
    if n == 1:
        # 单张大图占满整个右卡可用区
        slide.shapes.add_picture(
            os.path.join(READING_DIR, screenshots[0]),
            img_x, Inches(img_y_top),
            width=img_w_full, height=img_h_full)
    elif n == 2:
        # 上下两张，各占一半高（每张 2.4in）
        h_each = (img_y_bottom - img_y_top - 0.20) / 2  # 2.425
        slide.shapes.add_picture(
            os.path.join(READING_DIR, screenshots[0]),
            img_x, Inches(img_y_top),
            width=img_w_full, height=Inches(h_each))
        slide.shapes.add_picture(
            os.path.join(READING_DIR, screenshots[1]),
            img_x, Inches(img_y_top + h_each + 0.20),
            width=img_w_full, height=Inches(h_each))
    elif n == 3:
        # 顶部 1 张大图（占 60% 高） + 下方 2 张并排（40% 高）
        top_h = (img_y_bottom - img_y_top - 0.20) * 0.55  # 2.67
        bot_h = (img_y_bottom - img_y_top - 0.20) * 0.45  # 2.18
        slide.shapes.add_picture(
            os.path.join(READING_DIR, screenshots[0]),
            img_x, Inches(img_y_top),
            width=img_w_full, height=Inches(top_h))
        bot_y = img_y_top + top_h + 0.20
        bot_w_each = (img_w_full / 914400 - 0.15) / 2
        slide.shapes.add_picture(
            os.path.join(READING_DIR, screenshots[1]),
            img_x, Inches(bot_y),
            width=Inches(bot_w_each), height=Inches(bot_h))
        slide.shapes.add_picture(
            os.path.join(READING_DIR, screenshots[2]),
            img_x + Inches(bot_w_each + 0.15), Inches(bot_y),
            width=Inches(bot_w_each), height=Inches(bot_h))
    else:
        # 4 张：2x2 网格占满
        cell_w = (img_w_full / 914400 - 0.15) / 2
        cell_h = (img_y_bottom - img_y_top - 0.20) / 2
        positions = [
            (img_x, Inches(img_y_top)),
            (img_x + Inches(cell_w + 0.15), Inches(img_y_top)),
            (img_x, Inches(img_y_top + cell_h + 0.20)),
            (img_x + Inches(cell_w + 0.15),
             Inches(img_y_top + cell_h + 0.20)),
        ]
        for pos, fn in zip(positions, screenshots[:4]):
            slide.shapes.add_picture(
                os.path.join(READING_DIR, fn), pos[0], pos[1],
                width=Inches(cell_w), height=Inches(cell_h))

    page_footer(slide, idx_total[0], idx_total[1],
                f"04 教学过程 · Step {step_num_en} {cn_title}")


# ===========================================================
# PART 04 — Homework page（仿参考 PDF 第 4 页）
# ===========================================================
def slide_evaluation(idx_total):
    """PART 05 教学评价 — 教学设计 §6 原文 + 板书设计"""
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教学评价 · 板书设计",
                "Evaluation · Blackboard Design")

    # 顶部 banner — 教学评价设计 §6 原文核心
    add_round(slide, Inches(0.55), Inches(1.55), Inches(12.30),
              Inches(1.20), WHITE)
    add_rect(slide, Inches(0.55), Inches(1.55), Inches(0.18),
             Inches(1.20), PRIMARY)
    add_text(slide, Inches(0.85), Inches(1.65), Inches(11.5),
             Inches(0.4),
             "EVALUATION · 教学评价设计",
             size=12, italic=True, color=PRIMARY,
             font=FONT_TITLE_EN)
    # 原文："本课评价紧扣新课标理念，坚持「教-学-评」一体化..."
    add_text(slide, Inches(0.85), Inches(2.00), Inches(11.5),
             Inches(0.70),
             "本课评价紧扣新课标理念，坚持「教-学-评」一体化，"
             "以核心素养为导向，采用过程性和激励性等多元过程性评价，贯穿学习全流程。",
             size=14, color=CHARCOAL, font=FONT_BODY_CN)

    # 三栏：课前预习 / 课中过程 / 读后展示（教学设计原文）
    cards = [
        ("课前预习", "Pre-class", PRIMARY,
         "评价食物词汇掌握、健康食物分类、"
         "预习任务完成度，诊断学情。"),
        ("课中过程", "In-class", ORANGE,
         "关注课堂参与、阅读信息提取、"
         "语言表达准确性、逻辑思维表现。"),
        ("读后展示", "Post-class", TEAL,
         "复述活动展示与互评，"
         "落实「教-学-评」一体化。"),
    ]
    for i, (cn, en, c, body) in enumerate(cards):
        x = Inches(0.55 + i * 4.20)
        add_round(slide, x, Inches(2.95), Inches(4.10), Inches(2.20),
                  WHITE)
        add_rect(slide, x, Inches(2.95), Inches(4.10), Inches(0.85), c)
        add_text(slide, x, Inches(3.00), Inches(4.10), Inches(0.30),
                 en, size=13, italic=True, color=BUTTER,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, Inches(3.30), Inches(4.10), Inches(0.45),
                 cn, size=22, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(0.30), Inches(4.00),
                 Inches(3.50), Inches(1.10),
                 body, size=15, color=CHARCOAL,
                 font=FONT_BODY_CN)

    # 底部：板书设计（教学设计原文）
    add_round(slide, Inches(0.55), Inches(5.30), Inches(12.30),
              Inches(1.55), CREAM_DARK)
    add_text(slide, Inches(0.85), Inches(5.40), Inches(11.5),
             Inches(0.4),
             "BLACKBOARD DESIGN · 板书设计",
             size=13, italic=True, color=PRIMARY_DARK,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(0.85), Inches(5.75), Inches(11.5),
             Inches(0.5),
             "汉堡分层结构  ·  what  →  why  →  how",
             size=18, bold=True, color=PRIMARY_DARK,
             font=FONT_TITLE_CN)
    # 原文："以汉堡的分层结构对应教学逻辑线..."
    add_text(slide, Inches(0.85), Inches(6.30), Inches(11.5),
             Inches(0.55),
             "以汉堡的分层结构对应教学逻辑线，"
             "用「what-why-how」结构帮学生建立文本逻辑框架和复述框架，"
             "契合 Eat well 饮食主题，让抽象的健康饮食概念变得直观。",
             size=12, color=CHARCOAL, font=FONT_BODY_CN)
    food_burger(slide, 12.45, 1.95, 0.45)
    page_footer(slide, idx_total[0], idx_total[1],
                "05 教学评价 · 板书设计")


# ===========================================================
# Final — Thank You
# ===========================================================
def slide_thanks(idx_total):
    slide = prs.slides.add_slide(BLANK)
    add_rect(slide, 0, 0, SW, SH, NAVY)
    add_oval(slide, Inches(-2), Inches(-2), Inches(5), Inches(5), PRIMARY)
    add_oval(slide, Inches(10.5), Inches(5), Inches(4), Inches(4), ORANGE)
    add_oval(slide, Inches(2), Inches(5.5), Inches(1), Inches(1), BUTTER)
    add_oval(slide, Inches(11.5), Inches(0.6), Inches(0.8), Inches(0.8),
             PINK)
    add_text(slide, 0, Inches(2.4), SW, Inches(1.4),
             "Thank You", size=88, bold=True, color=WHITE,
             font=FONT_TITLE_EN, align=PP_ALIGN.CENTER)
    add_text(slide, 0, Inches(3.8), SW, Inches(0.6),
             "敬请各位评委专家批评指正",
             size=22, color=CREAM_DARK, font=FONT_TITLE_CN,
             align=PP_ALIGN.CENTER)
    add_rect(slide, Inches(6.2), Inches(4.65), Inches(0.9),
             Inches(0.04), BUTTER)
    add_text(slide, 0, Inches(4.85), SW, Inches(0.4),
             "You are what you eat.",
             size=18, italic=True, color=BUTTER,
             font=FONT_TITLE_EN, align=PP_ALIGN.CENTER)
    food_apple(slide, 3.4, 6.0, 0.8)
    food_burger(slide, 4.7, 6.0, 0.9)
    food_donut(slide, 6.0, 6.0, 0.85)
    food_carrot(slide, 7.2, 6.0, 0.8)
    food_cherry(slide, 8.4, 6.0, 0.85)
    add_text(slide, 0, Inches(6.85), SW, Inches(0.4),
             "厦门市莲河中学  ·  蔡 燕 慧",
             size=13, color=CREAM_DARK, font=FONT_BODY_CN,
             align=PP_ALIGN.CENTER)


# ===========================================================
# Step 内容：100% 取自教学设计文档原文（§5 教学过程设计）
# ===========================================================
# Step 1 Leading in
STEP1_ACTS = [
    "【预习导学案】（课前完成）",
    "Watch a video and show the task：A Healthy Helper Wanted",
    "Look and classify：classify healthy and unhealthy food.",
]
STEP1_INTENT = [
    "通过课前思维导图预习案，把零散信息转化为有条理的逻辑链",
    "AI 教师招募健康小助手任务情境贯穿全课",
    "课前热身，激发学生兴趣，激活已有的语言储备",
]

# Step 2 Pre-reading
STEP2_ACTS = [
    "Make a prediction according to the picture and title.",
]
STEP2_INTENT = [
    "观察标题与图片，预测文章主旨大意",
    "训练预测策略，扫清阅读障碍",
    "为文本理解做好准备",
]

# Step 3 While-reading（教学设计原文按 4 个子环节展开）
# 子页 a — 扫读 + 找出 3 种不良习惯
STEP3A_ACTS = [
    "Fast reading.",
    "Underline the key sentences of each paragraph.",
    "Choose the structure of this passage.",
    "Find out three poor eating habits and recite them.",
]
STEP3A_INTENT = [
    "通过寻找段落关键句、判断文本结构、找出不良饮食习惯",
    "训练略读获取段落大意、数要点的能力",
    "落实信息筛选目标",
]

# 子页 b — Careful reading Para 2
STEP3B_ACTS = [
    "Careful reading - Para 2",
    "Read Para 2 and fill in the table.",
    "Recite sentences about「result-reason-advice」",
]
STEP3B_INTENT = [
    "引导学生精读第二段，以表格为工具，渗透阅读技巧",
    "帮助学生理解「不良习惯-后果-原因-建议」语篇结构",
    "为后续段落学习搭建清晰支架，从「信息提取」到「语言内化」",
]

# 子页 c — Careful reading Para 3 & 4 + Retell
STEP3C_ACTS = [
    "Careful reading - Para 3 & 4.",
    "Read Para 3 & 4 and fill in the table.",
    "Retell the two paragraphs with the help of the sentences.",
    "Some people…You may…Because…We can/could…",
    "If you…You will…  Because…  Why not…?",
    "Read Para 3 & 4 and answer questions.",
]
STEP3C_INTENT = [
    "学生自主运用定位信息和梳理逻辑的阅读策略",
    "通过分组复述任务，提供两种句型支架",
    "学生依托表格逻辑框架清晰复述，"
    "实现从「信息内化」到「口头输出」的进阶",
]

# 子页 d — Careful reading Para 5 + Deep thinking
STEP3D_ACTS = [
    "Careful reading - Para 5.",
    "Read Para 1 & 5 and answer the question.",
    "Deep thinking：How can we eat well?",
]
STEP3D_INTENT = [
    "处理 it 指代题（链接中考题型），夯实语言基础",
    "通过谚语「You are what you eat.」引发深层思考，"
    "了解英语文化中的健康表达",
    "整合首尾段信息，提取「健康饮食」定义；"
    "鼓励反思自身饮食习惯，提供饮食建议",
]

# Step 4 Post-reading
STEP4_ACTS = [
    "Retell the article according to the mind map.",
    "Show and evaluate.",
    "Make a summary by themselves.",
    "Homework（配上课后分层巩固单）",
]
STEP4_INTENT = [
    "思维导图将文章逻辑脉络可视化，搭建复述支架，降低输出难度",
    "分层复述任务，让每个学生都有明确的输出目标，实现全员语言输出",
    "学生根据板书做总结，老师强调 You are what you eat. "
    "渗透学科核心育人价值",
    "完成课后分层拓展单（涵盖单选、看图写句等中考题型），"
    "巩固课堂所学",
]


# ===========================================================
# main
# ===========================================================
def main():
    global CURRENT_PART
    plan = [
        # (entry, part_idx)
        ("cover", None),                    # 1 封面
        ("unit_theme", 1),                  # 2 PART01-A 整体设计思路
        ("unit_objectives", 1),             # 3 PART01-B 语篇研读 What/Why/How
        ("students", 2),                    # 4 PART02 学情分析
        ("objectives", 3),                  # 5 PART03-A 教学目标
        ("keypoints", 3),                   # 6 PART03-B 教学重难点
        ("procedures_overview", 4),         # 7 PART04 教学过程总览
        ("step1", 4),                       # 8 Step 1 Leading in
        ("step2", 4),                       # 9 Step 2 Pre-reading
        ("step3a", 4),                      # 10 Step 3a 扫读+找3种习惯
        ("step3b", 4),                      # 11 Step 3b 精读 Para 2
        ("step3c", 4),                      # 12 Step 3c 精读 Para 3&4 + 复述
        ("step3d", 4),                      # 13 Step 3d 精读 Para 5 + 深思
        ("step4", 4),                       # 14 Step 4 Post-reading
        ("evaluation", 5),                  # 15 PART05 教学评价 + 板书
        ("thanks", None),                   # 16 Thank You
    ]
    cur = 0
    for entry, part_idx in plan:
        cur += 1
        idx_total = (cur, TOTAL)
        CURRENT_PART = part_idx
        if entry == "cover":
            slide_cover(idx_total)
        elif entry == "unit_theme":
            slide_unit_theme(idx_total)
        elif entry == "unit_objectives":
            slide_unit_objectives(idx_total)
        elif entry == "students":
            slide_students(idx_total)
        elif entry == "objectives":
            slide_objectives(idx_total)
        elif entry == "keypoints":
            slide_keypoints(idx_total)
        elif entry == "procedures_overview":
            slide_procedures_overview(idx_total)
        elif entry == "step1":
            # 课件 03/04/05/06 是 Step 1 的真实内容：
            # slide03 招募海报、slide04 培训之旅 1、slide05 食物分类、slide06 health/unhealth 追问
            step_page("Step 1", "1", "Leading in", "导入",
                      PRIMARY, STEP1_ACTS, STEP1_INTENT,
                      ["slide03.png", "slide05.png", "slide06.png"],
                      idx_total)
        elif entry == "step2":
            # 课件 08 是唯一的 Pre-reading 预测页
            step_page("Step 2", "2", "Pre-reading", "读前预测",
                      ORANGE, STEP2_ACTS, STEP2_INTENT,
                      ["slide08.png"], idx_total)
        elif entry == "step3a":
            # 课件 09 划关键句 + 判结构；课件 10 找 3 种 poor habits
            step_page("Step 3a", "3a",
                      "While-reading · Fast reading",
                      "扫读 · 找 3 种不良饮食习惯",
                      TEAL, STEP3A_ACTS, STEP3A_INTENT,
                      ["slide09.png", "slide10.png"], idx_total)
        elif entry == "step3b":
            # 课件 11 Para 2 表格；课件 12 Memory time 背一背
            step_page("Step 3b", "3b",
                      "While-reading · Careful Para 2",
                      "精读第二段 · 填表 · 背诵",
                      TEAL, STEP3B_ACTS, STEP3B_INTENT,
                      ["slide11.png", "slide12.png"], idx_total)
        elif entry == "step3c":
            # 课件 13 Para 3&4 阅读；课件 14 Retell 表格 + 句型；课件 16 Para 4 答题
            step_page("Step 3c", "3c",
                      "While-reading · Careful Para 3 & 4 + Retell",
                      "精读第三、四段 · 复述",
                      TEAL, STEP3C_ACTS, STEP3C_INTENT,
                      ["slide13.png", "slide14.png", "slide16.png"],
                      idx_total)
        elif entry == "step3d":
            # 课件 15 it 指代题；课件 17 Para 1&5 整合；课件 18 谚语；课件 20 Deep thinking
            step_page("Step 3d", "3d",
                      "While-reading · Para 5 + Deep thinking",
                      "精读第五段 · 深层思考",
                      TEAL, STEP3D_ACTS, STEP3D_INTENT,
                      ["slide15.png", "slide17.png", "slide18.png",
                       "slide20.png"], idx_total)
        elif entry == "step4":
            # 课件 21 思维导图复述；课件 22 评分量规；课件 23 分层作业
            step_page("Step 4", "4", "Post-reading", "读后",
                      BUTTER, STEP4_ACTS, STEP4_INTENT,
                      ["slide21.png", "slide22.png", "slide23.png"],
                      idx_total)
        elif entry == "evaluation":
            slide_evaluation(idx_total)
        elif entry == "thanks":
            slide_thanks(idx_total)

    prs.save(OUT_PATH)
    print(f"Saved: {OUT_PATH}")
    print(f"Total slides: {TOTAL}")


if __name__ == "__main__":
    main()

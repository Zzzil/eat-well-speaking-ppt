"""Build 说课 PPT v6 — 严格照搬参考 PDF 流程
Topic: Unit 4 Eat Well Section B 1a-1d (莲河中学 蔡燕慧 教学设计)

PDF 真实流程（来自 OCR）：
封面 (含 5 PART 列表作为目录)
PART 01 教材及教法
  · 单元主题分析  (主题类属 + 单元板块 + 主题认知)
  · 单元整体目标设计  (4 列：阅读 / 视频 / 实践 / 网络)
  · 课时定位 + 主题情境 + 教法说明
PART 02 学情分析
PART 03 教学目标 (课时目标)
PART 04 教学过程
  · 4 步骤总览（一/二/三/四 横排）
  · Step 一  主题情境导入
  · Step 二  感知规则（Pre + 扫读）
  · Step 三  练习运用（精读 + 复述）
  · Step 四  迁移创造（输出）
  · 作业布置 Homework
PART 05 教学反思
Thank You
共 14 页
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

BASE = r"C:\Users\Oo\Desktop\zzz\说课"
READING_DIR = os.path.join(BASE, "01_阅读课截图")
OUT_PATH = os.path.join(BASE, "03_输出", "v6_说课课件.pptx")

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
TOTAL = 14


def page_header(slide, title, subtitle=None):
    """页头 — 模仿参考 PDF：左上角圆角 PART · 0X 标签 + 主标题"""
    if CURRENT_PART is not None:
        add_round(slide, Inches(0.55), Inches(0.45), Inches(1.55),
                  Inches(0.55), GOLD)
        add_text(slide, Inches(0.55), Inches(0.45), Inches(1.55),
                 Inches(0.55), f"PART · 0{CURRENT_PART}",
                 size=14, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, Inches(2.25), Inches(0.40), Inches(9.0),
                 Inches(0.65), title, size=26, bold=True,
                 color=PRIMARY_DARK, font=FONT_TITLE_CN,
                 anchor=MSO_ANCHOR.MIDDLE)
        if subtitle:
            add_text(slide, Inches(2.25), Inches(1.05), Inches(9.0),
                     Inches(0.30), subtitle, size=12, italic=True,
                     color=GREY, font=FONT_TITLE_EN,
                     anchor=MSO_ANCHOR.MIDDLE)
    else:
        add_text(slide, Inches(0.55), Inches(0.45), Inches(11.4),
                 Inches(0.55), title, size=26, bold=True,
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
             size=11, color=WHITE, anchor=MSO_ANCHOR.MIDDLE,
             font=FONT_BODY_CN)
    if section:
        add_text(slide, Inches(7.5), Inches(7.08), Inches(3.5),
                 Inches(0.4), section, size=11, color=BUTTER,
                 anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT,
                 font=FONT_BODY_CN, italic=True)
    add_text(slide, Inches(11.4), Inches(7.08), Inches(1.6), Inches(0.4),
             f"{idx} / {total}", size=11, color=WHITE,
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
        ("01", "教材及教法", "Textbook & Teaching"),
        ("02", "学情分析", "Student Analysis"),
        ("03", "教学目标", "Teaching Objectives"),
        ("04", "教学过程", "Teaching Procedures"),
        ("05", "教学反思", "Reflection"),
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
                 Inches(0.4), cn, size=15, bold=True,
                 color=PRIMARY_DARK, font=FONT_TITLE_CN)
        add_text(slide, Inches(9.85), y + Inches(0.36), Inches(2.7),
                 Inches(0.3), en, size=10, italic=True, color=GREY,
                 font=FONT_TITLE_EN)

    # 底部说课人信息
    add_text(slide, Inches(0.7), Inches(6.55), Inches(8), Inches(0.35),
             "厦门市莲河中学  ·  蔡 燕 慧",
             size=14, color=CREAM_DARK, font=FONT_BODY_CN)


# ===========================================================
# PART 01 - Page A: 单元主题分析
# ===========================================================
def slide_unit_theme(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "单元主题分析", "Unit Theme Analysis")

    # 主题类属  | 单元板块  | 主题认知  三栏
    cards = [
        ("主题类属", "Theme",
         ["话题：人与自我 · 生活与学习",
          "主题群：健康生活方式",
          "子主题：健康饮食习惯"]),
        ("单元板块", "Sections",
         ["Section A 食物词汇 + 简单表达",
          "Section B 阅读：饮食习惯与健康（本课）",
          "Self-Check 综合运用"]),
        ("主题认知", "Awareness",
         ["了解健康饮食常识",
          "识别不良饮食与危害",
          "树立科学饮食、关爱身体的意识"]),
    ]
    for i, (cn, en, items) in enumerate(cards):
        x = Inches(0.55 + i * 4.20)
        add_round(slide, x, Inches(1.55), Inches(4.10), Inches(5.30),
                  WHITE)
        add_rect(slide, x, Inches(1.55), Inches(4.10), Inches(0.75),
                 PRIMARY)
        add_text(slide, x, Inches(1.55), Inches(4.10), Inches(0.45),
                 en, size=12, italic=True, color=BUTTER,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, Inches(1.85), Inches(4.10), Inches(0.45),
                 cn, size=22, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        for j, it in enumerate(items):
            yy = Inches(2.65 + j * 1.20)
            add_oval(slide, x + Inches(0.25), yy + Inches(0.18),
                     Inches(0.30), Inches(0.30), PRIMARY)
            add_text(slide, x + Inches(0.25), yy + Inches(0.18),
                     Inches(0.30), Inches(0.30), str(j + 1),
                     size=12, bold=True, color=WHITE,
                     font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE)
            add_text(slide, x + Inches(0.65), yy, Inches(3.30),
                     Inches(1.10), it, size=14, color=CHARCOAL,
                     font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)
    food_apple(slide, 12.7, 1.85, 0.40)
    page_footer(slide, idx_total[0], idx_total[1],
                "01 教材及教法 · 单元主题分析")


# ===========================================================
# PART 01 - Page B: 单元整体目标设计  (仿参考 PDF 4 列布局)
# ===========================================================
def slide_unit_objectives(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "单元整体目标设计",
                "Unit-level Learning Objectives")

    # 顶部引导语
    add_text(slide, Inches(0.55), Inches(1.50), Inches(12.3),
             Inches(0.4),
             "经过本单元的学习，学生能够：",
             size=15, bold=True, color=PRIMARY_DARK,
             font=FONT_BODY_CN)

    # 4 列：通过阅读 / 视频音频 / 实践 / 网络
    cols = [
        ("通过阅读", "READING",
         ["掌握 20 个以上饮食相关词汇",
          "提取 3 种不良饮食习惯及建议",
          "把握 What-Why-How 文本结构"]),
        ("通过视频", "VIDEO/AUDIO",
         ["感知目标语法、句子重音",
          "归纳健康饮食表达规律",
          "在情境中正确使用建议句型"]),
        ("通过实践", "PRACTICE",
         ["填写「习惯-危害-原因-建议」表格",
          "复述课文核心内容",
          "结合自身举例改进饮食习惯"]),
        ("利用网络", "NETWORK",
         ["拓展食物文化背景知识",
          "完成课后采访 / 视频任务",
          "向同学分享健康饮食经验"]),
    ]
    color_map = [PRIMARY, ORANGE, BUTTER, TEAL]
    box_w = Inches(2.95)
    for i, (cn, en, items) in enumerate(cols):
        x = Inches(0.55 + i * 3.13)
        c = color_map[i]
        add_round(slide, x, Inches(2.05), box_w, Inches(4.65),
                  WHITE)
        add_rect(slide, x, Inches(2.05), box_w, Inches(0.85), c)
        add_text(slide, x, Inches(2.10), box_w, Inches(0.32), en,
                 size=11, italic=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, Inches(2.40), box_w, Inches(0.45), cn,
                 size=20, bold=True, color=WHITE, font=FONT_TITLE_CN,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        for j, it in enumerate(items):
            yy = Inches(3.10 + j * 1.10)
            add_rect(slide, x + Inches(0.25), yy + Inches(0.18),
                     Inches(0.18), Inches(0.18), c)
            add_text(slide, x + Inches(0.5), yy, box_w - Inches(0.55),
                     Inches(1.0), it, size=13, color=CHARCOAL,
                     font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)
    page_footer(slide, idx_total[0], idx_total[1],
                "01 教材及教法 · 单元整体目标")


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
# PART 02 — 学情分析
# ===========================================================
def slide_students(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "学情分析",
                "Student Analysis · Year 7")

    cards = [
        ("已有基础", "FOUNDATION", PRIMARY,
         ["已掌握常见食物词汇 (food / fruit / vegetable…)",
          "能简单谈论饮食喜好 (I like / I don't like)",
          "对食物话题感兴趣，参与度较高"]),
        ("存在困难", "GAPS", ORANGE,
         ["habit / improve / fast food 等新词输出弱",
          "不善于梳理「习惯-危害-原因-建议」逻辑链",
          "对生活中的饮食选择缺乏理性判断"]),
        ("应对策略", "STRATEGIES", TEAL,
         ["图片 / 表格 / 思维导图等多元支架",
          "任务驱动 + 重复操练，提升参与度",
          "正向激励性评价，建立阅读自信"]),
    ]
    for i, (cn, en, c, items) in enumerate(cards):
        x = Inches(0.55 + i * 4.20)
        add_round(slide, x, Inches(1.55), Inches(4.10), Inches(5.30),
                  WHITE)
        add_rect(slide, x, Inches(1.55), Inches(4.10), Inches(0.85), c)
        add_text(slide, x, Inches(1.60), Inches(4.10), Inches(0.32),
                 en, size=11, italic=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, Inches(1.95), Inches(4.10), Inches(0.45),
                 cn, size=22, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        for j, it in enumerate(items):
            yy = Inches(2.75 + j * 1.30)
            add_oval(slide, x + Inches(0.25), yy + Inches(0.18),
                     Inches(0.30), Inches(0.30), c)
            add_text(slide, x + Inches(0.25), yy + Inches(0.18),
                     Inches(0.30), Inches(0.30), str(j + 1),
                     size=12, bold=True, color=WHITE,
                     font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE)
            add_text(slide, x + Inches(0.65), yy, Inches(3.30),
                     Inches(1.20), it, size=14, color=CHARCOAL,
                     font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)
    food_cherry(slide, 12.7, 1.85, 0.45)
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
             "依据《义务教育英语课程标准（2022 年版 2025 修订）》，从 4 个维度设计目标",
             size=13, italic=True, color=GREY,
             font=FONT_BODY_CN)

    cards = [
        ("01 语言能力", "Language Ability", PRIMARY, "apple",
         ["掌握 habit / fast food / improve 等核心词",
          "提取 3 种不良饮食习惯及建议",
          "运用 Why not…? / We can… 句型"]),
        ("02 思维品质", "Thinking Quality", ORANGE, "donut",
         ["据标题、图片预测文本主旨",
          "梳理「习惯-危害-原因-建议」逻辑链",
          "理解 \"You are what you eat\" 内涵"]),
        ("03 文化意识", "Cultural Awareness", BUTTER, "cherry",
         ["反思自身饮食习惯",
          "树立科学饮食、关爱身体意识"]),
        ("04 学习能力", "Learning Ability", TEAL, "carrot",
         ["在支持下完成阅读任务",
          "利用思维导图复述文章",
          "建立英语阅读自信"]),
    ]
    for i, (cn, en, c, mascot, items) in enumerate(cards):
        col, row = i % 2, i // 2
        x = Inches(0.47 + col * 6.30)
        y = Inches(2.05 + row * 2.45)
        add_round(slide, x, y, Inches(6.10), Inches(2.30), WHITE)
        add_rect(slide, x, y, Inches(0.18), Inches(2.30), c)
        # 食物 mascot 替代号码徽章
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
                 cn, size=18, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(1.20), y + Inches(0.62),
                 Inches(4.7), Inches(0.30),
                 en, size=11, italic=True, color=GREY,
                 font=FONT_TITLE_EN, anchor=MSO_ANCHOR.MIDDLE)
        bullets = [f"·  {b}" for b in items]
        add_text(slide, x + Inches(0.4), y + Inches(1.05),
                 Inches(5.6), Inches(1.20), bullets,
                 size=13, color=CHARCOAL, font=FONT_BODY_CN)
    page_footer(slide, idx_total[0], idx_total[1],
                "03 教学目标")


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

    # 横排 4 步骤（模仿参考 PDF 第 3 页）
    steps = [
        ("一", "主题情境导入", "Lead-in", PRIMARY, "≈ 5 min",
         "AI 招募 · 食物分类"),
        ("二", "感知文本规则", "Pre + Skim", ORANGE, "≈ 8 min",
         "看图预测 · 扫读结构"),
        ("三", "练习语言运用", "Careful Read", TEAL, "≈ 20 min",
         "填表 · 精读 · 复述"),
        ("四", "迁移创造表达", "Output", BUTTER, "≈ 10 min",
         "深思 · 升华 · 输出"),
    ]
    box_w = Inches(2.95)
    gap = Inches(0.18)
    start_x = Inches(0.55)
    y = Inches(2.05)
    for i, (num, cn, en, c, dur, tag) in enumerate(steps):
        x = start_x + (box_w + gap) * i
        add_round(slide, x, y, box_w, Inches(3.00), WHITE)
        # 顶部色条
        add_rect(slide, x, y, box_w, Inches(0.85), c)
        # 大写中文序数
        add_text(slide, x, y + Inches(0.05), box_w, Inches(0.75),
                 num, size=44, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        # 中文标题
        add_text(slide, x, y + Inches(1.00), box_w, Inches(0.50),
                 cn, size=20, bold=True, color=PRIMARY_DARK,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        # 英文
        add_text(slide, x, y + Inches(1.55), box_w, Inches(0.30),
                 en, size=12, italic=True, color=GREY,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        # 时长
        add_text(slide, x, y + Inches(1.95), box_w, Inches(0.30),
                 dur, size=12, italic=True, color=c,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_rect(slide, x + Inches(1.30), y + Inches(2.30),
                 Inches(0.35), Inches(0.04), c)
        add_text(slide, x, y + Inches(2.45), box_w, Inches(0.45),
                 tag, size=13, color=CHARCOAL, font=FONT_BODY_CN,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        # 步骤间向右箭头
        if i < 3:
            arrow_x = x + box_w + Inches(0.01)
            arrow = slide.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW, arrow_x,
                y + Inches(1.30), Inches(0.16), Inches(0.30))
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = c
            arrow.line.fill.background()
            arrow.shadow.inherit = False

    # 底部活动观主线
    add_round(slide, Inches(0.55), Inches(5.40), Inches(12.3),
              Inches(1.40), CREAM_DARK)
    add_text(slide, Inches(0.85), Inches(5.50), Inches(11.7),
             Inches(0.40),
             "DESIGN PHILOSOPHY · 设计逻辑",
             size=11, italic=True, color=PRIMARY,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(0.85), Inches(5.85), Inches(11.7),
             Inches(0.50),
             "学习理解  →  应用实践  →  迁移创新",
             size=20, bold=True, color=PRIMARY_DARK,
             font=FONT_TITLE_CN, align=PP_ALIGN.CENTER)
    add_text(slide, Inches(0.85), Inches(6.40), Inches(11.7),
             Inches(0.40),
             "「招募健康小助手」主题情境贯穿全课，落实英语学科核心素养",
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

    # ACTIVITIES
    n_acts = len(activities)
    n_int = len(intent)
    CONTENT_TOP = 2.20
    CONTENT_BOTTOM = 6.75
    INNER_GAP = 0.20
    SECTION_TITLE_H = 0.34
    INTENT_LINE_H = 0.32
    intent_body_h = n_int * INTENT_LINE_H + 0.10
    intent_block_h = SECTION_TITLE_H + 0.12 + intent_body_h
    avail_for_acts = (CONTENT_BOTTOM - CONTENT_TOP) - INNER_GAP - intent_block_h
    acts_title_h = SECTION_TITLE_H
    acts_rows_top = CONTENT_TOP + acts_title_h
    avail_rows = avail_for_acts - acts_title_h
    if avail_rows < 0.34 * n_acts:
        avail_rows = 0.34 * n_acts
    row_h = max(0.34, min(0.55, avail_rows / max(n_acts, 1)))
    acts_font = 12 if n_acts >= 6 else 13

    add_text(slide, card_x + Inches(0.40), Inches(CONTENT_TOP),
             card_w - Inches(0.5), Inches(acts_title_h),
             "教学活动 · ACTIVITIES",
             size=12, bold=True, color=color,
             font=FONT_TITLE_EN, italic=True,
             anchor=MSO_ANCHOR.MIDDLE)
    for i, act in enumerate(activities):
        y = Inches(acts_rows_top + i * row_h)
        add_oval(slide, card_x + Inches(0.40),
                 y + Inches(0.04), Inches(0.30), Inches(0.30), color)
        add_text(slide, card_x + Inches(0.40),
                 y + Inches(0.04), Inches(0.30), Inches(0.30),
                 str(i + 1), size=11, bold=True, color=WHITE,
                 font=FONT_TITLE_EN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, card_x + Inches(0.85), y,
                 card_w - Inches(1.0), Inches(row_h), act,
                 size=acts_font, color=CHARCOAL,
                 font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)

    intent_top = acts_rows_top + n_acts * row_h + INNER_GAP
    if intent_top + intent_block_h > CONTENT_BOTTOM:
        intent_top = CONTENT_BOTTOM - intent_block_h
    intent_y = Inches(intent_top)
    add_rect(slide, card_x + Inches(0.40), intent_y,
             Inches(0.40), Inches(0.04), BUTTER)
    add_text(slide, card_x + Inches(0.40),
             intent_y + Inches(0.06),
             card_w - Inches(0.5), Inches(0.30),
             "设计意图 · DESIGN INTENT",
             size=12, bold=True, color=BUTTER,
             font=FONT_TITLE_EN, italic=True)
    intent_lines = [f"·  {b}" for b in intent]
    add_text(slide, card_x + Inches(0.40),
             intent_y + Inches(0.40),
             card_w - Inches(0.5), Inches(intent_body_h),
             intent_lines, size=12, color=CHARCOAL,
             font=FONT_BODY_CN)

    # 右卡：阅读课件截图
    rcard_x = Inches(6.85)
    rcard_w = Inches(6.0)
    add_round(slide, rcard_x, Inches(1.55), rcard_w, Inches(5.30), WHITE)
    add_rect(slide, rcard_x, Inches(1.55), Inches(0.18), Inches(5.30),
             color)
    add_text(slide, rcard_x + Inches(0.30), Inches(1.65),
             rcard_w - Inches(0.4), Inches(0.4),
             "COURSEWARE · 阅读课件实拍",
             size=12, italic=True, color=color,
             font=FONT_TITLE_EN)
    add_text(slide, rcard_x + Inches(0.30), Inches(2.00),
             rcard_w - Inches(0.4), Inches(0.4),
             f"对应阅读课课件 ({len(screenshots)} 张)",
             size=11, color=GREY, font=FONT_BODY_CN)

    n = len(screenshots)
    if n == 1:
        slide.shapes.add_picture(
            os.path.join(READING_DIR, screenshots[0]),
            rcard_x + Inches(0.30), Inches(2.50),
            width=Inches(5.5), height=Inches(4.10))
    elif n == 2:
        slide.shapes.add_picture(
            os.path.join(READING_DIR, screenshots[0]),
            rcard_x + Inches(0.30), Inches(2.50),
            width=Inches(5.5), height=Inches(2.0))
        slide.shapes.add_picture(
            os.path.join(READING_DIR, screenshots[1]),
            rcard_x + Inches(0.30), Inches(4.65),
            width=Inches(5.5), height=Inches(2.0))
    else:
        # 2x2 grid
        positions = [
            (rcard_x + Inches(0.30), Inches(2.50)),
            (rcard_x + Inches(3.10), Inches(2.50)),
            (rcard_x + Inches(0.30), Inches(4.65)),
            (rcard_x + Inches(3.10), Inches(4.65)),
        ]
        for pos, fn in zip(positions, screenshots[:4]):
            slide.shapes.add_picture(
                os.path.join(READING_DIR, fn), pos[0], pos[1],
                width=Inches(2.65), height=Inches(2.0))

    page_footer(slide, idx_total[0], idx_total[1],
                f"04 教学过程 · Step {step_num_en} {cn_title}")


# ===========================================================
# PART 04 — Homework page（仿参考 PDF 第 4 页）
# ===========================================================
def slide_homework(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "作业布置 · 课后分层巩固",
                "Homework · Differentiated Practice")

    # 顶部说明
    add_round(slide, Inches(0.55), Inches(1.55), Inches(12.30),
              Inches(0.85), CREAM_DARK)
    add_text(slide, Inches(0.85), Inches(1.60), Inches(11.7),
             Inches(0.4),
             "HOMEWORK PRINCIPLE · 作业理念",
             size=11, italic=True, color=PRIMARY,
             font=FONT_TITLE_EN)
    add_text(slide, Inches(0.85), Inches(1.95), Inches(11.7),
             Inches(0.4),
             "课堂学习延伸到课外，深化学生对「健康饮食」主题的理解",
             size=14, bold=True, color=PRIMARY_DARK,
             font=FONT_BODY_CN)

    # 必做 / 选做 双栏
    cards = [
        ("必做任务", "Required", PRIMARY,
         "★",
         ["完成课后分层巩固单",
          "用思维导图复述课文内容",
          "练习重音和语调（影子跟读）",
          "巩固本课所学词汇和句型"]),
        ("选做任务", "Optional", TEAL,
         "✦",
         ["采访边长辈饮食习惯",
          "拍摄健康食物分类小视频",
          "录制自我饮食改进建议音频",
          "向同学或外国朋友介绍中国饮食文化"]),
    ]
    for i, (cn, en, c, sym, items) in enumerate(cards):
        x = Inches(0.55 + i * 6.30)
        add_round(slide, x, Inches(2.60), Inches(6.10), Inches(4.25),
                  WHITE)
        add_rect(slide, x, Inches(2.60), Inches(6.10), Inches(0.85), c)
        add_text(slide, x + Inches(0.30), Inches(2.60), Inches(0.85),
                 Inches(0.85), sym, size=28, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(1.20), Inches(2.65),
                 Inches(4.7), Inches(0.32),
                 en, size=12, italic=True, color=BUTTER,
                 font=FONT_TITLE_EN, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(1.20), Inches(2.95),
                 Inches(4.7), Inches(0.45),
                 cn, size=20, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, anchor=MSO_ANCHOR.MIDDLE)
        for j, it in enumerate(items):
            yy = Inches(3.65 + j * 0.78)
            add_oval(slide, x + Inches(0.40), yy + Inches(0.18),
                     Inches(0.20), Inches(0.20), c)
            add_text(slide, x + Inches(0.75), yy,
                     Inches(5.20), Inches(0.55),
                     it, size=14, color=CHARCOAL,
                     font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)
    page_footer(slide, idx_total[0], idx_total[1],
                "04 教学过程 · 作业布置")


# ===========================================================
# PART 05 — 教学反思（设计亮点 / 不足之处 / 改进措施）
# 完全照搬参考 PDF 第 4 页底部三栏
# ===========================================================
def slide_reflection(idx_total):
    slide = prs.slides.add_slide(BLANK)
    bg_cream(slide)
    page_header(slide, "教学反思",
                "Reflection · Highlights · Gaps · Actions")

    # 顶部一句话总结
    add_text(slide, Inches(0.55), Inches(1.55), Inches(12.30),
             Inches(0.5),
             "本节课围绕「健康饮食」主题，将英语阅读教学与文化情境结合，"
             "学生在任务中掌握知识、内化语言、践行健康。",
             size=14, italic=True, color=PRIMARY_DARK,
             font=FONT_BODY_CN)

    cards = [
        ("设计亮点", "HIGHLIGHTS", PRIMARY, "★",
         ["主题情境贯穿全课，活动趣味与思辨并重",
          "汉堡板书可视化文章逻辑，降低输出难度",
          "思维导图 + 表格支架，落实活动观三阶进阶"]),
        ("不足之处", "GAPS", ORANGE, "⚠",
         ["复述任务对部分基础薄弱学生仍有难度",
          "课堂评价多依赖教师观察",
          "缺乏多元量化指标"]),
        ("改进措施", "ACTIONS", TEAL, "✦",
         ["复述环节增设分级提示卡，分层支撑",
          "引入「饮食习惯互评表」量化评价",
          "课后任务增加食物视频，强化生活迁移"]),
    ]
    for i, (cn, en, c, sym, items) in enumerate(cards):
        x = Inches(0.55 + i * 4.20)
        add_round(slide, x, Inches(2.30), Inches(4.10), Inches(4.55),
                  WHITE)
        add_rect(slide, x, Inches(2.30), Inches(4.10), Inches(0.95), c)
        add_text(slide, x + Inches(0.20), Inches(2.30), Inches(0.95),
                 Inches(0.95), sym, size=28, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(1.10), Inches(2.40),
                 Inches(2.9), Inches(0.30),
                 en, size=11, italic=True, color=BUTTER,
                 font=FONT_TITLE_EN, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + Inches(1.10), Inches(2.70),
                 Inches(2.9), Inches(0.45),
                 cn, size=20, bold=True, color=WHITE,
                 font=FONT_TITLE_CN, anchor=MSO_ANCHOR.MIDDLE)
        for j, it in enumerate(items):
            yy = Inches(3.50 + j * 1.05)
            add_oval(slide, x + Inches(0.30), yy + Inches(0.20),
                     Inches(0.22), Inches(0.22), c)
            add_text(slide, x + Inches(0.65), yy, Inches(3.30),
                     Inches(1.0), it, size=13, color=CHARCOAL,
                     font=FONT_BODY_CN, anchor=MSO_ANCHOR.MIDDLE)
    page_footer(slide, idx_total[0], idx_total[1],
                "05 教学反思")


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
# Step 内容（按参考 PDF 4 步骤命名 + 我们的阅读课实际内容）
# ===========================================================
STEP1_ACTS = [
    "Watch a video：观看招募视频",
    "AI 教师发布任务 A Healthy Helper Wanted",
    "Look & classify：healthy / unhealthy food",
]
STEP1_INTENT = [
    "招募情境贯穿全课，激发学习兴趣",
    "激活已有食物词汇储备",
    "引出主题：什么是健康饮食",
]

STEP2_ACTS = [
    "Pre-reading：据标题、配图预测主旨",
    "Fast reading：扫读全文，找关键句",
    "Choose the structure：判断「总-分-总」",
    "Find 3 poor eating habits & key words",
]
STEP2_INTENT = [
    "训练读前预测 + 略读策略",
    "感知文本结构，落实信息筛选",
    "为精读填表搭建认知支架",
]

STEP3_ACTS = [
    "Careful read Para 2：填表 Habit-Result-Reason-Advice",
    "Careful read Para 3 & 4：填表 + 回答问题",
    "Retell：If you…You will…Why not…?",
    "处理 it 指代题（中考题型衔接）",
    "理解 \"You are what you eat\" 谚语内涵",
]
STEP3_INTENT = [
    "表格支架渗透「习惯-危害-建议」语篇结构",
    "从信息提取走向语言内化",
    "搭建复述支架，实现进阶输出",
]

STEP4_ACTS = [
    "Retell：思维导图整合复述课文",
    "Show & evaluate：班级展示 + 同伴互评",
    "Make a summary：学生自主总结",
    "升华主题：You are what you eat",
]
STEP4_INTENT = [
    "思维导图可视化逻辑，降低输出难度",
    "从语言内化走向迁移创造",
    "落实学科育人价值",
]


# ===========================================================
# main
# ===========================================================
def main():
    global CURRENT_PART
    plan = [
        # (entry, part_idx)
        ("cover", None),                    # 1 封面
        ("unit_theme", 1),                  # 2 PART01-A 单元主题分析
        ("unit_objectives", 1),             # 3 PART01-B 单元整体目标
        ("lesson_position", 1),             # 4 PART01-C 课时定位+主题情境+教法
        ("students", 2),                    # 5 PART02 学情分析
        ("objectives", 3),                  # 6 PART03 教学目标
        ("procedures_overview", 4),         # 7 PART04 4 步骤总览
        ("step1", 4),                       # 8 PART04 一·主题情境导入
        ("step2", 4),                       # 9 PART04 二·感知规则
        ("step3", 4),                       # 10 PART04 三·练习运用
        ("step4", 4),                       # 11 PART04 四·迁移创造
        ("homework", 4),                    # 12 PART04 作业布置
        ("reflection", 5),                  # 13 PART05 教学反思
        ("thanks", None),                   # 14 Thank You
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
        elif entry == "lesson_position":
            slide_lesson_position(idx_total)
        elif entry == "students":
            slide_students(idx_total)
        elif entry == "objectives":
            slide_objectives(idx_total)
        elif entry == "procedures_overview":
            slide_procedures_overview(idx_total)
        elif entry == "step1":
            step_page("一", "1", "主题情境导入", "Lead-in",
                      PRIMARY, STEP1_ACTS, STEP1_INTENT,
                      ["slide01.png", "slide04.png"], idx_total)
        elif entry == "step2":
            step_page("二", "2", "感知文本规则", "Pre + Skim",
                      ORANGE, STEP2_ACTS, STEP2_INTENT,
                      ["slide05.png", "slide06.png"], idx_total)
        elif entry == "step3":
            step_page("三", "3", "练习语言运用", "Careful Read",
                      TEAL, STEP3_ACTS, STEP3_INTENT,
                      ["slide09.png", "slide11.png", "slide16.png",
                       "slide20.png"], idx_total)
        elif entry == "step4":
            step_page("四", "4", "迁移创造表达", "Output",
                      BUTTER, STEP4_ACTS, STEP4_INTENT,
                      ["slide22.png", "slide24.png"], idx_total)
        elif entry == "homework":
            slide_homework(idx_total)
        elif entry == "reflection":
            slide_reflection(idx_total)
        elif entry == "thanks":
            slide_thanks(idx_total)

    prs.save(OUT_PATH)
    print(f"Saved: {OUT_PATH}")
    print(f"Total slides: {TOTAL}")


if __name__ == "__main__":
    main()

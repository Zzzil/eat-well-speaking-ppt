# Eat Well 说课课件 - Design Spec

> 内容来源：莲河中学 蔡燕慧《U4阅读课_教学设计_蔡燕慧.docx》原文逐字。
> 结构参考：《参考说课课件4.pdf》5 PART 节奏。

## I. Project Information

| Item | Value |
| ---- | ----- |
| **Project Name** | eat_well_speaking |
| **Canvas Format** | PPT 16:9 (1280×720) |
| **Page Count** | 16 |
| **Design Style** | B) General Consulting + 教育说课 / 暖色食物主题 |
| **Target Audience** | 评委专家 / 同行教师 / 教研组 |
| **Use Case** | 说课比赛 / 教学公开课说课 / 教研组听评课 |
| **Created Date** | 2026-05-22 |

---

## II. Canvas Specification

| Property | Value |
| -------- | ----- |
| **Format** | PPT 16:9 |
| **Dimensions** | 1280×720 |
| **viewBox** | `0 0 1280 720` |
| **Margins** | 左右 60px / 上下 50px |
| **Content Area** | 1160×620 |

---

## III. Visual Theme

### Theme Style

- **Style**: B) General Consulting · 暖色食物主题
- **Theme**: Light theme（奶油底）
- **Tone**: 温暖、亲和、专业、教学说课感

### Color Scheme

| Role | HEX | Purpose |
| ---- | --- | ------- |
| **Background** | `#FFF7E9` | 内页奶油底 |
| **Secondary bg** | `#FCE9C9` | 卡片次背景、banner 区 |
| **Primary** | `#E24A33` | 番茄红 - PART 标识 / 强调 / Step 1 主色 |
| **Primary Dark** | `#A8331C` | 深番茄 - 页脚条、深色背景 |
| **Accent** | `#FF8C42` | 阳光橙 - Step 2 主色、副色 |
| **Secondary accent** | `#FFC84D` | 黄油黄 - chip / 引文 / 大数字 |
| **Tertiary accent** | `#29A8A0` | 蓝绿 - Step 3 系列主色、教法 |
| **Quaternary accent** | `#FFA89E` | 草莓粉 - 装饰点缀 |
| **Body text** | `#333333` | 正文 charcoal |
| **Secondary text** | `#777777` | 副标 / annotation |
| **Tertiary text** | `#FFF7E9` | 深色背景上的浅字 |
| **Border/divider** | `#E8E2D4` | 浅灰分割线 |
| **Dark navy** | `#294266` | 封面/Thank You 背景 |

无 AI 图，不需要 Image Rendering / Palette。

---

## IV. Typography System

### Font Plan

**Typography direction**: 中文为主的暖色教学说课，CJK-led 字体栈

| Role | Chinese | English | Fallback tail |
| ---- | ------- | ------- | ------------- |
| **Title** | `"Microsoft YaHei", "PingFang SC"` | `Georgia` | `serif` |
| **Body** | `"Microsoft YaHei", "PingFang SC"` | `Arial` | `sans-serif` |
| **Emphasis** | `"Microsoft YaHei"` | `Georgia` | `serif` |
| **Code** | — | `Consolas, "Courier New"` | `monospace` |

**Per-role font stacks**:

- Title: `"Microsoft YaHei", "PingFang SC", Georgia, sans-serif`
- Body: `"Microsoft YaHei", "PingFang SC", Arial, sans-serif`
- Emphasis: `Georgia, "Microsoft YaHei", serif`（用于 PART 标签 / What/Why/How 大字 / 数字徽标）
- Code: `Consolas, "Courier New", monospace`

### Font Size Hierarchy

**Baseline**: Body = 18px（dense，符合说课内容密度）

| Purpose | Ratio | px | Weight |
| ------- | ----- | -- | ------ |
| Cover title (Eat Well) | 4.5x | 80px | Bold |
| Chapter / PART 大标题（封面 5 PART 列表） | 1.5x | 28px | Bold |
| Page title | 1.6x | 28-30px | Bold |
| Hero number / What/Why/How 大字 | 2.3x | 42px | Bold |
| Subtitle | 1.3x | 22-24px | Bold |
| **Body content** | **1x** | **15-18px** | Regular |
| Emphasis body / 重点段 | 1x | 18px | Regular |
| Annotation / EN 副标 | 0.7x | 13px | Italic |
| Page number / footer | 0.7x | 13px | Regular |

---

## V. Layout Principles

### Page Structure

- **Header area**: y=0–95px，PART 标签（左上）+ 主标题 + 装饰圆点（右上）+ 标题下分隔线 y=95
- **Content area**: y=110–490px（约 380px 高，扣除页头页脚）
- **Footer area**: y=505–540px，深番茄底（footer 条），左：页脚说明 / 右：页码

### Layout Pattern Library

| Pattern | 用在 |
|---|---|
| **Symmetric split (5:5)** | slide 6 重难点、Step 系列页（左活动+设计意图 / 右课件实拍） |
| **Three-column** | slide 3 What/Why/How、slide 4 学情、slide 15 教学评价 |
| **2×2 matrix** | slide 5 教学目标 4 维 |
| **Top-bottom split** | slide 2 整体设计思路（上单元主题 / 下双栏活动观+情境） |
| **Four-column** | slide 7 教学过程总览（Step 1-4 横排） |
| **Cover with side roster** | slide 1 封面 + 5 PART 圆形列表 |
| **Hero centered** | slide 16 Thank You |

### Spacing Specification

**Universal**:
- Safe margin: 50-60px
- Block gap: 28-32px
- Icon-text gap: 10-14px

**Card-based** (dense pages):
- Card gap: 20-25px
- Card padding: 22-26px
- Card border radius: 12-14px
- Three-column card width: 360-380px

---

## VI. Icon Usage Specification

### Source

- **Built-in**: `templates/icons/tabler-filled/`（圆润 fill 风，符合教育亲和调）
- **Brand library**: 不需要

### Recommended Icon List

| Purpose | Icon Path | Page |
| ------- | --------- | ---- |
| 食物 / 苹果象征 | `tabler-filled/apple` | slide 4 学情 |
| 灯泡 / 思考 | `tabler-filled/bulb` | slide 5 教学目标 |
| 目标靶心 | `tabler-filled/target` | slide 6 重难点-重点 |
| 警示 / 难点 | `tabler-filled/alert-triangle` | slide 6 重难点-难点 |
| 复选 / 完成 | `tabler-filled/circle-check` | slide 4 已有基础 |
| 闪电 / 突破 | `tabler-filled/bolt` | slide 5 思维品质 |
| 用户 / 学生 | `tabler-filled/users` | slide 4 学情 |
| 书 / 阅读 | `tabler-filled/book` | slide 5 语言能力 |
| 心脏 / 文化关爱 | `tabler-filled/heart` | slide 5 文化意识 |
| 学校 / 学习 | `tabler-filled/school` | slide 5 学习能力 |
| 趋势上 / 流程 | `tabler-filled/arrow-right` | slide 7 总览箭头 |
| 写字 / 评价 | `tabler-filled/pencil` | slide 15 教学评价 |
| 图片 / 板书 | `tabler-filled/photo` | slide 15 板书设计 |
| 播放 / 视频 | `tabler-filled/player-play` | slide 8 Step 1 视频 |

---

## VII. Visualization Reference List

无数据图表（说课属结构性内容，无 KPI / 趋势 / 比例数据）。

仅 slide 7 教学过程总览使用 4 列 Step 横排 + 步骤间箭头；属结构性图示，不调用 charts 模板。

---

## VIII. Image Resource List

12 张原阅读课件实拍 PNG（用户提供，已 OCR 核对真实对应教学步骤）。

| Filename | Dimensions | Ratio | Purpose | Type | Layout pattern | Acquire Via | Status | Reference |
| -------- | ---------- | ----- | ------- | ---- | -------------- | ----------- | ------ | --------- |
| slide03.png | 1280×720 | 1.78 | Step 1 招募海报 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | 招募健康小助手海报 |
| slide05.png | 1280×720 | 1.78 | Step 1 食物分类页 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | 健康/不健康食物分类网格 |
| slide06.png | 1280×720 | 1.78 | Step 1 health/unhealth 追问 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | 食物分类 + Why 追问 |
| slide08.png | 1280×720 | 1.78 | Step 2 Prediction 预测 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | 预测页 + clinic newsletter 介绍 |
| slide09.png | 1280×720 | 1.78 | Step 3a 关键句 + 结构 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | 划关键句、判断总-分-总 |
| slide10.png | 1280×720 | 1.78 | Step 3a 找 3 种习惯 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | 三种 poor eating habits 框定 |
| slide11.png | 1280×720 | 1.78 | Step 3b Para 2 表格 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | Habit-Result-Reason-Advice 表格填空 |
| slide12.png | 1280×720 | 1.78 | Step 3b Memory time | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | 三栏背诵卡 |
| slide13.png | 1280×720 | 1.78 | Step 3c Para 3&4 阅读 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | Para 3&4 高亮文本 |
| slide14.png | 1280×720 | 1.78 | Step 3c Retell 表格 + 句型 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | Retell 分组 + 两种句型支架 |
| slide15.png | 1280×720 | 1.78 | Step 3d it 指代题 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | What does "it" mean 指代题 |
| slide16.png | 1280×720 | 1.78 | Step 3c Para 4 答题 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | Para 4 + writer wants to tell us 选择 |
| slide17.png | 1280×720 | 1.78 | Step 3d Para 1&5 整合 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | What is healthy eating 双层定义 |
| slide18.png | 1280×720 | 1.78 | Step 3d 谚语解读 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | You are what you eat 谚语 |
| slide20.png | 1280×720 | 1.78 | Step 3d Deep thinking | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | Deep thinking + 中国营养塔 |
| slide21.png | 1280×720 | 1.78 | Step 4 思维导图复述分工 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | Group work 复述 + Improve 思维导图 |
| slide22.png | 1280×720 | 1.78 | Step 4 评分量规 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | Evaluation Criteria 4 维 |
| slide23.png | 1280×720 | 1.78 | Step 4 分层作业 | Photography | #2 right-third image + #21 rounded rectangle crop | user | Existing | Must do / Choose to do |

---

## IX. Content Outline

### Part 0: 封面 + 目录

#### Slide 01 - 封面 + 5 PART 圆形列表

- **Layout**: Cover with side roster — 左 navy 大背景 + 右白卡 5 PART 圆形章节列表
- **Title**: Eat Well
- **Subtitle**: —— 健康饮食 主题 阅读课说课
- **Info**: 人教版七年级下册 Unit 4 Eat Well · Section B 1a-1d / Reading: A Healthy Helper Wanted / 厦门市莲河中学 · 蔡燕慧

### Part 1: PART 01 教材及教法

#### Slide 02 - 整体设计思路

- **Layout**: Top-bottom split — 上"单元主题"长卡 + 下双栏（活动观 / 任务情境）
- **Title**: 整体设计思路
- **Subtitle**: Overall Design Rationale
- **Content**:
  - 单元主题：Eat Well —— 健康饮食。本单元主题为 Eat Well（健康饮食），围绕「如何健康饮食」展开，围绕 人与自我—生活与学习 主题群，以「健康饮食」为主线
  - 英语学习活动观（蓝绿）：学思结合 · 用创为本；遵循英语学习活动观，按照 学习理解 → 应用实践 → 迁移创新 分层设计活动
  - 任务情境（橙）：招募「健康小助手」；AI 教师招募健康小助手任务情境，贯穿「了解不健康食物 → 了解不良饮食习惯 → 改善饮食」三阶健康小助手培训之旅

#### Slide 03 - 语篇研读 What/Why/How

- **Layout**: Three-column — 三栏 What / Why / How 大字 + 教学设计原文
- **Title**: 语篇研读 · What / Why / How
- **Subtitle**: Text Study
- **Content**:
  - **What**（讲了什么）：本文是诊所简报类健康科普文，介绍健康饮食的重要性，指出常吃快餐、不吃早餐、过量吃甜食三种不良饮食习惯及其危害，并给出改善建议，点明健康饮食包含「吃健康食物」和「养成良好饮食习惯」两层含义。
  - **Why**（为什么写）：帮助学生认清不良饮食的危害，树立科学饮食观念，提升健康意识与自我管理能力，落实健康第一的育人理念。
  - **How**（怎么写的）：文章采用 总—分—总 结构，用举例、因果分析提出观点与建议；语言简洁实用，适合七年级学生提取信息、模仿表达。

### Part 2: PART 02 学情分析

#### Slide 04 - 学情分析

- **Layout**: Three-column — 已有基础 / 存在困难 / 教学策略 三栏
- **Title**: 学情分析
- **Subtitle**: Student Analysis · Year 7
- **Content**:
  - **已有基础**：我校七年级学生基础较薄弱。学生已掌握常见食物词汇，能简单谈论饮食喜好和简单表达。
  - **存在困难**：但词汇量有限，不善于梳理「习惯—危害—原因—建议」的逻辑，口头与书面复述能力有待提升，对生活中的饮食选择缺乏理性判断。
  - **教学策略**：需大量图片、表格、关键词等支架支撑，适合以任务驱动、重复操练、正向评价提升参与度。

### Part 3: PART 03 教学目标

#### Slide 05 - 教学目标 · 核心素养四维

- **Layout**: 2×2 matrix — 4 卡片，每卡左色带 + 图标徽标 + CN/EN 标题 + 原文 bullet
- **Title**: 教学目标 · 紧扣英语学科核心素养
- **Subtitle**: Teaching Objectives — Core Competencies
- **Content**（教学设计 §3 原文）:
  - **01 语言能力 Language Ability**（番茄红）
    - 能认读、运用与饮食相关的词汇和短语，如 habit, fast food, improve 等
    - 能从文中提取 3 种不良饮食习惯、危害及建议
    - 能朗读并运用简单建议句型
  - **02 思维品质 Thinking Quality**（橙）
    - 能根据标题和图片等多模态信息预测文本内容，通过快速阅读提取关键信息，把握语篇大意
    - 能借助表格支架梳理「习惯—危害—原因—建议」逻辑关系
    - 能借助思维导图复述课文核心内容，理解谚语「You are what you eat.」的含义
  - **03 文化意识 Cultural Awareness**（黄油黄）
    - 能结合文本反思自身饮食习惯，用简单英语提出 1-2 条合理的饮食改进建议
    - 了解健康饮食常识，识别不健康食物与不良习惯，树立科学饮食、关爱身体的意识
  - **04 学习能力 Learning Ability**（蓝绿）
    - 能在教师和同伴的支持下完成阅读任务，利用思维导图进行文章复述
    - 能积极参与课堂活动，逐步建立英语阅读的信心，养成良好的学习习惯

#### Slide 06 - 教学重点 · 教学难点

- **Layout**: Symmetric split (5:5) — 左教学重点 1 条 + 右教学难点 2 条
- **Title**: 教学重点 · 教学难点
- **Subtitle**: Key Points & Difficult Points
- **Content**（教学设计 §4 原文）:
  - **教学重点**（番茄红）：提取并梳理文中不良饮食习惯及相关建议，把握文章主旨与结构。
    - 关键概念 chips: 不良饮食习惯 / 相关建议 / 主旨与结构
  - **教学难点**（橙）:
    1. 借助思维导图有条理地复述课文。
    2. 结合生活实际，用简单英语提出健康饮食建议。

### Part 4: PART 04 教学过程

#### Slide 07 - 教学过程 · 整体框架

- **Layout**: Four-column — Step 1-4 横排 + 步骤间箭头 + 底部活动观主线 banner
- **Title**: 教学过程 · 整体框架
- **Subtitle**: Teaching Procedures Overview
- **Content**:
  - Step 1 Leading in / 导入（番茄红）— AI 招募健康小助手 · 食物分类
  - Step 2 Pre-reading / 读前（橙）— 看图预测 · Make a prediction
  - Step 3 While-reading / 读中（蓝绿）— 扫读 · 精读填表 · 复述
  - Step 4 Post-reading / 读后（黄油黄）— 复述 · 总结 · 作业
  - 设计逻辑：学习理解 → 应用实践 → 迁移创新；遵循 学思结合、用创为本 的英语学习活动观

#### Slide 08 - Step 1 Leading in

- **Layout**: Symmetric split (5:5) — 左活动 + 设计意图，右课件实拍 3 图
- **Title**: Step 1 · Leading in
- **Subtitle**: 导入
- **Content**（教学设计 §5 Step 1 原文）:
  - 教学活动 ACTIVITIES:
    1. 【预习导学案】（课前完成）
    2. Watch a video and show the task：A Healthy Helper Wanted
    3. Look and classify：classify healthy and unhealthy food.
  - 设计意图 DESIGN INTENT:
    - 通过课前思维导图预习案，把零散信息转化为有条理的逻辑链
    - AI 教师招募健康小助手任务情境贯穿全课
    - 课前热身，激发学生兴趣，激活已有的语言储备
  - 课件实拍：slide03 招募海报、slide05 食物分类、slide06 health/unhealth 追问

#### Slide 09 - Step 2 Pre-reading

- **Layout**: Symmetric split (5:5)
- **Title**: Step 2 · Pre-reading
- **Subtitle**: 读前预测
- **Content**:
  - 教学活动: Make a prediction according to the picture and title.
  - 设计意图:
    - 观察标题与图片，预测文章主旨大意
    - 训练预测策略，扫清阅读障碍
    - 为文本理解做好准备
  - 课件实拍：slide08 Prediction 单图占满

#### Slide 10 - Step 3a · While-reading · Fast reading

- **Layout**: Symmetric split (5:5)
- **Title**: Step 3a · While-reading · Fast reading
- **Subtitle**: 扫读 · 找 3 种不良饮食习惯
- **Content**:
  - 教学活动:
    1. Fast reading.
    2. Underline the key sentences of each paragraph.
    3. Choose the structure of this passage.
    4. Find out three poor eating habits and recite them.
  - 设计意图:
    - 通过寻找段落关键句、判断文本结构、找出不良饮食习惯
    - 训练略读获取段落大意、数要点的能力
    - 落实信息筛选目标
  - 课件实拍：slide09 关键句 + slide10 找 3 种习惯（上下两图）

#### Slide 11 - Step 3b · While-reading · Careful Para 2

- **Layout**: Symmetric split (5:5)
- **Title**: Step 3b · While-reading · Careful Para 2
- **Subtitle**: 精读第二段 · 填表 · 背诵
- **Content**:
  - 教学活动:
    1. Careful reading - Para 2
    2. Read Para 2 and fill in the table.
    3. Recite sentences about「result-reason-advice」
  - 设计意图:
    - 引导学生精读第二段，以表格为工具，渗透阅读技巧
    - 帮助学生理解「不良习惯-后果-原因-建议」语篇结构
    - 为后续段落学习搭建清晰支架，从「信息提取」到「语言内化」
  - 课件实拍：slide11 Para 2 表格 + slide12 Memory time

#### Slide 12 - Step 3c · While-reading · Careful Para 3 & 4

- **Layout**: Symmetric split (5:5)，右图 3 张（顶 1 大 + 下 2 小）
- **Title**: Step 3c · While-reading · Careful Para 3 & 4 + Retell
- **Subtitle**: 精读第三、四段 · 复述
- **Content**:
  - 教学活动:
    1. Careful reading - Para 3 & 4.
    2. Read Para 3 & 4 and fill in the table.
    3. Retell the two paragraphs with the help of the sentences.
    4. Some people…You may…Because…We can/could…
    5. If you…You will…  Because…  Why not…?
    6. Read Para 3 & 4 and answer questions.
  - 设计意图:
    - 学生自主运用定位信息和梳理逻辑的阅读策略
    - 通过分组复述任务，提供两种句型支架
    - 学生依托表格逻辑框架清晰复述，实现从「信息内化」到「口头输出」的进阶
  - 课件实拍：slide13 Para 3&4 阅读 + slide14 Retell 表格 + slide16 Para 4 答题

#### Slide 13 - Step 3d · Para 5 + Deep thinking

- **Layout**: Symmetric split (5:5)，右图 4 张 2x2
- **Title**: Step 3d · While-reading · Para 5 + Deep thinking
- **Subtitle**: 精读第五段 · 深层思考
- **Content**:
  - 教学活动:
    1. Careful reading - Para 5.
    2. Read Para 1 & 5 and answer the question.
    3. Deep thinking：How can we eat well?
  - 设计意图:
    - 处理 it 指代题（链接中考题型），夯实语言基础
    - 通过谚语「You are what you eat.」引发深层思考，了解英语文化中的健康表达
    - 整合首尾段信息，提取「健康饮食」定义；鼓励反思自身饮食习惯，提供饮食建议
  - 课件实拍：slide15 it 指代 + slide17 Para 1&5 + slide18 谚语 + slide20 Deep thinking

#### Slide 14 - Step 4 Post-reading

- **Layout**: Symmetric split (5:5)，右图 3 张
- **Title**: Step 4 · Post-reading
- **Subtitle**: 读后
- **Content**:
  - 教学活动:
    1. Retell the article according to the mind map.
    2. Show and evaluate.
    3. Make a summary by themselves.
    4. Homework（配上课后分层巩固单）
  - 设计意图:
    - 思维导图将文章逻辑脉络可视化，搭建复述支架，降低输出难度
    - 分层复述任务，让每个学生都有明确的输出目标，实现全员语言输出
    - 学生根据板书做总结，老师强调 You are what you eat. 渗透学科核心育人价值
    - 完成课后分层拓展单（涵盖单选、看图写句等中考题型），巩固课堂所学
  - 课件实拍：slide21 思维导图复述 + slide22 评分量规 + slide23 分层作业

### Part 5: PART 05 教学评价

#### Slide 15 - 教学评价 · 板书设计

- **Layout**: 顶部 banner（教学评价原则）+ 三栏（课前/课中/课后）+ 底部条（板书设计）
- **Title**: 教学评价 · 板书设计
- **Subtitle**: Evaluation · Blackboard Design
- **Content**（教学设计 §6 原文）:
  - 评价原则：本课评价紧扣新课标理念，坚持「教-学-评」一体化，以核心素养为导向，采用过程性和激励性等多元过程性评价，贯穿学习全流程。
  - 三阶评价:
    - **课前预习 Pre-class**：评价食物词汇掌握、健康食物分类、预习任务完成度，诊断学情。
    - **课中过程 In-class**：关注课堂参与、阅读信息提取、语言表达准确性、逻辑思维表现。
    - **读后展示 Post-class**：复述活动展示与互评，落实「教-学-评」一体化。
  - 板书设计：汉堡分层结构 · what → why → how；以汉堡的分层结构对应教学逻辑线，用「what-why-how」结构帮学生建立文本逻辑框架和复述框架，契合 Eat well 饮食主题，让抽象的健康饮食概念变得直观。

### Part 6: 致谢

#### Slide 16 - Thank You

- **Layout**: Hero centered (navy 大背景)
- **Title**: Thank You
- **Subtitle**: 敬请各位评委专家批评指正
- **Closing**: You are what you eat.
- **Author**: 厦门市莲河中学 · 蔡 燕 慧

---

## X. Speaker Notes Requirements

每页一个 .md 文件，保存到 `notes/`：
- 文件名匹配 SVG 名（`01_cover.svg` → `notes/01_cover.md`）
- 内容：朗读稿要点 + 时长指示 + 转场短语
- 总时长：约 12-15 分钟说课

---

## XI. Technical Constraints Reminder

### SVG 生成必须遵循:

1. viewBox: `0 0 1280 720`
2. 背景用 `<rect>`
3. 文字换行用 `<tspan>`（禁用 `<foreignObject>`）
4. 透明用 `fill-opacity` / `stroke-opacity`（禁用 `rgba()`）
5. 禁用：`mask` / `<style>` / `class` / `foreignObject` / `textPath` / `animate*` / `script`
6. 文字字符：raw Unicode（— – © ® → NBSP），禁用 HTML named entities
7. `clipPath` 仅用于 `<image>`，单一形状子元素

### PPT 兼容规则:

- `<g opacity="...">` 禁用，opacity 设到每个子元素
- 图片透明用 overlay mask 层
- 仅 inline style，禁外部 CSS / @font-face

# 说课课件 · Eat Well

七年级英语阅读课说课，课题：人教版 七下 Unit 4 Eat Well · Section B 1a-1d

## 当前版本：v38（字号 ≥16pt · slide 5/7 连线严格对齐 · 框内文字居中）

主交付物：

| 文件 | 用途 |
|---|---|
| **[03_输出/latest_说课课件.pptx](03_输出/latest_说课课件.pptx)** | 最新版 PPTX · 始终指向最新（自动覆盖） |
| **[03_输出/latest_preview.html](03_输出/latest_preview.html)** | 浏览器预览（图片 base64 内联，单文件可分发） |
| **[03_输出/v38_说课课件.pptx](03_输出/v38_说课课件.pptx)** | 当前版本固定快照（不会被覆盖） |
| **[03_输出/_archive/](03_输出/_archive/)** | v1-v11 历史版本 + 各版 changelog |

## 版本管理

每次跑 `02_构建/build_ppt.py` 自动：
1. 扫现有 PPTX 找最大 v 号 + 1（v12 → v13）
2. 输出 `v{N}_说课课件.pptx`（不可覆盖）
3. 同步复制为 `latest_说课课件.pptx`（覆盖）
4. 归档到 `_archive/v{N}_说课课件.pptx` + 写 `v{N}_changelog.md`
5. 渲染中间产物保留在 `_archive/v{N}_render_png/`

预览 HTML 同步规则相同：`build_svg_inline_html.py` 自动用最新 PPTX 版本号，输出 `latest_preview.html` + `_archive/v{N}_preview.html`。

## v38 关键变化（v37 → v38：字号 + 连线 + 居中三处修复）

按用户反馈"字号还是太小 / 框内文字要居中 / 连线很歪"三处修复：

**① 全局字号升级**
- 14 张内容页里 13/14/15pt 的中文 → 17pt（共 65 处）
- 全部 16 页中文字号验证：≥16pt（最小 17pt）
- 字体保留装饰：导航栏 PART 标签 letter-spacing="2"、Georgia italic 英文 caption

**② slide 5 / 7 严格网格重做**
- 用预设的固定 cx 网格（200/480/800/1080）确保所有节点对齐
- 母线从 (200,235) → (1080,235) 横贯，4 条垂直分支严格 cx 居中
- 门形分支线（L1 → L2）每对支线 x 坐标对应下方矩形 cx
- slide 5：22 条连线全部端点对齐节点中心 / 边缘
- slide 7：21 条连线全部端点对齐节点中心 / 边缘

**③ 框内文字居中网格**
- 椭圆胶囊节点标号 + 标题：编号圆放左侧固定 (cx=125 等)，主标 anchor=middle 用胶囊几何中心 cx
- 矩形节点标号居中（之前用 cx=text-anchor=middle，但 cx 错位）
- 4 个评估方式 chip 的 cx 严格对应 L1 维度的 cx（120/400/720/1000 → cx 200/480/800/1080）

**修复前后对比（slide 5）**

| 检测项 | v37 | v38 |
|---|---|---|
| 中文 < 16pt | 4 处 | 0 处 |
| 框内文字偏中心 > 8px | 16 处 | 0 处 |
| 端点不接节点的连线 | 22 条（误判，实测 0）| 22 条全部对齐 |

**修复前后对比（slide 7）**

| 检测项 | v37 | v38 |
|---|---|---|
| 中文 < 16pt | 26 处 | 0 处 |
| 框内文字偏中心 > 8px | 8 处 | 0 处 |
| 端点对齐 | 部分 | 21/21 全部对齐 |

## v38 之前演进概览

- v12: 全局 KaiTi → Microsoft YaHei
- v13-v16: 大幅留白
- v17-v20: 字号系统统一
- v21-v25: 教学过程页大图卡片化
- v28: slide 2-6 流程图化
- v29-v31: 三轮删 78 处装饰小字
- v32: 顶部 5 PART 导航栏
- v33: 强化导航栏（深红高对比度）
- v34: slide 5 树状框架图
- v35-v37: 全面框架图风格统一
- **v38: 字号 + 连线 + 居中三处修复（本轮）**

## v37 关键变化（v34 → v37：PART 3/4 重点框架图全部重构）

按"简单明了 · 突出重点 · 多框图流程图"原则，v35-v37 把 PART 3/4 全部重做：

**v35 · slide 6 双柱框图**
- 左柱 KEY POINT（红） + 右柱 DIFFICULT POINT（橙）双向汇聚到底部「突破策略」椭圆 banner
- 每柱含 2 编号卡 + 3 关键词 chip
- 双向箭头从两柱指入底部突破策略

**v35 · slide 7 三层树状（教学过程总览）**
- L0：顶部「大任务情境」椭圆 banner
- L1：4 个 Step 胶囊节点（导入/读前/读中/读后）
- L2：每 Step 下挂 1-4 个子环节卡片（含 3a/3b/3c/3d）
- L3：底部活动观三阶（学习理解 → 应用实践 → 迁移创新），4 色对应 4 Step

**v36-v37 · slide 8-14 step 系列统一模板**
- 顶部 Step 标号 chip + 主标
- 主活动 banner（椭圆胶囊 · Step 主色）
- 横向流程节点（活动 1 → 2 → 3，箭头连接）
- 节点下方对齐课件实拍图
- 图下重点 chip 行
- 底部 design intent banner（深红 + 黄色装饰）

**主要变化**
| 页 | v34 形态 | v37 形态 |
|---|---|---|
| 6 重难点 | 大节点 + chip 列表 | 双柱框图 + 突破策略闭合 |
| 7 教学过程 | 4 卡等宽 + 底部活动观 | 三层树状（任务 + 4 Step + 子环节 + 活动观三阶）|
| 8 Step 1 | 3 大图卡（图+列表）| 流程节点 + 大图 + chip + design intent |
| 9 Step 2 | 大图 + 标号圆 | 主活动 banner + 大图 + 3 引导问题 |
| 10 Step 3a | 大图 + 4 步纵列 | 主活动 banner + 大图 + 4 步纵向 + 3 chip |
| 11 Step 3b | 大图叠 + 步骤 | 大图叠 + 4 列表格结构图 + 3 步流程 |
| 12 Step 3c | 大图卡 + 句型 | 3 节点流程 + 3 图对齐 + 句型支架 banner |
| 13 Step 3d | 大图卡 + chip | 2 节点流程 + 2 图 + 谚语 banner |
| 14 Step 4 | 4 大图卡 | 3 节点流程（最后双图）+ 3 chip + design intent |

**统一的 step 系列模板**
```
顶部导航栏（80px 深红）
├── 页头：Step chip + 主标（115-150px）
├── 主活动 banner（180-240px · 椭圆胶囊）
├── 流程节点 + 课件实拍（270-560px）
│   ├── 节点：椭圆胶囊带编号 + 活动名
│   ├── 节点下方虚线连图
│   └── 课件实拍带 cream 边框
└── 底部 design intent banner（610-660px · 深红 + 黄边 + 灯泡图标）
```

## v37 之前演进概览

- v12: 全局 KaiTi → Microsoft YaHei
- v13-v16: 大幅留白
- v17-v20: 字号系统统一
- v21-v25: 教学过程页大图卡片化
- v28: slide 2-6 流程图化
- v29-v31: 三轮删 78 处装饰小字
- v32: 顶部 5 PART 导航栏
- v33: 强化导航栏（深红高对比度）
- v34: slide 5 三层树状框架图
- **v35-v37: 全面框架图风格统一（本轮）**

## v34 关键变化（v33 → v34：slide 5 树状框架图）

v33 slide 5 用的是辐射型流程图（中心圆 + 4 圆环），结构简单显得空旷。v34 重做成"三层树状框架图"，更具复杂度又突出层级：

**新结构（17 节点 · 30 条连接线）**

```
L0 根目标
└── 核心素养 · 四维目标 banner（深红 + 黄边）
    │
    ├─ 主干 + 横向母线（连接 4 个维度）
    │
    L1 四维度胶囊（带编号 01-04）
    ├─ 语言能力（红）  ── 思维品质（橙）  ── 文化意识（金）  ── 学习能力（青）
    │
    │   ↓ "门"形分支线（每维度 2 条）
    │
    L2 八个能力点矩形（每维度 2 个）
    ├─ 饮食词汇 · 建议句型
    ├─ 读前预测 · 逻辑梳理
    ├─ 反思习惯 · 健康观念
    └─ 导图复述 · 阅读信心
    │
    │   ↓ 淡色对应线
    │
    L3 底部「教-学-评一体化」banner
    └─ 4 个评估方式 chip（课堂表现 · 导图质量 · 情感态度 · 复述完成度）
```

**视觉层级**
- L0 banner：深红主色 + 黄色装饰边，最强焦点
- L1 胶囊：4 主色 60px 高，编号圆突出
- L2 矩形：白底 + 维度色描边，文字双行
- L3 chips：底部一体化 + 4 chip 颜色对应 4 维

## v34 之前演进概览

- v12: 全局 KaiTi → Microsoft YaHei
- v13-v16: 大幅留白
- v17-v20: 字号系统统一
- v21-v25: 教学过程页大图卡片化
- v28: slide 2-6 流程图化
- v29-v31: 三轮删 78 处装饰小字
- v32: 顶部 5 PART 导航栏
- v33: 强化导航栏（深红高对比度）
- **v34: slide 5 重做三层树状框架图（本轮）**

## v33 关键变化（v32 → v33：强化导航栏）

v32 米色淡色导航栏不够醒目，v33 改成深色高对比度版本：

**导航栏新规格**

| 项目 | v32 | v33 |
|---|---|---|
| 高度 | 100px (透明米色) | 80px + 4px 黄色条 |
| 背景 | 同页面米色 | 深红 #A8331C 整条贯通 |
| 未激活 tab | 灰 #999999 | 浅红 #E89B8E（半透明感） |
| 激活 tab | 深红 + 黄色下划线 | 黄色 #FFC84D + 加粗 + 黄色下划线 |
| 视觉区分 | 弱 | 强（一眼识别） |

**视觉层级**
1. 顶部 80px 深红 banner（PART 导航 · 全宽贯通）
2. 4px 黄色装饰条（分隔导航与主体）
3. 主标题 30pt 深红（y=128）
4. 主区流程图 / 教学卡片（y=140-650）

**保留的 v32 设计**
- 5 个 PART tab 居中 220px 等宽
- 当前 PART 黄色高亮 + 黄色下划线
- slide 1 / 16 不显示导航栏
- 无底部红色页脚条 + 无页码

## v33 之前演进概览

- v12: 全局 KaiTi → Microsoft YaHei
- v13-v16: 大幅留白 + 单 banner 设计意图
- v17-v20: 字号系统统一
- v21-v25: 教学过程页大图卡片化
- v26-v27: slide 5/7 微调
- v28: slide 2-6 全面流程图化
- v29-v31: 三轮删 78 处装饰小字
- v32: 顶部 5 PART 导航栏 + 去页脚条
- **v33: 强化导航栏（深红高对比度版）（本轮）**

## v32 关键变化（v31 → v32：顶部导航栏 + 去页脚 + 局部清理）

**1. 顶部 5 PART 导航栏（取代旧 PART 黄标设计）**

每页顶部贯通 1280px：
- 5 个 PART tab 等距居中排布（PART · 01 至 PART · 05）
- 当前页所属 PART 高亮：深红 #A8331C + 加粗 + 黄色下划线
- 其他 PART 灰色 #999 + 常规字重
- 底部 1px 分隔线连接全页

**导航映射**

| PART | 页面 |
|---|---|
| 01 教材教法 | slide 2 整体设计思路 + slide 3 语篇研读 |
| 02 学情分析 | slide 4 |
| 03 教学目标 | slide 5 核心素养 + slide 6 重难点 |
| 04 教学过程 | slide 7-14（总览 + 4 Step + 4 Sub-step） |
| 05 教学评价 | slide 15 评价板书 |

slide 1 封面、slide 16 Thank You 不属于任何 PART，无导航栏。

**2. 删除底部红色页脚条**
- 红色横条（0, 660, 1280×60）连同其上 3 行文字（说课课件 · ... / 04 教学过程 · ... / 8 / 16）全部删除
- 节省 60px 垂直空间，主区可向下扩展

**3. 删除右上角装饰圆点 + 旧 PART 黄标**
- 4 个红橙黄粉装饰圆点（cx=1150/1175/1200/1225）删除
- 旧的黄底「PART · NN」徽章 + 标题下黄条 删除

**4. 局部冗余清理**
- slide 2: 删「人与自我 · 生活与学习」灰色副标
- slide 3: 删底部 banner（"三层文本分析 · 从 What 到 Why 到 How..."）
- slide 13: 删与图片重复的 "How can we eat well?" 英文 italic

## 累计删除装饰元素（v29 → v32）

| 阶段 | 内容 | 数量 |
|---|---|---|
| v29 | italic 装饰副标 | 12 |
| v30 | 页头/section 标签/Step italic | 39 |
| v31 | banner 标签头 + 卡片 caption | 27 |
| v32 | 旧 PART 标 + 页脚 + 装饰圆点 + 局部冗余 | 80+（每页 5+） |
| **累计** | | **150+ 处** |

## 设计语言统一（v32 起）

- **顶部导航**：导航位置永远在 y=0-100，5 个 tab 居中
- **主标题**：紧贴导航下方 y=128，30pt 加粗深红
- **主区**：y=140-650，自由布局（流程图节点、大图教学卡等）
- **配色**：保持原配色不变（番茄红 #E24A33 / 阳光橙 #FF8C42 / 黄油黄 #FFC84D / 深红 #A8331C / 蓝绿 #29A8A0 / 米色 #FFF7E9）
- **不再有底部页脚条**：版面更清爽，全屏放映时焦点不被分散

## v32 之前演进概览

- v12: 全局 KaiTi → Microsoft YaHei
- v13-v16: 大幅留白 + 单 banner 设计意图
- v17-v20: 字号系统统一
- v21-v25: 教学过程页大图卡片化
- v26-v27: slide 5/7 微调
- v28: slide 2-6 全面流程图化
- v29-v31: 三轮删 78 处装饰小字
- **v32: 顶部 5 PART 导航栏 + 去页脚 + 局部清理（本轮）**

## v31 关键变化（v30 → v31：彻底清 banner 装饰头）

v30 还残留所有 banner 标签头（letter-spacing 风格），v31 全部清除（共 27 处）：

**删除清单**

| 类型 | 例子 | 数量 |
|---|---|---|
| banner 标签头（letter-spacing） | "DESIGN INTENT · 设计意图" / "ACTIVITY · 教学活动" / "TEXT STRUCTURE · 语篇结构链" / "FOCUS · 重点聚焦" / "CHALLENGE · 难点突破" / "DESIGN PHILOSOPHY · 设计逻辑" / "BLACKBOARD · 板书设计" / "EVALUATION · 教学评价" / "PEDAGOGICAL LOGIC · 教学逻辑链" / "DESIGN LOGIC · 设计逻辑闭环" / "CULTURAL INSIGHT · 文化启发" | 20 |
| slide 14 卡片英文 caption | "Retell the article" / "Show & make summary" / "Multiple choice" / "Picture-based writing" | 4 |
| slide 15 圆环英文标签 | "PRE-CLASS" / "IN-CLASS" / "POST-CLASS" | 3 |

**思路**
banner 区段已经靠左侧色条 + 底色 + 主标题文字明确（如"自主阅读策略"），不需要再加英文标签。读者一眼看到色块和大标题就能识别。

**累计文字精简**

| 阶段 | 删除数 |
|---|---|
| v29 → v30 | 39 处 |
| v30 → v31 | 27 处 |
| 累计 | **66 处装饰小字** |

**v31 vs v28（开始装饰精简前）**

| Slide | v28 文字 | v31 文字 |
|---|---|---|
| 1 封面 | 23 | 18 |
| 2 整体设计 | 30 | 24 |
| 3 语篇研读 | 27 | 24 |
| 4 学情分析 | 26 | 21 |
| 5 核心素养 | 25 | 19 |
| 6 重难点 | 22 | 17 |
| 7 教学过程 | 28 | 22 |
| 8-14 教学步骤页 | 23-32 | 18-26 |
| 15 评价板书 | 29 | 23 |

平均每页减少 4-6 个文字节点，整体减少 **~20%**，版面更聚焦核心信息。

## v31 之前演进概览

- v12: 全局 KaiTi → Microsoft YaHei
- v13-v16: 大幅留白 + 单 banner 设计意图
- v17-v20: 字号系统统一
- v21-v25: 教学过程页大图卡片化
- v26-v27: slide 5/7 微调
- v28: slide 2-6 全面流程图化
- v29: 删 12 处 italic 装饰副标
- v30: 删 39 处页头/section/装饰小字
- **v31: 删 27 处 banner 标签头（本轮 · 累计 66 处）**

## v29 关键变化（v28 → v29：删装饰小字）

v28 多张页面残留 14pt italic 灰色英文装饰副标（"Health-first Education" / "Make a prediction" / "Pre-class mind map" 等），这些是装饰性 caption，对说课没实际信息价值，反而让版面碎。v29 批量清除：

| 页 | 删除的装饰小字 |
|---|---|
| 3 语篇研读 | A Healthy Helper Wanted · Health-first Education · Intro · Body · Conclusion |
| 6 教学重难点 | Mind map retelling · Real-life advice |
| 7 教学过程总览 | Make a prediction |
| 8 Step 1 Leading | Pre-class mind map · A Healthy Helper Wanted · Look and classify |
| 12 Step 3c | Read & fill in the table · with sentence frames · Read & answer questions |

共 12 处装饰副标全部清除，验证通过：v29 中文/中英 mix 节点完全无残留装饰副标。

保留的小字：
- 页头次标 italic 灰（"Teaching Procedures Overview"）— 整页副标，有信息价值
- banner 标签头（"DESIGN INTENT · 设计意图"）— 区段标识
- 图下圆点列表正文 — 信息密度需要

## v29 之前演进概览

- v12: 全局 KaiTi → Microsoft YaHei
- v13-v16: 大幅留白 + 单 banner 设计意图
- v17-v20: 字号系统统一
- v21-v25: 教学过程页大图卡片化
- v26-v27: slide 5/7 微调
- v28: slide 2-6 全面流程图化
- **v29: 删装饰小字（本轮）**

## v28 关键变化（v27 → v28：流程图化重构）

v27 仍残留多张"白色大卡格子"风格，看着像 PPT 模板堆砌。v28 把 slide 2-6 全部改成圆形节点 + 箭头连接的流程图。

**slide 2 整体设计思路**：3 节点横轴流程
- 单元主题（红） → 学习活动观（橙） → 任务情境（青）
- 中间节点下方挂三阶活动观（学习理解→应用实践→迁移创新）小流程
- 右节点下方挂三阶任务（了解→改善饮食）编号列表

**slide 3 语篇研读**：3 节点横轴 + 3 列垂直分隔
- What/Why/How 三圆环 60px，主轴线穿过
- 节点下方 3 列文字（用细分隔线区隔，不用大白卡）
- How 列底部嵌入"总-分-总"垂直流程小图

**slide 4 学情分析**：3 节点诊断流程
- 已有基础（红） → 存在困难（橙） → 教学策略（青）
- 每节点下方挂圆点列表/胶囊 chip
- 底部 banner 显示"习惯→危害→原因→建议"逻辑链

**slide 5 核心素养四维**：辐射型流程
- 中心圆「核心素养」（深红） + 4 个圆环节点（上下左右）
- 4 条粗连接线分色辐射，节点 65px
- 每个节点旁边纯文字详情，不再用大白卡

**slide 6 教学重难点**：垂直流转流程
- 左侧主轴：教学重点（红） ↓ 教学难点（橙），两个 58px 圆环节点
- 右侧文字详情 + 三个 chip / 编号列表
- 底部接突破策略 chip

**slide 7 教学过程总览**（已在 v27 调整，本版保留）：4 节点横轴流程，等宽 260px。

## v25-v26 大图教学卡（slide 8-14 保留至 v28）

每张活动卡 = 大图 + 标号圆环 + 中文主标 + 英文副标 + 3 行细节。

## v20 字号层级系统（保留至 v28）

| 层级 | 字号 | 用途 |
|---|---|---|
| H1 主标 | 30-32 | 页头 + 卡片大标题 |
| H2 卡标 | 26-28 | 卡片主标 / Step 名 |
| H3 强调 | 22-24 | 卡内小标题 / 关键词 |
| H4 副标 | 20-21 | 节点说明 / 流程关键词 |
| Body 正文 | 17-18 | 卡内核心说明 |
| Caption 装饰 | 15-16 | banner 标签头 |
| Footnote | 13-14 | 装饰小标签 |

## v28 之前演进概览

- v12: 全局 KaiTi → Microsoft YaHei
- v13-v16: 大幅留白 + 单 banner 设计意图
- v17-v20: 字号系统统一
- v21-v25: 教学过程页大图卡片化
- v26-v27: slide 5/7 微调
- **v28: slide 2-6 全面流程图化（本轮）**

## v38 16 页结构

| # | PART | 页面 | 教学设计文档对应 | 教学设计原图 |
|---|---|---|---|---|
| 1 | — | 封面（navy + 5 PART 圆形列表） | — | — |
| 2 | **01** | 整体设计思路（主题 + 活动观 + 任务情境流程图） | §1 整体设计思路 | — |
| 3 | **01** | 语篇研读 What/Why/How（3 卡 + 总分总结构图） | §1 语篇研读 | — |
| 4 | **02** | 学情分析（基础/困难/策略 三栏） | §2 教学背景分析 | — |
| 5 | **03** | 教学目标 4 维（中心圆 CORE + 4 卡 2x2） | §3 教学目标分析 | — |
| 6 | **03** | 教学重点 · 教学难点 | §4 教学重难点 | — |
| 7 | **04** | 教学过程总览（Step 1-4 横向流程） | §5 教学过程设计 | — |
| 8 | **04** | Step 1 Leading in | §5 Step 1 | image_001/002/003 (3 张) |
| 9 | **04** | Step 2 Pre-reading | §5 Step 2 | image_004 (1 张) |
| 10 | **04** | Step 3a Fast reading | §5 Step 3a | image_005 (1 张) |
| 11 | **04** | Step 3b Careful Para 2 | §5 Step 3b | image_006/007 (2 张) |
| 12 | **04** | Step 3c Para 3&4 + Retell | §5 Step 3c | image_008/009/010 (3 张) |
| 13 | **04** | Step 3d Para 5 + Deep | §5 Step 3d | image_011/012 (2 张) |
| 14 | **04** | Step 4 Post-reading | §5 Step 4 | image_014/015/016/017 (4 张) |
| 15 | **05** | 教学评价 + 板书设计（左流程图 + 右汉堡） | §6 + Blackboard | — |
| 16 | — | Thank You | — | — |

## 文件夹结构

```
说课/
├── README.md                       # 本文件
├── .claude/
│   └── launch.json                 # dev server 配置（preview-html on :8000）
├── 00_素材/                        # 原始资料：教学设计 docx/md + 参考 PDF
│   └── U4阅读课_教学设计_蔡燕慧_files/  # 文档自带的 image_001~019
├── 01_阅读课截图/                   # 阅读课件 24 张 PNG（v9 时代用，现已被 image_xxx 替代）
├── 02_构建/                        # ★ 当前主脚本
│   ├── build_ppt.py                # 自动版本化打包脚本（推荐）
│   ├── build_svg_inline_html.py    # 自动版本化预览生成器
│   ├── build_ppt_v1-v8.py          # 历史 build 脚本（已废弃）
│   ├── build_ppt_v11.py            # 已被 build_ppt.py 取代
│   └── render_v*.py                # v2-v9 历史渲染脚本（保留）
├── projects/
│   └── eat_well_speaking_ppt169_20260522/   # ★ 项目主仓
│       ├── design_spec.md          # 设计规范
│       ├── spec_lock.md            # 执行锁
│       ├── sources/                # 教学设计 .md + 参考 PDF JPG
│       ├── images/                 # 教学设计 image_001~019 + 24 张课件截图
│       ├── svg_output/             # 16 张原始 SVG（直接编辑这里）
│       ├── svg_final/              # 同步副本（build 时实际读取）
│       ├── notes/                  # 16 个分页讲稿 .md
│       └── backup/                 # 历史快照
└── 03_输出/                        # ★ 交付物
    ├── latest_说课课件.pptx          # 最新版（自动覆盖）
    ├── latest_preview.html          # 最新预览（自动覆盖）
    ├── v{N}_说课课件.pptx            # 当前版本固定快照
    ├── v{N}_render_png/             # 当前版本渲染中间产物
    └── _archive/                    # 全部历史版本
        ├── v{N}_说课课件.pptx
        ├── v{N}_preview.html
        ├── v{N}_changelog.md
        ├── v{N}_render_png/
        └── v1-v9 旧版历史
```

## 三种使用方式

### 1. WPS / PowerPoint 演示
双击 `03_输出/latest_说课课件.pptx`（或具体版本 `v12_说课课件.pptx`）：
- **演示视图**：F5 全屏放映
- 当前版本是图片型 PPTX（高清 PNG 全幅），不可直接编辑文字。如需文字级编辑，参考下方「重新生成 PPTX」流程改 SVG 后重跑

### 2. 浏览器预览
- 启动：`preview-html` server（已在 `.claude/launch.json` 配好，端口 8000）
- 访问：`http://localhost:8000/latest_preview.html`
- 单文件可分发，所有图片已 base64 内联

### 3. 重新生成 PPTX

```bash
cd "C:/Users/Oo/Desktop/zzz/说课"

# 1. 编辑 SVG 源（任意文本编辑器）
notepad "projects/eat_well_speaking_ppt169_20260522/svg_output/05_教学目标.svg"

# 2. 同步到 svg_final（build 实际读取这里）
cp projects/eat_well_speaking_ppt169_20260522/svg_output/*.svg \
   projects/eat_well_speaking_ppt169_20260522/svg_final/

# 3. 自动版本化打包：版本号 +1，输出 v{N}_说课课件.pptx + 归档 + latest 别名
python 02_构建/build_ppt.py

# 4. 同步重生成预览（版本号自动跟 PPTX 对齐）
python 02_构建/build_svg_inline_html.py
```

每次跑完会看到：
- `03_输出/latest_说课课件.pptx`（最新版）
- `03_输出/v{N}_说课课件.pptx`（不可覆盖快照）
- `03_输出/_archive/v{N}_说课课件.pptx`（归档副本）
- `03_输出/_archive/v{N}_changelog.md`（自动写时间戳）

## 设计要点

- **暖色食物配色**：番茄红 #E24A33 + 阳光橙 #FF8C42 + 黄油黄 #FFC84D + 深蓝 #294266 + 蓝绿 #29A8A0 + 草莓粉 #FFA89E
- **图标**：tabler-filled 库统一风格（apple / bulb / award / heart / school / book / bolt / circle-check / alert-triangle / pencil / photo / player-play）
- **字体**：标题 28-32pt，正文 14-18pt，cover 80-120pt，PART 标 16pt
- **课件实拍**：12 张原阅读课件 PNG 嵌入 Step 1-4 各页（OCR 核对真实对应）
- **PART 节奏**：5 PART 平铺 + 章节标签随页头出现（仿参考说课 PDF 风格）

## 内容来源

- **教学设计原文**：莲河中学 蔡燕慧《U4阅读课 教学设计》（v9 内容唯一来源，逐字未改）
- 课程标准：《义务教育英语课程标准（2022 年版 2025 修订）》
- 阅读课课件原稿：莲河中学 蔡燕慧《七下U4B 阅读课课件》
- 说课结构：参考说课 PDF（5 PART 框架）
- 工具：ppt-master skill（v3.5.0）—— SVG 多页系统 + DrawingML 原生导出

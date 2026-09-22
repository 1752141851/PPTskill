# 10 · 模板学习与 Design DNA

模板库的价值不是"能套用整套模板"，而是**能抽出规律并迁移**：
配色体系、字阶、栅格、圆角习惯、动效偏好、页面原型分布。
这一层做起来，制作就不再靠猜，而是有数据支撑的选型。

本文件说明三层工具链：**索引 → 画像 → 复用**。

---

## 一、工具链与产物

| 阶段 | 脚本 | 产物 | 耗时量级 |
|---|---|---|---|
| 索引 | `template_indexer.py` | `<外部素材库>/index.json` | 124 份 < 1 秒 |
| 画像 | `template_profiler.py` | `<外部素材库>/template_profile.json` | 124 份约 3 秒 |
| 设计 DNA | `design_tokens.py --from-pptx` | `design_tokens.json` | 单份 < 1 秒 |
| 组件库 | `component_extractor.py` | `<外部素材库>/component_manifest.json` + `<外部素材库>/components/` | 单份 < 1 秒 |

```bash
# 在技能根目录执行；三层产物落到技能外的素材库目录（派生数据，不入分发包）；将下面占位路径替换为实际绝对路径，并给路径加引号
python scripts/template_indexer.py    "<模板库>" -o <外部素材库>/index.json
python scripts/template_profiler.py   --root "<模板库>" -o <外部素材库>/template_profile.json
python scripts/design_tokens.py       --from-pptx "<认可稿.pptx>" -o design_tokens.json
python scripts/component_extractor.py --root "<模板库>" --out <外部素材库>/component_manifest.json --lib <外部素材库>/components/
```

> **两个参数陷阱（实测踩过）**
> 1. `template_profiler.py` 的 `--out-deck` **只在 `--one` 单件模式下生效**；
>    批量建库（`--root`）必须用 `-o/--out`。给错参数**不报错**，只会默默写到默认的
>    `template_profile.json`（当前目录），容易以为写成功了。
> 2. `template_indexer.py` 的模板库根目录是**位置参数**，没有 `--root`。

---

## 二、索引层（快）

只读 zip 头部与少量 XML，回答"这个库里有什么"。字段：
文件、页数、画布比例、主题数、媒体数、morph 页数、触发器页数。

用途：**先筛，再深挖**。124 份全量做深画像没必要，先用索引按页数/比例/动效密度过滤。

---

## 三、画像层（深）

`template_profiler.py` 对每份模板产出下列字段（`template_profile.json → templates[]`）：

| 字段 | 内容 | 怎么用 |
|---|---|---|
| `slides` / `slide_size` | 页数、画布尺寸与比例 | 判断是否 16:9 可直接复用 |
| `theme_colors` | 主题色板原始值 | 母版级配色 |
| `palette` | `brand_used` / 使用频次直方图 | **实际在用**的色，比主题色更真实 |
| `fonts` | 字体族与用法统计 | 判断字体依赖风险 |
| `grid` | `margin_in`（版心边距） | 直接拿来当新版心 |
| `round_radius` | 圆角半径分布 | 复用圆角习惯 |
| `motion` | `morph_pages` / 触发器 / 时序统计 | 判断动效风格 |
| `archetypes` | 页面原型分布（封面/章节/时间轴/卡片…） | **选版式原型的依据** |
| `recommended_pages` | 推荐可参考的页 | 直接跳到好页看 |
| `recommended_components` | 推荐可复用的组件 | 与组件库联动 |
| `taxonomy` | 推断的行业/场景标签 | 跨库检索 |
| `risks` | 风险提示（3D/嵌入字体/异常） | 复用前先看风险 |

库级统计（`template_profile.json → library`）：
`template_count`、`total_pages`、`morph_pages`、`trigger_pages`、
`industry_hist`、`scene_hist`、`color_hist`、`font_hist`。

### 两个必须小心的坑（都已修）

1. **版心边距不能用全部形状算。** morph 的飞入起点会把形状"停"在画布外，
   用全部形状算出的边距是负的。画像只统计**在画布内**的形状。
2. **画布外的形状不等于排版跑偏。** 需要区分"morph 停放位"（正常）
   与"真的超出画布"（异常），`risks` 里两者分开报告。

---

## 四、Design DNA：`design_tokens.json`

### 从已有稿反向抽取

```bash
python scripts/design_tokens.py --from-pptx "<客户认可的稿子.pptx>" -o dt.json
```

抽出来的结构（经 `derive()` 补派生色后）：

| 组 | 键 |
|---|---|
| `colors` | `primary` `primary_deep` `accent` `ink` `sub` `paper` `surface` `line` `semantic` + 派生 `primary_soft` `primary_tint` `on_primary` |
| `typography` | `scale_pt`（`hero/display/h1/h2/h3/body/body_sm/caption/data/label`）、`line_spacing`、`cjk_family`、`latin_family`、`weights` |
| `spacing` | `unit`(8) / `scale` / `margin_in` / `gutter_in` |
| `grid` | `canvas_in` / `ratio` / `columns`(12) / `margin_in` / `gutter_in` |
| `shapes` | `round_radius_in` / `stroke_pt` / `shadow` / `has_3d` / `has_custgeom` |
| `confidence` | 各组置信度（`high`/…），**低置信度要人工确认** |

**"从已有稿抽取"是最可靠的路径**：客户认可的东西，DNA 就是它，
不需要你去猜"科技蓝到底该多蓝"。

### 从需求正向生成

```bash
python scripts/design_tokens.py --from-brief brief.json -o dt.json
```

`brief.json` 支持字段（实测样例）：

```json
{"industry": "互联网/科技", "scene": "品牌发布会",
 "mood": "冲击优先", "density": "loose", "animate": true,
 "brand_colors": ["#123456", "#ABCDEF"]}
```

八个内置预设，按 `industry`/`scene`/`mood` 关键词自动命中：

| 预设 | 命中关键词（摘要） |
|---|---|
| 政务红 | 政务、政府、党建、国企、央企、报告、总结 |
| 金融金 | 金融、投资、银行、基金、证券、保险、财报 |
| 暗黑发布会 | 发布、发布会、新品、舞台、科技感 |
| 墨绿高级 | 文化、艺术、文旅、东方、传统、质感 |
| 莫兰迪灰 | 温柔、女性、美妆、生活、柔和、高级灰 |
| 教育橙 | 教育、培训、课程、校园、青少年 |
| 沉稳藏青 | 战略、规划、制造、工业、严谨 |
| 科技蓝 | 科技、互联网、数字、智能、AI、SaaS、产品 |

`brand_colors` 一旦给了，`primary`/`accent` 直接取品牌色，预设只补其余角色。

### 校验

```bash
python scripts/design_tokens.py --check dt.json
```

校验项：正文对比度（WCAG）、字阶单调性（大标题不得小于正文）、
正文最小 12pt、版心边距合理性。**不合格的 tokens 会污染整份稿子，先卡在这里。**

---

## 五、组件库

### 抽取

```bash
python scripts/component_extractor.py --root "<模板库>" \
    --out component_manifest.json --lib components/ --min-score 75 --limit 8
python scripts/component_extractor.py --list component_manifest.json
```

每个组件记录的字段：
`component`（原型）、`label`、`archetype`、`score`、`shape_count`、`kinds`、
`colors`、`fonts`、`font_sizes_pt`、`slots`（可替换文本槽）、`deps`（媒体依赖）、
`recolor_targets`（**必须换成目标色的色值**）、`backend`、`source_file/page`、
`lib_file`（XML）、`scaffold`（可运行迁移脚本）。

### 组件是 STRUCTURAL，不是"可拖拽对象"

**这是最重要的认知**：抽出来的是"一页里若干形状的 XML 片段"。
PowerPoint 没有"导入一页中的一个组件"的正式入口，所以复用方式只有一条：
用 `Pptx.merge_fragment()` 把片段塞进目标页 + 重新着色 + 改字号。

`merge_fragment(idx, fragment, color_map, size_map, dx, dy, src, src_page, rename_prefix)`
一次解决四个必然踩到的坑：

| 坑 | 后果 | 处理 |
|---|---|---|
| `cNvPr` id 冲突 | morph 配错对象、动画丢失 | 整体平移到当前页最大 id 之后，`spTgt@spid` 同步偏移 |
| 颜色脱离设计系统 | 视觉 QA 判"杂色" | `color_map` 批量换色 |
| 字号不匹配 | 层次失衡 | `size_map` 批量改字号 |
| 媒体关系断裂 | **PowerPoint 打不开** | 给了 `src`/`src_page` 才搬媒体；缺了**直接报错**，绝不静默产出坏文件 |

### 迁移脚手架是可运行的

每个组件旁边会生成 `<id>.scaffold.py`，**改两处常量就能跑通**：

```python
TARGET = '目标deck.pptx'      # ← 改成已存在的 pptx
... color_map={...}           # ← 右值换成目标设计系统色
... size_map={...}            # ← 右值换成目标字阶
```

脚手架已做过端到端验证：演示稿抽出的 15 个组件全部能跑通并通过 `verify()`。

---

## 六、跨模板检索的实际用法

典型场景："要做一份政务汇报，参考 A 模板的卡片版式 + B 模板的配色"。

```
1. 先按 library.industry_hist / scene_hist 定位候选模板
2. 看 template_profile 的 archetypes，挑"卡片矩阵页"做得好的模板
3. 从该模板的 recommended_pages 取页号，用组件库抽出该页组件
4. 用 B 模板 design_tokens.json 的色板 + 字阶做 color_map / size_map
5. merge_fragment 落到新稿，跑视觉 QA 确认脱离设计系统的色已清零
```

**第 5 步不能省。** 跨模板复用必然带进原模板的杂色，QA 是唯一的收口。

---

## 七、边界与自律

| 事项 | 说明 |
|---|---|
| 组件粒度 | 只到"页内形状片段"。母版/版式级元素（页脚、导航条）**不抽**，搬走会错位 |
| 组件评分 | `score` 是结构完整度与可复用性的启发式，不是美学评分 |
| 相似去重 | 同 `component + shape_count + kinds + 色数` 视为近似重复，只留最高分 |
| 置信度 | `design_tokens.confidence` 低时必须人工确认，不要直接投产 |
| 版权 | **学习规律 ≠ 复制作品**。抽取的是色板/字阶/栅格这类不可版权化的规律；不要把别人的成套版式原样交付 |
| 不承诺 | 不承诺"组件拖拽即用"，不承诺"任意模板都能 100% 还原" |

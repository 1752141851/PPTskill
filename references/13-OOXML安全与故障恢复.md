# 13 · OOXML 安全与故障恢复

生成/改写 PPTX 最贵的 bug 不是"效果不对"，而是**文件打不开**。
PowerPoint 对损坏的处理方式是"拒绝打开整个文件，且不告诉你哪一页有问题"。
本文件把这类故障的原因、定位手段、恢复策略固定下来。

---

## 一、包结构地图

`.pptx` 本质是一个 zip。必须认识的部件：

```
[Content_Types].xml           ← 扩展名的默认类型 + 部件的覆盖类型（缺了就拒开）
_rels/.rels                   ← 包级关系，指向 presentation
ppt/presentation.xml          ← 页序、画布尺寸 sldSz
ppt/_rels/presentation.xml.rels ← 页 → slide 的关系（漏一页就丢一页）
ppt/slides/slideN.xml         ← 页面内容（spTree：形状树）
ppt/slides/_rels/slideN.xml.rels ← 页 → 图片/视频/备注 的关系（**最容易断**）
ppt/slideMasters/…            ← 母版（版式与主题的根）
ppt/slideLayouts/…            ← 版式
ppt/notesSlides/…             ← 演讲者备注
ppt/media/…                   ← 图片/音视频二进制
ppt/theme/…                   ← 主题色板与字体方案
ppt/charts/、ppt/diagrams/、ppt/fonts/、ppt/embeddings/  ← 图表/图示/嵌入字体/OLE
```

### 三个规律

1. **有部件就必须有"注册"**：进 `[Content_Types].xml`（Default 或 Override），
   否则 PowerPoint 拒开。
2. **有引用就必须有"关系"**：`r:embed="rIdN"` 必须在同页的 `slideN.xml.rels` 里
   有对应 `<Relationship>`，否则是悬空引用。
3. **有文件就必须有"入口"**：存在 `ppt/slides/slide9.xml` 但
   `presentation.xml.rels` 里没有它，这一页就**静默消失**——不报错，只是不见了。

### 第四条规律：`namelist()` 里混着"不是文件的东西"

`zipfile.namelist()` 返回的不全是部件——PowerPoint 存盘时会一并写入**目录项**：
名字以 `/` 结尾、内容为空（如 `ppt/media/`、`ppt/slideLayouts/_rels/`、
`ppt/slideMasters/_rels/`）。它们合法，但一旦被当成成员参与统计就会出错。

真机实测（SS31 图片轮播模板，37.8 MB）：

| 统计口径 | 错值（含目录项/rels） | 正确值 |
|---|---|---|
| `ppt/media/` 下"文件"数 | 51（多一个空名字） | **50** |
| 母版数 | 6 | **2** |
| 版式数 | 28 | **13** |

错值带来的不是崩溃，而是**每次都会出现的假警报**：孤儿媒体"1 个 / 0.0 MB"
且文件名是空字符串；"版式 28 个"看着像套了 28 套版式。
假警报比漏报更糟——它会让使用者学会无视这类提示。

**规则**：凡对 `namelist()` 做前缀判断，一律补上 `and not n.endswith('/')`。
本项目在 `verify()`、`deck_audit`、`pptx_forensics`、`template_indexer`、
`template_profiler`、`visual_audit` 六处都踩过同一个坑
（`tests/test_rework.py::T04_ZipDirectoryEntries` 守着）。

**反向警告**：`Pptx.__init__` 加载时**刻意保留**目录项，不要"顺手清理"。
真实 PowerPoint 文件的目录项若被过滤掉，"读入 → 保存"就会凭空少掉若干成员，
`pptx_diff` 立刻报一堆"部件被删除"。**过滤只放在消费者侧，不放在载入侧。**

---

## 二、四条致命规则

### 规则 1 · 元素顺序不可换

OOXML 用的是 XSD `sequence`，**顺序错了 PowerPoint 静默丢弃**（不报错）。
这是最难查的一类问题：文件能打开，效果没了。

| 元素 | 必须在 |
|---|---|
| `<p:nvSpPr>` → `<p:spPr>` → `<p:style>` → `<p:txBody>` | 这个先后顺序 |
| `<a:off>` → `<a:ext>` | `<a:xfrm>` 内 |
| `<a:prstGeom>` / `<a:custGeom>` | `<a:xfrm>` 之后 |
| `<a:solidFill>` → `<a:ln>` | `<p:spPr>` 内，填充在前描边在后 |
| `<p:timing>` | `<p:sld>` 的**最后** |

> 详见 SKILL.md 的六条铁律与 `references/05`。

### 规则 2 · `cNvPr@id` 同页唯一

同一页的所有形状 `id` 必须唯一。冲突的后果**不是报错**，而是：

- morph 配错对象 → 动效跳到别的元素上
- 时序 `spTgt@spid` 指向歧义 → 动画失效
- 严重时 PowerPoint 直接丢形状

**合并任何形状片段前，必须把 id 整体平移到当前页最大 id 之后。
时序里的 `spTgt@spid` 要同步偏移**——只改 id 忘改 spid，动画会指空。
`Pptx.merge_fragment()` 已把这两件事绑在一起做。

### 规则 3 · 时序结构不可拼错

`<p:timing>` → `tmRoot` → `seq(nodeType="mainSeq")` → 顶层 `<p:par>` 组。

- **一个 `onClick` = 一个顶层 `<p:par>` 组 = 一次点击走一步**。
  把多个 onClick 塞进同一组，效果是"点一次全部出现"——看似能用，实为错。
- 只有**第 0 组**带 `evt="onBegin" tn=2`（铺底/自动起），其余只有
  `<p:cond delay="indefinite"/>`。
- `nodeType="interactiveSeq"` 标在**内层 `<p:cTn>`** 上，不在 `<p:seq>` 上。
  用正则找它必须先定位 seq 块再看内容——直接匹配 `<p:seq ... interactiveSeq>`
  永远匹配不到。

### 规则 4 · 关系链必须闭合

图片/视频/音频搬动时三件事一起做：

1. 二进制进 `ppt/media/`
2. 扩展名进 `[Content_Types].xml` 的 `<Default>`
3. `slideN.xml.rels` 增加 `<Relationship>`，`r:embed`/`r:link` 指向新 rId

漏第 2 条 → 拒开；漏第 3 条 → 悬空引用。
**所以 `merge_fragment()` 在片段有媒体引用却拿不到 `src`/`src_page` 时直接抛错**，
而不是静默产出坏文件。

---

## 三、`verify()` 覆盖什么

`Pptx.verify()` 是纯静态自检（不需要 PowerPoint），**排在第一位的是 XML 良构性**：

| 检查 | 为什么最要命 |
|---|---|
| 所有 `.xml` / `.rels` 的 XML 良构 | 任一部件不良构 → PowerPoint 拒绝打开**整个文件**，且不说是哪一页 |
| 单页多个 `<p:timing>` | 时序冲突 |
| 单页多个 `tmRoot` | 时序树重复 |
| 形状 id 重复 | morph 配对错误、动画指空 |
| **动效指向不存在的形状**（孤儿动效） | PowerPoint 提示"内容有问题"，或静默跳过整页动画；页面看着却完全正常 |
| 引用的 rels / 媒体是否存在 | 悬空引用 |
| Content_Types 是否登记 | 缺登记 → 拒开 |

> 孤儿动效的判定：本页 `<p:spTgt spid="N"/>` 的 id 集合 **减去** 本页
> `<p:cNvPr id="N"/>` 的 id 集合，差集即悬空引用。
> 改动方式：`delete_shape` 之后紧接 `resync_timing(idx)`。
> 该检查在 126 个真实商业模板上跑过，**0 假阳性**（不会误报正常稿）。

**`verify()` 通过 ≠ 效果正确。** 它只保证"能打开"，不保证"动起来对"。
效果必须靠 `com_probe.py` 实机验证——这两件事不能互相替代。

---

## 四、故障定位流程

"打不开"的时候按这个顺序查，每一步都能缩小范围：

```
① 能不能当 zip 解开？
   python -c "import zipfile;zipfile.ZipFile('x.pptx').testzip()"
   → 报错说明文件本身损坏（传输/未写完/被覆盖）

② 逐个部件验 XML 良构
   python scripts/safe_write.py --validate x.pptx
   → 直接指出哪个 part 不良构

③ 结构与注册校验
   同一命令会检查：页数、rels 闭合、Content_Types、形状 id 唯一性

④ 与上一版做结构 diff
   python scripts/pptx_diff.py V000_original.pptx V001_xxx.pptx
   → 定位"这次改动引入了什么"

⑤ 实机确认效果
   python scripts/com_probe.py x.pptx --info --list-transitions
```

第 ④ 步是关键：**有了 V000 快照，就能把范围从"整个文件"缩到"这次改了什么"。**
这就是"原稿只读 + 版本链"除了保命之外的第二个价值。

---

## 五、常见"PowerPoint 打不开"原因表

| 现象 | 原因 | 定位 | 修复 |
|---|---|---|---|
| 完全拒开，无提示 | 某 part XML 不良构 | `safe_write --validate` | 修该 part 的 XML |
| **完全拒开，报"文件或目录损坏"(0x80070570)** | **颜色值带了 `#`**：`<a:srgbClr val="#FBFAF8"/>` 不合规 | `unzip -p x.pptx ppt/slides/slide2.xml \| grep -o 'val="#[0-9A-Fa-f]*"'` | 去掉 `#`（见 §20） |
| 加图后拒开 | `[Content_Types].xml` 缺图片扩展名 Default | 看该文件 | 补 `<Default Extension>` |
| 加页后少一页 | `presentation.xml.rels` 漏了该页关系 | 比对 rels 与 slides 数 | 补 Relationship |
| 图片显示为红叉 | `r:embed` 指向不存在的 rId | 比对 `slideN.xml.rels` | 补关系或改 rId |
| 动画全部失效 | `p:timing` 顺序不在最后 / 结构拼错 | `com_probe --dump-timing` | 重建时序 |
| morph 消失 | `mc:AlternateContent` 结构被破坏 | `com_probe --list-transitions` | 修结构（Choice/Fallback 都在） |
| 部分形状不见 | `cNvPr@id` 重复 | `verify()` 报 id 重复 | 偏移 id 与 spTgt |
| 文字跑位/溢出 | 字体替换 | `com_probe --export-png` | 换字体或嵌入字体 |
| 视频不动 | 播放条件缺失 / 编码不支持 | `com_probe --info` | 重设播放条件；确认 H.264/AAC |
| 提示"需要修复"但能打开 | 轻微结构问题（多为 rels/CT） | `safe_write --validate` 的 WARN | 按提示修 |
| 中文路径导出失败 | PowerPoint COM 的 `Export`/`SaveAs` 不支持非 ASCII 路径 | —— | 用 `com_probe` 的 ASCII 中转目录（已内置） |
| 打开很慢/文件巨大 | 未压缩的媒体、重复媒体 | 看 `ppt/media/` 体积 | 转码 + 去重 |

---

## 六、恢复策略

### 层级一：回滚到上一版（首选）

```bash
python scripts/safe_write.py --workdir <目录> --chain          # 看版本链
python scripts/safe_write.py --workdir <目录> --rollback 1     # 退一步
```

因为版本链只增不改、原稿永远只读，**回滚是零风险的**。
这是所有恢复手段里最快、最可靠的一条——所以第一步永远是"有版本链"。

### 层级二：定向修复

已知问题部件时，直接从 V000 里取该部件覆盖回去：

```python
from pptx_effects import Pptx
d = Pptx('坏文件.pptx')
good = Pptx('V000_original.pptx')
d.parts['[Content_Types].xml'] = good.parts['[Content_Types].xml']
d.save('修好.pptx')
print(Pptx('修好.pptx').verify() or 'OK')
```

**适用**：注册表损坏、rels 丢失、单个 media 部件损坏。
**不适用**：页面内容本身的错误（那要回滚）。

### 层级三：抽取内容重建

结构已严重损坏但内容要救：

1. 把 `ppt/slides/slideN.xml` 逐个用 `lxml`/`minidom` 尝试解析
2. 能解析的，用 `sp_tree_inner()` 取出形状片段
3. 用 `Pptx.blank()` 新建干净底稿，逐页 `merge_fragment()` 重建
4. `verify()` 通过后交付

**代价**：母版/版式/主题会换成新底稿的，视觉有差异；动画需重建。
**只在没有 V000 时用。**

---

## 七、防患：把安全做成流程而不是纪律

| 措施 | 效果 |
|---|---|
| 原稿登记为只读 + V000 快照 | 最坏情况一定有退路 |
| 版本链只增不改 | 任意步可回滚 |
| 事务式提交（staging → validate → promote） | 不留半成品版本 |
| 提交前必跑 `verify()` | 挡住 90% 的"拒开"类问题 |
| 提交后必跑 `pptx_diff` | 挡住"静默丢失动效/媒体" |
| 含动画/媒体必跑 `com_probe` | 挡住"静态通过但播不出来" |
| 每次改动只做一类事情 | 出问题时范围清晰 |

**最后一条尤其重要**：一次提交里既改配色又加动画又换母版，
出问题后你无法判断是哪一项引起的。**小步提交，每步可回滚。**

---

## 八、定位形状容器：不要只认 `<p:sp>`

**症状**：按名字搬运形状的脚本（`move_before` / `move_to_back` 一类）
跑十几轮后**假死**（数分钟无输出、内存飙升），或产出的 XML 结构错乱。

**根因**：容器标签认错。照片/图表/组合的容器分别是：

| 对象 | 容器标签 |
|---|---|
| 自选图形、文本框 | `<p:sp>` |
| **图片** | **`<p:pic>`** |
| 组合 | `<p:grpSp>` |
| 表格 / 图表 / SmartArt / OLE | `<p:graphicFrame>` |

若只按 `<p:sp>` 找「名字前面最近的开标签」，处理 `<p:pic>` 时会退回到**上一个真正的
`<p:sp>`**（在它之前），于是 `blk = x[s:e]` 把一大段相邻 XML 一起切走；
再插到锚点前面 → **XML 长度指数增长** → 假死。

**正确写法**：在候选标签中取**最靠后的那个开标签**，再用同名闭合标签收尾。

```python
_TAGS = ('p:sp', 'p:pic', 'p:grpSp', 'p:graphicFrame')

def _open_at(x, tag, end):                     # 兼容 <tag> 与 <tag ...>
    return max(x.rfind('<%s>' % tag, 0, end), x.rfind('<%s ' % tag, 0, end))

def _block(x, name):
    p = x.find('name="%s"' % name); assert p > 0
    s, tag = max((_open_at(x, t, p), t) for t in _TAGS if _open_at(x, t, p) >= 0)
    close = '</%s>' % tag
    e = x.find(close, p); assert e > 0
    return s, e + len(close)
```

库内 `Pptx._SP_RE` 已正确处理这四类容器；**自己写的临时脚本最容易在这翻车。**

---

## 九、几何映射：数学坐标 y 向上，画布 y 向下

把参数曲线（心形、星形、花瓣等）映射到 EMU 画布时，
**必须对 y 取反**，否则图形上下颠倒。

```python
canvas_y = CY - (y_math - cy) * s      # 注意减号
```

**这类错误「越界检查」查不出来** —— 镜像后的图形仍落在画幅内。
**唯一可靠的发现方式是渲染出来看**（COM `Slide.Export` 或 LibreOffice）。
所以：**凡是新算的几何布局，第一件事就是出图看一眼，再谈参数微调。**

---

## 十、用一批小对象拼出一个图形轮廓

**结论：轴对齐矩形拼不出平滑轮廓。** 矩形的并集边界只有横/竖段，
用 30 个左右的大矩形去拼心形，结果一定是「树/蘑菇」而不是爱心。
（已验证的失败路线：双环点阵→太稀；行扫描填充→顶平底细尾；三重心轮廓大照片压边→凹口被填平。）

**可行解法：沿轮廓切线旋转每个对象**，让其长边顺轮廓铺开，
形成连续缎带 → 轮廓不断线、凹口与尖角都保得住。

要点：
1. 轮廓用密集采样多边形（等**弧长**布点，不要等参数，否则尖角处会挤堆）。
2. 对象长边 = 该处弧长间距 × 1.15~1.20（互相压边）；短边按素材宽高比。
3. 旋转角 = 相邻点连线方向；用 `atan2(dy, dx)`，画布 y 向下则角度天然是顺时针为正，
   再折到 `(-90, 90]` 避免图片倒过来。
4. **凹口/缺口要主动「按弧长挖空」**，否则压边的对象会把凹口填平（爱心就没有两瓣了）。
5. 最后按**旋转后包围盒**（`hx = L/2·|cos| + W/2·|sin|`）重新缩放居中，否则会越界。

**验证**：从 slide XML 回读 `animMotion` 的 path 反算终点坐标，与布局表比对
（实测最大偏差 0.0001in）；再渲染一张定格图肉眼确认。

---

## 十一、改图片尺寸 ≠ 改图片裁切 —— 别把客户照片拉变形

**症状**：把一批照片统一塞进同一个形状（如全部 0.72×0.54）后，
人物脸型变宽/变长，但「尺寸参数看着都对」。

**根因**：`<p:blipFill>` 如果长这样——

```xml
<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
```

——**没有 `<a:srcRect/>`**，图片就是**被直接拉伸填满形状**的。
一旦形状宽高比 ≠ 图片原生宽高比，就会变形。

客户底稿的照片原生宽高比往往**差异极大**（实测一批：0.75~1.693），
竖构图 3:4 的照片被塞进 4:3 形状会被横向拉宽 **78%**。

**修法：按比例写 cover 裁切，只裁不拉。**

```python
def cover_src_rect(img_w, img_h, tw, th):      # 返回 <a:srcRect/>；单位 1/1000 %
    ai, at = img_w/img_h, tw/th
    l = t = r = b = 0
    if ai > at:                                # 图片比格子宽 -> 裁左右
        cut = (1 - at/ai)/2; l = r = round(cut*100000)
    elif ai < at:                              # 图片比格子窄 -> 裁上下
        cut = (1 - ai/at)/2; t = b = round(cut*100000)
    return '<a:srcRect l="%d" t="%d" r="%d" b="%d"/>' % (l, t, r, b)
```

写入时插到 `<a:stretch>` 前面（先删掉已有的 `srcRect`）：

```python
blk = re.sub(r'<a:srcRect[^>]*/>', '', blk)
blk = blk.replace('<a:stretch>', rect + '<a:stretch>', 1)
```

原生尺寸怎么拿：`ppt/slides/_rels/slideN.xml.rels` 里把 `r:embed` 映射到 media 文件名，
再 `PIL.Image.open(io.BytesIO(parts['ppt/media/'+name]))` 读 `.size`。

**顺带的好处**：cover 裁切还能让不同比例的照片在同一网格里「看起来整齐」，
而不是靠统一形状硬拉。

---

## 十二、「无缝铺满」要量化，不能靠眼睛

做满屏照片墙 / 拼贴背景时，肉眼很难发现 1~2mm 的细缝。**用栅格化数空洞**：

```python
G = 0.05                                   # in
cov = [[0]*ny for _ in range(nx)]
for (cx, cy, tw, th) in tiles:             # 每个格子的中心与尺寸
    for i in range(nx):
        if not (cx-tw/2 <= i*G <= cx+tw/2): continue
        for j in range(ny):
            if cy-th/2 <= j*G <= cy+th/2: cov[i][j] = 1
holes = sum(1 for i in range(nx) for j in range(ny) if not cov[i][j])
assert holes == 0                          # 空洞 0 才算真无缝
```

同时核对面积账：`Σ(格子面积) ≥ 画幅面积`（多出来的部分是出血）。

**N 个对象要均分铺满整幅时**：若 N 是质数（如 31），均匀网格放不下。
**不要**把某几个格子改小（就不「均匀」了）——
让**一行多放一格 + 左右出血**：格子尺寸保持完全一致，首尾对象各露一半。
既均匀、又无缝、又铺满。

---

## 十三、「图片完整(contain)」与「无缝铺满(cover)」是互斥的两条路

客户需求常在两者间摇摆，**先判定要哪一条，再动手**，别在两个约束间反复调参：

| 诉求 | 做法 | 关键 |
|---|---|---|
| 图片**完整**、不裁不拉 | **contain** | 形状框的宽高比 = 图片原生宽高比；`blipFill` 里 `srcRect` **留空** |
| **铺满**、无缝、无空隙 | **cover** | 形状框固定；写 `<a:srcRect l/t/r/b>` 裁边（见 §11） |

- **contain 公式**：对宫格 `CW×CH`、图片原生宽高比 `a`：
  `w = CW if a ≥ CW/CH else CH·a ; h = w/a`。
  这样「框的宽高比 == 原生比」，`<a:stretch><a:fillRect/>` 正好填满 → 零拉伸零裁切。
- ⚠️ **两者不可兼得**：contain 时，非宫格比例的图片必然在格内留白 → 背景露出；
  cover 时图片必被裁边。**别指望又完整又无缝。**

### 铺占率的硬上限（省一轮往返的关键）
「均匀宫格 + contain + 要露背景」三者同时成立时，整体铺占率有**数学上限**：

- 单格填充率 = 图片面积 / 宫格面积。宫格宽高比固定时，图片原生比例越偏离它、填充率越低。
- 若图片原生比例是**双峰**（如竖版 0.75 一批 + 横版 1.4 一批），没有一个宫格宽高比能同时贴合两边
  → 单格填充率上限约 **76%**（本机 31 张实测）。
- 整体铺占 ≈ 单格填充率 × (宫格总面积 / 画幅面积)。就算把留边/缝压到最小，宫格总面积也到不了 100%
  → 整体铺占上限约 **50%**。

**结论**：这种约束下铺占 ~46% 已接近上限；想让照片更大/更满，只有两条路 ——
① 放大裁切（违反「完整」）；② 改非均匀（等高行 / 瀑布流）排版（违反「均匀」）。
**先把上限算给客户看，再让他选**，比闷头调缝调边高效得多。

## 十四、校验动画形状时：静态框 ≠ 终点

给「从中心飞出到落点」的形状做自动校验时，容易写错的对照关系：

- 形状在 slide XML 里的 **静态 `a:xfrm` 等于「起点」**（本例＝画面中心），**不是终点**；
- 真正的终点在 `<p:animMotion>` 的 `path` 里，要 `起点 + 位移` 反算。

所以正确校验是**两条独立断言**：
1. `静态框中心 vs 起点` 偏差 → 应为 0；
2. `animMotion 终点 vs 目标落点` 偏差 → 应 < 0.02in。

**别拿静态框去比对终点** —— 会全量报「不一致」，白白浪费一轮排查（本机踩过：31 张全报错）。
详见 §六·动画终点回读。

---

## 十五、把一批照片/碎片拼成「实心图形」（心形等）

给「N 个小矩形拼成一个图形」的需求（照片墙拼爱心、拼字母、拼 logo）时：

### 1) 图形轮廓：别用常见的心形公式
本机实测：隐函数 `(x²+y²−1)³ − x²y³ ≤ 0` **与** 参数式 `x=16sin³t, y=13cos t−5cos2t−2cos3t−cos4t`
的**凹口都太浅**（凹口深度只占高度 ~20%）。当碎片只有 30 个左右（≈6~8 行）时，
浅凹口在栅格化后**完全看不出是心形**，会拼成一个「菱形/圆块」。
→ **改用「两圆(叶) + 三角(尖)」构造**：左右各一圆（心 (∓a,0)，半径 R），下方一个三角（(±(a+R),0)→(0,−b)）。
凹口深度 = `R − √(R²−a²)`，**a 越接近 R 凹口越深**（a=R 时两叶相切，凹口最深）。按需调 a、b 即可。

### 2) 栅格化取格 + 精确 N 个
把图形画成高分辨率**掩膜**（PIL `ImageDraw`：两个 `ellipse` + 一个 `polygon`，`fill=255`），
再按正方格采样格心（点在掩膜内则取该格）。调格边长 s 使**格数 ≈ N**。

### 3) 左右对称的**奇偶陷阱**（关键）
对称图形 + 对称网格 ⇒ 格子天然**成镜像对** ⇒ 总数**必为偶数**！
- 要**奇数** N（如 31）：网格**列数 nx 必须为奇数**（这样中轴线上有一列格），或
- 多余格**成对丢弃**（只能减偶数个）——按「贴边程度」(`在±0.6s 处采样，外部点越多=越贴边`) 从最外圈开始丢。

### 4) 「实心」意味着 cover 裁切
碎片要**密铺无缝**（实心）⇒ 每格必须被图片**填满** ⇒ 图片须 `cover` 裁成格的形状（见 §11）。
若同时要求「图片完整(contain)」，二者**不可兼得**（见 §13）——先把取舍讲给客户。
碎片数量远少于参考图时（如 31 张 vs 参考 150 格），成品只能「粗颗粒」，需提前说明或复用素材。

### 5) 只改「落点」的轻量改法
已有动画（照片从中心飞散）时，**不必重建整段 `<p:timing>`**：
只需
- `set_position` 改每张的**静态 xfrm**（= 起点/尺寸），
- 正则按 `spid` 定位该形状的 `<p:animMotion path="M 0 0 L dx dy E" …>`，**只换 dx/dy**（终点=起点+位移）。

```python
i2n = {s['id']: s['name'] for s in d.shapes(SLIDE)}
n = 0
def fix(m):
    global n
    body = m.group(2); sid = int(re.search(r'spid="(\d+)"', body).group(1)); nm = i2n.get(sid)
    if nm not in DEST: return m.group(0)
    tx, ty = DEST[nm]
    n += 1
    return '<p:animMotion path="M 0 0 L %.5f %.5f E"%s>%s</p:animMotion>' % (
        (tx-SEED_CX)/FW, (ty-SEED_CY)/FH, m.group(1), body)
x, n = re.subn(r'<p:animMotion path="M 0 0 L [-\d.]+ [-\d.]+ E"([^>]*)>(.*?)</p:animMotion>', fix, x, flags=re.S)
```
配合 `verify()` + COM 实机开档，即可确认只动了落点、其余形状/转场完好。

---

## 16. 文本行距单位陷阱（`a:lnSpc` / `a:spcPct`）

`<a:spcPct val="…"/>` 的单位是 **1/1000 百分比**：

- **单倍行距 = `val="100000"`**；135% = `val="135000"`。
- 若把「倍数字面量」误乘 1000（`int(1.35*1000)=1350`）→ 实际只有 **1.35%** →
  **行高≈0，多段落全部叠在同一行**，渲染出来"糊成一团"（静态导出即可见，极易误判为字体问题）。

正确换算：`line_spacing=1.35` → `int(line_spacing*100000)` = `135000`。

排查一行：

```bash
unzip -p x.pptx ppt/slides/slide1.xml | grep -o 'spcPct val="[0-9]*"'
# 正常应是 100000 量级；出现 1350 / 1250 这类四五位数 = 踩坑
```

> 实锤（2026-09-21 国泰民安测试稿）：`add_textbox` 曾把行距写成 `*1000`，
> 三行卡片文案叠成一行；改 `*100000` 后恢复正常。

---

## 17. 文本框偏矮 → PowerPoint 会「默默缩字号」

`add_textbox` 默认写 `<a:normAutofit/>`（溢出自动缩放）。若**框高 < 文字实际所需高**，
PowerPoint 不报错、也不溢出，而是**按比例把字号悄悄调小**（例如 16pt→13pt、24pt→20pt），
设计好的字阶被破坏，且静态 XML 看不出来。

经验公式（含 `bodyPr` 上下内边距约 0.05in×2）：

```
框高 ≥ 预计文字高 + 0.10in
预计文字高 ≈ 行数 × 字号pt × 行距倍数 / 72
```

排查：`visual_audit.py` 的 `text-overflow` 条目会给出「需要 X in / 只有 Y in / 会缩到 Zpt」，
按它逐条加高文本框即可（**不要靠缩字号过关**）。

**中文换行要留余量**：带内边距的窄框里，中文大约 **7~8 个字就折行**（不是 10+）。
所以「一行的短句」建议控制在 **≤7 个汉字**；要两行就用显式 `\n` 做**平衡断行**
（如 `'文明绵延，\n源远流长'`），不要交给自动折行——否则会出现「…守望相 / 助」这类孤字。

> 实锤：10 页稿首轮 11 条 `text-overflow`（12pt 只给 0.18in、16pt 只给 0.46in 等），
> 逐条加高后清零，ERROR 0。

---

## 18. `spAutoFit` 与 `normAutofit` 不是一回事，但结论一样

| `bodyPr` 里的标签 | 语义 | 框矮了会怎样 |
|---|---|---|
| `<a:spAutoFit/>` | 形状随文字伸缩 | PowerPoint **撑高文本框**（不改字号）→ 版式被撑歪、压到邻元素 |
| `<a:normAutofit/>` | 文字随形状缩放 | PowerPoint **缩字号**（形状不动）→ 字阶被破坏 |
| `<a:noAutofit/>` | 都不动 | 文字溢出/被裁，`visual_audit` 直接报 **ERROR**（不是 WARN） |

- 自研脚本 / `add_textbox` 生成的框多是 `spAutoFit`，PPT 模板里导出的多是 `normAutofit`。
  `visual_audit` 的 `text-overflow` 提示统一按"会缩字号"措辞，**看结论即可，别纠结走哪条路**：
  框高不够就是问题。
- **只查"有没有设自动缩放"是不够的**：关掉 autofit 并不会让告警消失，反而把它从 WARN 升级成
  ERROR"未设自动缩放，会明显溢出/被裁"。**唯一正解永远是给足高度**（§17 的公式）。
-   常见的"差一点点"量级：12pt 单行需 **0.26in**（文字 0.20 + 上下内边距 0.06）；
  9pt 单行约 0.21in；`bodyPr` 各边内边距常用 27432 EMU = 0.03in。
  排版时按 0.28in（12pt）/ 0.28in（9pt 徽标）/ 0.42in（18pt 标题行）留格就基本不会踩坑。

---

## 19. 字符字距 `a:rPr/@spc` —— `add_textbox` 没有的参数怎么补

`add_textbox` 只暴露字号/颜色/粗细/行距，**没有"字距（letter-spacing）"参数**，但做拉丁标题、
眉标（eyebrow）、全大写小标签时又很需要。它其实是 `<a:rPr spc="N"/>` 属性：

- **单位 = 1/100 pt**：`spc="120"` = 字距 +1.2pt；`spc="60"` ≈ +0.6pt；负值收紧。
- 它挂在 **run 属性**（`<a:rPr>` / `<a:endParaRPr>`）上，不是段落属性，所以要对每个 run 打。
- 同名形状可能跨页复用（morph / 连续版式），所以**按 name 定位**注入最稳。

现成写法（在 `put_slide` 前对 slide XML 做一次正则改写）：

```python
import re
def LETTERSPACE(page, spec):          # spec: {shape_name: spc_int}
    x = d.slide(page)
    def fix(m):
        blk = m.group(0)
        nm = re.search(r'<p:cNvPr[^>]*name="([^"]*)"', blk)
        if not nm or nm.group(1) not in spec:
            return blk
        s = spec[nm.group(1)]
        return re.sub(r'(<a:rPr\b[^>]*?)(/?>)',
            lambda mm: '%s spc="%d"%s' % (mm.group(1), s, mm.group(2)), blk)
    d.put_slide(page, re.sub(r'<p:sp>.*?</p:sp>', fix, x, flags=re.S))
```

注意：
- 只改 `<p:sp>`，别碰 `<p:pic>`（图片没有 `a:rPr`，白跑还慢）。
- `add_textbox` 已给 `rPr` 写了 `lang`/`dirty` 等属性，正则要**追加** `spc` 而不是替换整段。
- 改完 `verify()` 不会报错（属性合法），但**必须实机渲染看**——字距是视觉项，几何审计查不出来。

> 实锤（2026-09-21 李晓博作品集）：封面「LI XIAOBO」、眉标「ABOUT ME / CAPABILITY」、
> 页脚等拉丁文本用 `spc=100~180` 拉开字距，观感明显更"杂志"。中文标题**不要加**（会散）。

---

## 20. 颜色值不能带 `#`（最隐蔽的"文件已损坏"）

`<a:srgbClr val="...">` 的 `val` 必须是 **6 位十六进制，不带 `#`**。
写成 `val="#FFFFFF"` 时，XML 本身**格式良好**（能通过 zip 校验、能通过 `verify()`），
但 PowerPoint 打开即报：**"文件或目录损坏且无法读取"（HRESULT 0x80070570 / ERROR_FILE_CORRUPT）**。

- 这是"静态检查全绿、实机却打不开"的典型：`verify()` 只查 id/rels/timing 等结构，
  不校验 DrawingML 枚举值合法性 → **必须靠 `com_probe.py` 实机开档才能暴露**。
- 高危入口是 `set_bg_color(idx, rgb)`：它把 `rgb` **原样插值**，不像 `add_shape/add_textbox`
  那样经过 `_rgb()`（后者会 `lstrip('#').upper()`）。所以传 `design_tokens.json` 里的
  色值（自带 `#`，如 `#FBFAF8`）会给整页写进非法背景 → 全篇拒开。
  已修：`set_bg_color` 现在也 `lstrip('#')`。
- 排查一行：

```bash
unzip -p x.pptx ppt/slides/slide2.xml | grep -o 'val="#[0-9A-Fa-f]\{6\}"'   # 有输出 = 踩坑
```

> 实锤（2026-09-21 李晓博作品集技能版）：`set_bg_color(P1, '#14161A')` 让 6 页全带
> `val="#..."` 背景，`verify()` 通过、`zip` 完好，但 `com_probe` 报 0x80070570。
> 去掉 `#` 后立刻开档+导出成功。**教训：颜色常量一律以 `lstrip('#')` 过一遍再进任何 `val`。**


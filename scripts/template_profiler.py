#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
template_profiler.py — 模板深度画像器（v3.0 新增）

定位
    template_indexer.py 只做"能不能用、有多少页、有没有动效"的粗筛；
    本脚本负责把模板拆成**可复用的设计资产**：配色体系、字体体系、网格与留白、
    圆角规格、动效统计、页面原型、推荐复用页与组件、技术风险，并落盘
    template_profile.json 作为"模板知识库"。

两种用法（同一份代码，同一个 schema）
    1) 批量建库（MODE A 选模板 / 跨模板检索用的底层数据）
       python template_profiler.py --root "A:/.../屎盆子镶金边PPT" -o template_profile.json
    2) 单件解剖（MODE B 改造已有 PPT 时的第一步：先读懂它）
       python template_profiler.py --one "客户原稿.pptx" --out-deck
       → 打印单页体检 + 写出 <name>.profile.json

重要边界（不编造能力）
    页面原型、行业/场景都是**基于结构启发式的推断**，会带上 confidence 字段。
    不要把 confidence=low 的结论当成事实写进交付文档；它只是"值得人去复核的线索"。
"""
import os, re, sys, json, zipfile, argparse, datetime, collections

# ---------------- 基础工具 ----------------

RES = 914400.0        # EMU / inch
PT = 12700.0          # EMU / pt


def part(z, name):
    try:
        return z.read(name).decode('utf-8', 'ignore')
    except KeyError:
        return ''


def parts(z, pat):
    return {n: part(z, n) for n in z.namelist() if re.match(pat, n)}


def emu_in(v):
    try:
        return round(int(v) / RES, 3)
    except Exception:
        return None


def num(v, d=0.0):
    try:
        return float(v)
    except Exception:
        return d


def slide_no(name):
    m = re.search(r'(\d+)', name.rsplit('/', 1)[-1])
    return int(m.group(1)) if m else 0


# ---------------- 形状解析 ----------------

SHAPE_RE = re.compile(
    r'<p:(sp|pic|graphicFrame|grpSp|pic|cxnSp)\b[\s\S]*?</p:\1>|<p:pic\b[^>]*/>'
)


def top_shapes(xml):
    """粗粒度提取形状块（含 grpSp 内部形状，分组信息不保留——画像够用）。"""
    out = []
    for tag in ('sp', 'pic', 'graphicFrame', 'cxnSp'):
        for blk in re.findall(r'<p:%s\b[\s\S]*?</p:%s>' % (tag, tag), xml):
            out.append((tag, blk))
    return out


def shape_geom(blk):
    """返回 (x,y,cx,cy) 英寸；没有 xfrm 返回 None。"""
    xf = re.search(r'<a:xfrm\b[^>]*>\s*<a:off\b[^>]*x="(-?\d+)"[^>]*y="(-?\d+)"'
                   r'[^>]*/>\s*<a:ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"', blk)
    if not xf:
        xf = re.search(r'<a:xfrm\b[^>]*\bbOffX="(-?\d+)"\s+bOffY="(-?\d+)"'
                       r'\s*extLst|bOffX="(-?\d+)"', blk)
    if not xf:
        return None
    g = xf.groups()
    if len(g) >= 4 and g[3] is not None:
        return (emu_in(g[0]), emu_in(g[1]), emu_in(g[2]), emu_in(g[3]))
    return None


def shape_name(blk):
    m = re.search(r'<p:cNvPr\b[^>]*\bname="([^"]*)"', blk)
    return m.group(1) if m else ''


def shape_text(blk):
    body = re.search(r'<p:txBody>[\s\S]*?</p:txBody>', blk)
    if not body:
        return ''
    return re.sub(r'<[^>]+>', '', body.group(0)).strip()


def max_font_pt(blk):
    szs = [int(s) for s in re.findall(r'sz="(\d+)"', blk)]
    return (max(szs) / 100.0) if szs else 0.0


def is_off_canvas(g, W, H, tol=0.05):
    if not g:
        return False
    x, y, cx, cy = g
    if None in (x, y, cx, cy):
        return False
    return (x + cx < tol) or (y + cy < tol) or (x > W - tol) or (y > H - tol)


# ---------------- 单页画像 ----------------

def profile_slide(xml, W, H):
    s = {
        'shapes': 0, 'text_shapes': 0, 'pics': 0, 'charts': 0, 'tables': 0,
        'groups': 0, 'custgeom': 0, 'scene3d': 0, 'roundrect': 0,
        'off_canvas': 0, 'chars': 0, 'max_font': 0.0, 'min_font': 999.0,
        'fills': [], 'strokes': 0, 'hidden': 0,
        'roundrect_default': 0,
        'ctn': 0, 'preset_entr': 0, 'preset_emph': 0, 'preset_exit': 0,
        'morph': False, 'trigger': False, 'transition': None, 'timing': False,
        'video': False, 'audio': False,
        'lefts': [], 'mids': [], 'tops': [], 'radii': [], 'radius_in': [],
        'sizes': [],
        'oncanvas_lefts': [], 'animated_off': 0,
        'text': '',
    }
    s['shapes'] = len(re.findall(r'<p:sp>', xml))
    s['pics'] = len(re.findall(r'<p:pic>', xml))
    s['groups'] = len(re.findall(r'<p:grpSp>', xml))
    s['charts'] = len(re.findall(r'<c:chart\b', xml)) + len(re.findall(r'chart\d+\.xml', xml))
    s['tables'] = len(re.findall(r'<a:tbl>', xml))
    s['custgeom'] = len(re.findall(r'<a:custGeom>', xml))
    s['scene3d'] = len(re.findall(r'<a:scene3d>', xml))
    s['hidden'] = len(re.findall(r'show="0"', xml))
    s['strokes'] = len(re.findall(r'<a:ln\b', xml))

    # 圆角：把 adj 与形状实际尺寸配对，直接算出圆角英寸数
    rr_adj = re.findall(r'<a:prstGeom\s+prst="roundRect"[\s\S]{0,240}?'
                        r'<a:gd\s+name="adj"\s+fmla="val\s+(\d+)"', xml)
    n_rr_total = len(re.findall(r'prst="roundRect"', xml))
    s['roundrect'] = n_rr_total
    s['roundrect_default'] = max(0, n_rr_total - len(rr_adj))
    for tag, blk in top_shapes(xml):
        if 'prst="roundRect"' not in blk:
            continue
        g = shape_geom(blk)
        if not g or None in g:
            continue
        _, _, cx, cy = g
        m = re.search(r'<a:gd\s+name="adj"\s+fmla="val\s+(\d+)"', blk)
        a = int(m.group(1)) if m else 16667      # OOXML 里 roundRect 缺省 adj 为 16.667%
        s['radii'].append(a)
        if cx and cy:
            s['radius_in'].append(round(a / 100000.0 * min(cx, cy), 4))
    s['fills'] = [c.upper() for c in
                  re.findall(r'<a:solidFill>\s*<a:srgbClr\s+val="([0-9A-Fa-f]{6})"', xml)]

    # 文本统计
    for blk in re.findall(r'<p:txBody>[\s\S]*?</p:txBody>', xml):
        t = re.sub(r'<[^>]+>', '', blk).strip()
        if t:
            s['text_shapes'] += 1
            s['chars'] += len(t)
            s['text'] += t + ' '
    szs = [int(x) / 100.0 for x in re.findall(r'sz="(\d+)"', xml)]
    if szs:
        s['max_font'] = max(szs)
        s['min_font'] = min(szs)
    if s['min_font'] == 999.0:
        s['min_font'] = 0.0

    # 几何
    for _tag, blk in top_shapes(xml):
        g = shape_geom(blk)
        if not g:
            continue
        x, y, cx, cy = g
        if None in (x, y, cx, cy):
            continue
        if cx and cy:
            s['sizes'].append([cx, cy])
        if cx and cx > 0.8:
            s['lefts'].append(round(x, 2))
            s['mids'].append(round(x + cx / 2.0, 2))
            s['tops'].append(round(y, 2))
            # 只有"完全落在画布内"的形状才用于推断版心/网格。
            # 飞入起始位、出血设计都会产生越界坐标，拿它们推网格会把版心算成负数。
            if (x >= -0.02 and x + cx <= W + 0.02
                    and y >= -0.02 and y + cy <= H + 0.02):
                s['oncanvas_lefts'].append(round(x, 2))
        if is_off_canvas(g, W, H):
            s['off_canvas'] += 1

    # 动效
    s['ctn'] = len(re.findall(r'<p:cTn\b', xml))
    for pc in re.findall(r'presetClass="(\w+)"', xml):
        if pc == 'entr':   s['preset_entr'] += 1
        elif pc == 'emph': s['preset_emph'] += 1
        elif pc == 'exit': s['preset_exit'] += 1
    s['morph'] = 'p159:morph' in xml
    s['trigger'] = 'nodeType="interactiveSeq"' in xml
    s['timing'] = '<p:timing>' in xml
    tr = re.search(r'<p:transition\b([^>]*)>', xml)
    if tr:
        attrs = tr.group(1)
        eff = re.search(r'<p:(\w+)\s*/>', xml[xml.find('<p:transition'):xml.find('<p:transition') + 400])
        s['transition'] = eff.group(1) if eff else ('morph' if 'morph' in attrs else 'unknown')
    s['video'] = bool(re.search(r'type="video"', xml))
    s['audio'] = bool(re.search(r'type="media"', xml))
    return s


# ---------------- 页面原型识别（启发式，带置信度） ----------------

def classify(s, idx, total, W, H):
    """返回 [(原型, confidence)]，可多标签。"""
    tags = []
    if s['morph']:
        tags.append(('morph过渡页', 'high'))
    if s['trigger']:
        tags.append(('触发器交互页', 'high'))
    if s['video'] or s['audio']:
        tags.append(('音视频页', 'high'))
    if s['charts']:
        tags.append(('图表数据页', 'high'))
    if s['tables']:
        tags.append(('表格页', 'high'))

    big = s['max_font'] >= 36
    few = s['text_shapes'] <= 3 and s['chars'] <= 80
    if idx == 1 and big:
        tags.append(('封面', 'high' if few else 'medium'))
    elif few and big and s['chars'] <= 40:
        tags.append(('章节分隔/金句页', 'medium'))
    if idx == total and s['chars'] <= 60:
        tags.append(('结尾页', 'medium'))

    # 时间轴 / 流程：>=3 个元素同一横行、x 递增且近似等距
    if len(s['mids']) >= 3 and len(s['tops']) >= 3:
        tows = collections.Counter(round(t, 1) for t in s['tops'])
        row, ct = tows.most_common(1)[0]
        if ct >= 3:
            xs = sorted(m for m, t in zip(s['mids'], s['tops']) if round(t, 1) == row)
            gaps = [round(b - a, 2) for a, b in zip(xs, xs[1:]) if b - a > 0.3]
            if len(gaps) >= 2:
                spread = max(gaps) - min(gaps)
                if spread <= 0.45:
                    tags.append(('时间轴/流程页', 'high' if len(gaps) >= 3 else 'medium'))

    # 人物 / 图集：>=3 张图且尺寸接近
    if s['pics'] >= 3:
        ar = [(round(cx / cy, 2) if cy else 0) for cx, cy in s['sizes']][:12]
        if ar and len(set(ar)) <= 3:
            tags.append(('人物/图集页', 'medium'))
        elif s['pics'] >= 4:
            tags.append(('多图排版页', 'medium'))

    # 卡片矩阵：>=6 个形状、尺寸高度一致
    if s['shapes'] >= 6 and s['sizes']:
        wh = collections.Counter((round(w, 1), round(h, 1)) for w, h in s['sizes'])
        if wh.most_common(1)[0][1] >= 3:
            tags.append(('卡片矩阵页', 'medium'))

    if not tags:
        tags.append(('正文信息页', 'high'))
    return tags


# ---------------- 配色聚类 ----------------

def palette(slides, theme_colors, top=10):
    c = collections.Counter()
    for s in slides:
        c.update(s['fills'])
    used = [(k, v) for k, v in c.most_common(top * 2)]
    # 过滤近黑近白（排版基色，不算品牌色）
    brand = [(k, v) for k, v in used
             if not (k in ('FFFFFF', '000000', 'F2F2F2', 'FAFAFA', '7F7F7F'))]
    return {
        'theme_scheme': theme_colors,
        'brand_used': [k for k, _ in brand[:top]],
        'ink_used': [k for k, _ in used if k in ('000000', 'FFFFFF')],
        'all_top': [{'hex': k, 'count': v} for k, v in used[:top]],
    }


# ---------------- 字体 ----------------

def fonts(slides_xml, z):
    c = collections.Counter()
    for x in slides_xml:
        c.update(re.findall(r'<a:(?:latin|ea|cs)\s+typeface="([^"+][^"]*)"', x))
    theme = ''
    for n in sorted(z.namelist()):
        if re.match(r'ppt/theme/theme1\.xml$', n):
            theme = part(z, n); break
    fs = re.search(r'<a:fontScheme[\s\S]*?</a:fontScheme>', theme)
    maj = minr = ''
    if fs:
        m = re.search(r'<a:majorFont>[\s\S]*?<a:latin typeface="([^"]*)"', fs.group(0))
        n2 = re.search(r'<a:minorFont>[\s\S]*?<a:latin typeface="([^"]*)"', fs.group(0))
        maj = m.group(1) if m else ''
        minr = n2.group(1) if n2 else ''
    return {
        'major': maj, 'minor': minr,
        'used': [{'name': k, 'count': v} for k, v in c.most_common(12)],
        'likely_cjk': any(re.search(r'[\u4e00-\u9fff]', k) or
                          k.lower() in ('microsoft yahei', '微软雅黑', 'simhei', 'simsun',
                                        'source han sans', '思源黑体', 'alibaba puht')
                          for k in c),
    }


# ---------------- 网格与留白 ----------------

def grid(slides, W, H):
    # 只用"落在画布内"的形状推断版心：Morph 的画布外停放位、出血元素都会污染结果
    lefts = [l for s in slides for l in s['oncanvas_lefts']]
    if not lefts or not W:
        return {'columns': None, 'margin_in': None, 'gutter_in': None, 'confidence': 'low'}
    margin = round(min(lefts), 2)
    body_l = [l for l in lefts if l > margin + 0.05]
    cols = len({round(l, 1) for l in body_l})
    return {
        'margin_in': margin,
        'margin_ratio': round(margin / W, 3),
        'distinct_left_edges': cols,
        'columns': 12 if W >= 12 else 6,
        'gutter_in': 0.25 if W >= 12 else 0.2,
        'confidence': 'medium' if cols >= 3 else 'low',
        'note': ('版心按"画布内元素的最小左边界"给出；distinct_left_edges 是实测线索，'
                 '与 12 栏建议不一致时以实测为准'),
    }


def radius_stats(slides):
    adjs = [a for s in slides for a in s['radii']]
    inches = [r for s in slides for r in s['radius_in']]
    dflt = sum(s['roundrect_default'] for s in slides)
    n_rr = sum(s['roundrect'] for s in slides)
    if not n_rr:
        return {'count': 0, 'usable': False, 'source': 'none',
                'note': '未使用圆角矩形'}
    out = {'count': n_rr, 'usable': True,
           'source': 'explicit' if adjs and not dflt else
                     ('default' if dflt and not adjs else 'mixed'),
           'default_adj_count': dflt}
    if adjs:
        c = collections.Counter(adjs)
        a = c.most_common(1)[0][0]
        out['typical_adj'] = a
        out['adj_pct'] = round(a / 100000.0 * 100, 2)
    if inches:
        ci = collections.Counter(inches)
        out['typical_radius_in'] = ci.most_common(1)[0][0]
        out['typical_radius_pt'] = round(out['typical_radius_in'] * 72, 1)
    out['note'] = ('实际圆角(英寸) = adj% × min(宽,高)。缺 adj 时 PowerPoint 按 16.667% 渲染，'
                   '复用组件时必须把 adj 显式写进 XML，否则换尺寸会变形')
    return out


def motion_stats(slides):
    tot = collections.Counter()
    for s in slides:
        tot['effects_entr'] += s['preset_entr']
        tot['effects_emph'] += s['preset_emph']
        tot['effects_exit'] += s['preset_exit']
        tot['ctn_nodes'] += s['ctn']
        tot['morph_pages'] += 1 if s['morph'] else 0
        tot['trigger_pages'] += 1 if s['trigger'] else 0
        tot['timing_pages'] += 1 if s['timing'] else 0
    trans = collections.Counter(s['transition'] for s in slides if s['transition'])
    tot['transition_top'] = trans.most_common(4)
    tot['animated_pages'] = sum(1 for s in slides
                                if s['ctn'] or s['morph'] or s['trigger'])
    return dict(tot)


# ---------------- 复用推荐 ----------------

def recommend(slides, tags, W):
    """挑出最值得复用的页与组件。返回 (pages, components)。"""
    pages = []
    want = {
        '封面': ('封面版式', 90), '章节分隔/金句页': ('章节页/金句页', 70),
        '时间轴/流程页': ('时间轴/流程组件', 80), '卡片矩阵页': ('卡片矩阵组件', 75),
        '人物/图集页': ('人物/图集组件', 65), 'morph过渡页': ('Morph 过渡范式', 85),
        '触发器交互页': ('触发器交互范式', 85), '图表数据页': ('图表版式', 70),
        '音视频页': ('音视频嵌入范式', 60), '结尾页': ('结尾页版式', 55),
    }
    for i, s in enumerate(slides, 1):
        for t, conf in tags[i - 1]:
            if t in want:
                label, base = want[t]
                score = base + (10 if conf == 'high' else 0)
                if s['off_canvas'] == 0:
                    score += 5
                if t in ('Morph 过渡页', 'morph过渡页') and s['off_canvas']:
                    score -= 20
                pages.append(dict(page=i, archetype=t, component=label,
                                  score=min(score, 100), confidence=conf,
                                  shapes=s['shapes'], pics=s['pics'],
                                  off_canvas=s['off_canvas']))
    pages.sort(key=lambda p: -p['score'])

    comp = {}
    for p in pages:
        c = comp.setdefault(p['component'], {'best_page': p['page'], 'score': p['score'],
                                             'appears_on': 0})
        c['appears_on'] += 1
        if p['score'] > c['score']:
            c.update(best_page=p['page'], score=p['score'])
    return pages[:24], comp


# ---------------- 行业 / 场景推断 ----------------

INDUSTRY_KW = {
    '互联网/科技': ['科技', '互联网', '数字', '智能', 'AI', '云', '数据', '产品', '运营', '增长'],
    '金融/投资': ['金融', '投资', '银行', '基金', '证券', '保险', '财报', '融资', 'IPO'],
    '医疗/生物': ['医疗', '医药', '生物', '健康', '医院', '临床', '基因'],
    '教育/培训': ['教育', '培训', '课程', '学校', '大学', '教学', '学习', '学院'],
    '政务/央国企': ['政务', '政府', '党建', '国企', '央企', '规划', '战略', '报告', '总结'],
    '地产/建筑': ['地产', '建筑', '设计', '景观', '规划', '工程', '施工'],
    '消费/零售': ['消费', '零售', '品牌', '营销', '电商', '快消', '美妆', '食品'],
    '汽车/制造': ['汽车', '新能源', '制造', '工业', '产线', '智造'],
    '文化/传媒': ['文化', '传媒', '影视', '文旅', '艺术', '创意'],
}
SCENE_KW = {
    '品牌发布会': ['发布会', '品牌', '新品', '上市'],
    '企业介绍': ['公司', '简介', '介绍', '关于我们', '企业'],
    '项目汇报': ['项目', '汇报', '进展', '里程碑', '复盘'],
    '年度总结': ['年度', '总结', '年报', '年终'],
    '商业计划书': ['商业', '计划书', 'BP', '商业模式', '路演'],
    '产品方案': ['产品', '方案', '功能', '版本', '需求'],
    '学术/答辩': ['答辩', '论文', '研究', '课题', '学术'],
    '培训课件': ['培训', '课件', '教学', '课程'],
    '工作规划': ['规划', '计划', '目标', 'OKR', '战略'],
}


def guess_taxonomy(name, slide_text, archetypes):
    blob = (name + ' ' + slide_text[:1200]).lower()
    ind = [(k, sum(1 for w in v if w.lower() in blob)) for k, v in INDUSTRY_KW.items()]
    scn = [(k, sum(1 for w in v if w.lower() in blob)) for k, v in SCENE_KW.items()]
    ind.sort(key=lambda t: -t[1])
    scn.sort(key=lambda t: -t[1])
    top_i = ind[0] if ind and ind[0][1] else ('未定', 0)
    top_s = scn[0] if scn and scn[0][1] else ('未定', 0)
    conf = 'high' if (top_i[1] >= 2 and top_s[1] >= 2) else \
           'medium' if (top_i[1] or top_s[1]) else 'low'
    return {
        'industry': top_i[0], 'industry_hits': top_i[1],
        'scene': top_s[0], 'scene_hits': top_s[1],
        'confidence': conf,
        'evidence': {'industry_candidates': ind[:3], 'scene_candidates': scn[:3]},
    }


# ---------------- 技术风险 ----------------

def risks(z, meta, slides, palette_):
    r = []
    names = z.namelist()
    media = [n for n in names
             if n.startswith('ppt/media/') and not n.endswith('/')]
    rels = '\n'.join(part(z, n) for n in names if n.endswith('.rels'))

    # 字体不可嵌入 / 非系统字体
    used = [f['name'] for f in meta['fonts']['used']]
    rare = [f for f in used if f and f not in (
        'Arial', 'Calibri', 'Times New Roman', 'Microsoft YaHei', '微软雅黑',
        '宋体', '黑体', '等线', 'Aptos', 'Segoe UI', '+mn-lt', '+mj-lt')]
    if rare:
        r.append(dict(level='MEDIUM', code='font-availability',
                      detail='使用了非通用字体 %s —— 目标机器缺失会静默回退并改版式'
                             % '、'.join(rare[:6]),
                      action='交付前确认字体授权与是否随包嵌入；不要默认嵌入任意商业字体'))

    # 音视频
    vids = [n for n in media if os.path.splitext(n)[1].lower() in ('.mp4', '.mov', '.wmv', '.avi')]
    if vids:
        r.append(dict(level='MEDIUM', code='media-codec',
                      detail='含 %d 个视频文件：编码/PowerPoint 版本可能导致无法播放'
                             % len(vids),
                      action='确认 H.264/AAC 封装；必要时用"链接到文件"或转码；实测播放'))
    if any('type="media"' in part(z, n) for n in names if n.endswith('.rels')):
        r.append(dict(level='LOW', code='audio-autoplay',
                      detail='存在音频关系；自动播放/跨页播放需在"动画窗格"里逐条确认',
                      action='实测' ))

    # 孤儿媒体
    used_media = set(re.findall(r'media/([^"]+)"', rels))
    orphan = [os.path.basename(n) for n in media if os.path.basename(n) not in used_media]
    if orphan:
        r.append(dict(level='LOW', code='orphan-media',
                      detail='%d 个媒体文件未被引用，白占体积' % len(orphan),
                      action='可清理（改造模式默认保留，避免误删）'))

    # 越界元素（区分"Morph 画布外停放"与真跑版）
    off = sum(s['off_canvas'] for s in slides)
    morph_parked = sum(s['off_canvas'] for s in slides if s['morph'])
    if off:
        real = max(0, off - morph_parked)
        lvl = 'MEDIUM' if real else 'LOW'
        r.append(dict(level=lvl, code='off-canvas',
                      detail=('累计 %d 个元素越出画布，其中约 %d 个位于 Morph 页——'
                              '这是"画布外停放 + 平滑滑入"的正常手法，不是跑版；'
                              '剩余约 %d 个需要逐页确认是出血设计还是真跑版'
                              % (off, morph_parked, real)),
                      action='Morph 停放位保留；其余用视觉 QA 逐页复核'))

    # 隐藏页 / 隐藏对象
    hidden_sl = sum(1 for s in slides if s['hidden'])
    if hidden_sl:
        r.append(dict(level='LOW', code='hidden-slides',
                      detail='%d 页被设为隐藏（放映不会出现）' % hidden_sl,
                      action='确认是交付意图，否则取消隐藏'))

    # 体积
    if meta['size_mb'] > 60:
        r.append(dict(level='LOW', code='size',
                      detail='%.1f MB，体积偏大' % meta['size_mb'],
                      action='压缩图片/清理孤儿媒体；注意不要压糊关键视觉'))

    # 圆角几何
    if slides and max((s['roundrect'] for s in slides), default=0) > 0:
        r.append(dict(level='LOW', code='roundrect-adj',
                      detail='使用圆角矩形；不同模板 adj 值不统一会导致观感不齐',
                      action='复用组件时统一圆角规格（见 design_system.round_radius_pt）'))
    return r


# ---------------- 主解剖函数 ----------------

def profile(path, want_pages=False):
    """返回单个模板的完整画像 dict。"""
    rec = {'file': os.path.basename(path), 'path': os.path.abspath(path),
           'generated': datetime.datetime.now().isoformat(timespec='seconds')}
    try:
        z = zipfile.ZipFile(path)
    except Exception as e:
        rec['error'] = 'zip: %s' % e
        return rec

    with z:
        rec['size_mb'] = round(os.path.getsize(path) / 1048576.0, 2)
        pres = part(z, 'ppt/presentation.xml')
        sz = re.search(r'<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"', pres)
        W = emu_in(sz.group(1)) if sz else 13.333
        H = emu_in(sz.group(2)) if sz else 7.5

        slide_names = sorted(
            [n for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', n)],
            key=slide_no)
        slides_xml = [part(z, n) for n in slide_names]
        slides = [profile_slide(x, W, H) for x in slides_xml]

        # 主题配色
        theme_colors = []
        for n in sorted(z.namelist()):
            if re.match(r'ppt/theme/theme\d+\.xml$', n):
                cs = re.search(r'<a:clrScheme[\s\S]*?</a:clrScheme>', part(z, n))
                if cs:
                    theme_colors = [c.upper() for c in
                                    re.findall(r'<a:srgbClr\s+val="([0-9A-Fa-f]{6})"', cs.group(0))][:14]
                break

        meta = {
            'size_mb': rec['size_mb'],
            'fonts': fonts(slides_xml, z),
            'slide_size': {'w_in': W, 'h_in': H, 'ratio': round(W / H, 3) if H else None},
        }
        tags = [classify(s, i + 1, len(slides), W, H) for i, s in enumerate(slides)]
        pal = palette(slides, theme_colors)
        grd = grid(slides, W, H)
        rad = radius_stats(slides)
        mot = motion_stats(slides)
        pages, comp = recommend(slides, tags, W)
        all_text = ' '.join(s['text'] for s in slides)
        tax = guess_taxonomy(rec['file'], all_text, tags)

        rec.update({
            'slides': len(slides),
            'slide_size': meta['slide_size'],
            'media_count': sum(1 for n in z.namelist()
                               if n.startswith('ppt/media/') and not n.endswith('/')),
            'theme_colors': theme_colors,
            'taxonomy': tax,
            'palette': pal,
            'fonts': meta['fonts'],
            'grid': grd,
            'round_radius': rad,
            'motion': mot,
            'archetypes': [{'page': i + 1, 'tags': [t for t, _ in tags[i]]}
                           for i in range(len(slides))],
            'recommended_pages': pages,
            'recommended_components': comp,
            'risks': risks(z, meta, slides, pal),
        })

        if want_pages:
            rec['page_detail'] = []
            for i, s in enumerate(slides):
                rec['page_detail'].append({
                    'page': i + 1,
                    'tags': [f'{t}({c})' for t, c in tags[i]],
                    'shapes': s['shapes'], 'text_shapes': s['text_shapes'],
                    'chars': s['chars'], 'pics': s['pics'],
                    'max_font_pt': round(s['max_font'], 1), 'min_font_pt': round(s['min_font'], 1),
                    'off_canvas': s['off_canvas'],
                    'morph': s['morph'], 'trigger': s['trigger'],
                    'transition': s['transition'],
                    'effects': {'entr': s['preset_entr'], 'emph': s['preset_emph'],
                                'exit': s['preset_exit']},
                    'video': s['video'], 'audio': s['audio'],
                    'preview': s['text'][:60].replace('\n', ' '),
                })
    return rec


# ---------------- 批量建库 ----------------

def build_library(root, verbose=False, out='template_profile.json'):
    idx_path = None
    files = []
    for dirpath, _d, fs in os.walk(root):
        for f in fs:
            if f.lower().endswith('.pptx') and not f.startswith('~$'):
                files.append(os.path.join(dirpath, f))
    files.sort()

    templates, fails = {}, []
    for i, p in enumerate(files, 1):
        r = profile(p)
        if r.get('error'):
            fails.append(r)
            if verbose:
                print('[%3d/%3d] ERR %s -> %s' % (i, len(files), r['file'], r['error']))
            continue
        templates[r['file']] = r
        if verbose:
            t = r['taxonomy']
            print('[%3d/%3d] %-40s %2d页 %-10s %-10s morph=%-2d trig=%-2d risk=%d'
                  % (i, len(files), r['file'][:40], r['slides'],
                     t['industry'], t['scene'], r['motion'].get('morph_pages', 0),
                     r['motion'].get('trigger_pages', 0), len(r['risks'])))

    # 库级统计
    allm = collections.Counter()
    ind = collections.Counter()
    scn = collections.Counter()
    cols = collections.Counter()
    fonts_c = collections.Counter()
    for r in templates.values():
        allm.update({k: v for k, v in r['motion'].items() if isinstance(v, int)})
        ind[r['taxonomy']['industry']] += 1
        scn[r['taxonomy']['scene']] += 1
        for c in r['palette']['brand_used'][:6]:
            cols[c] += 1
        for f in r['fonts']['used'][:4]:
            fonts_c[f['name']] += 1

    lib = {
        'generated': datetime.datetime.now().isoformat(timespec='seconds'),
        'root': os.path.abspath(root),
        'template_count': len(templates),
        'total_pages': sum(r['slides'] for r in templates.values()),
        'morph_pages': allm.get('morph_pages', 0),
        'trigger_pages': allm.get('trigger_pages', 0),
        'timing_pages': allm.get('timing_pages', 0),
        'industry_hist': ind.most_common(),
        'scene_hist': scn.most_common(),
        'color_hist': cols.most_common(20),
        'font_hist': fonts_c.most_common(20),
        'failed': [{'file': f['file'], 'error': f['error']} for f in fails],
    }

    out_obj = {'library': lib, 'templates': templates}
    json.dump(out_obj, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    return out_obj, out


def main():
    ap = argparse.ArgumentParser(description='模板深度画像器（v3.0）')
    ap.add_argument('--root', help='模板库根目录（批量建库）')
    ap.add_argument('--one', help='单件解剖一个 pptx（MODE B 第一步）')
    ap.add_argument('-o', '--out', default='template_profile.json')
    ap.add_argument('--out-deck', help='单件模式：把画像写到指定 json')
    ap.add_argument('-v', '--verbose', action='store_true')
    a = ap.parse_args()

    if a.one:
        r = profile(a.one, want_pages=True)
        dst = a.out_deck or (os.path.splitext(a.one)[0] + '.profile.json')
        json.dump(r, open(dst, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        if r.get('error'):
            print('解剖失败: %s' % r['error']); sys.exit(1)
        print('=' * 74)
        print('%s  |  %d 页  |  %.1f MB  |  %s' % (r['file'], r['slides'],
                                                 r['size_mb'], r['slide_size']))
        print('行业/场景: %s / %s (%s置信)' % (r['taxonomy']['industry'],
                                              r['taxonomy']['scene'],
                                              r['taxonomy']['confidence']))
        print('品牌色: %s' % ' '.join('#' + c for c in r['palette']['brand_used'][:8]))
        print('字体: %s' % '、'.join(f['name'] for f in r['fonts']['used'][:6]))
        print('网格: 版心 %.2fin ｜ 实测左边距种类 %s ｜ %s'
              % (r['grid']['margin_in'] or 0, r['grid']['distinct_left_edges'],
                 r['grid']['confidence']))
        rr = r['round_radius']
        if rr.get('usable'):
            _t = rr.get('typical_radius_pt')
            print('圆角: %d 个圆角矩形 ｜ 典型半径 %s ｜ adj=%s%s'
                  % (rr['count'], ('%.1fpt' % _t) if _t else 'n/a',
                     rr.get('typical_adj') or '缺省',
                     (' (%.1f%%)' % rr['adj_pct']) if rr.get('adj_pct') else ''))
        else:
            print('圆角: 未使用圆角矩形')
        m = r['motion']
        print('动效: Morph %d 页 ｜ 触发器 %d 页 ｜ 有时序 %d 页 ｜ 入场 %d/强调 %d/退出 %d'
              % (m.get('morph_pages', 0), m.get('trigger_pages', 0), m.get('timing_pages', 0),
                 m.get('effects_entr', 0), m.get('effects_emph', 0), m.get('effects_exit', 0)))
        print('页面原型 Top: %s' % collections.Counter(
            t for p in r['archetypes'] for t in p['tags']).most_common(6))
        print('推荐复用页: %s' % ', '.join('P%d %s(%d)'
              % (p['page'], p['component'], p['score']) for p in r['recommended_pages'][:6]))
        print('技术风险 %d 条:' % len(r['risks']))
        for k in r['risks']:
            print('    [%s] %-20s %s' % (k['level'], k['code'], k['detail'][:70]))
        print('=' * 74)
        print('画像已写入 %s' % dst)
        return

    if not a.root:
        print('请给 --root 或 --one'); sys.exit(2)
    obj, path = build_library(a.root, a.verbose, a.out)
    lib = obj['library']
    print('\n知识库建立完成 → %s' % path)
    print('模板 %d 个 ｜ 总页数 %d ｜ Morph 页 %d ｜ 触发器页 %d'
          % (lib['template_count'], lib['total_pages'],
             lib['morph_pages'], lib['trigger_pages']))
    print('行业分布 Top: %s' % lib['industry_hist'][:5])
    print('场景分布 Top: %s' % lib['scene_hist'][:5])
    print('高频品牌色 Top: %s' % lib['color_hist'][:8])
    if lib['failed']:
        print('失败 %d 个: %s' % (len(lib['failed']), lib['failed'][:5]))


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    main()

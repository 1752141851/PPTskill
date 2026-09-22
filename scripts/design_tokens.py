#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
design_tokens.py — 设计系统（Design Tokens）抽取 / 生成 / 校验（v3.0 新增）

为什么需要它
    模板库解决"版式长什么样"，但配色/字号/间距/圆角这些**基础变量**如果每页各写各的，
    30 页下去必然花。Design Tokens 就是把"设计系统"固化成一份 JSON：
    颜色、字阶、间距阶、网格、圆角、线宽、图标规格、表格图表规格、动效规格。
    所有生成代码只读 tokens，不写魔法数字——改一处，整本一致。

三种来源
    python design_tokens.py --from-pptx "客户原稿.pptx" -o design_tokens.json   # 反向抽取
    python design_tokens.py --from-brief brief.json -o design_tokens.json       # 正向生成
    python design_tokens.py --preset 科技蓝 --from-brief brief.json -o ...      # 指定预设色板

能力边界（诚实标注）
    SUPPORTED  : 配色/字阶/间距/网格/圆角/线宽/表格/图表/动效规格的抽取与生成、对比度校验
    EXPERIMENTAL: 字体族识别（只识"用了哪个字"，不判断授权；授权必须人工确认）
    MANUAL     : 字体嵌入许可、品牌 VI 合规、印刷色彩（CMYK）——本脚本不做
"""
import os, re, sys, json, zipfile, argparse, datetime, collections, colorsys

RES, PT = 914400.0, 12700.0

# ============================================================
#  一、预设设计系统（MODE A 从零开始时用）
# ============================================================

PRESETS = {
    # Adapted palette roles from icgma/slide-skill (MIT); see references/16 and
    # references/licenses/slide-skill-MIT.txt. Native rendering is local code.
    '融合深蓝': {
        'colors': {'primary': '#F1F5F9', 'primary_deep': '#1E293B', 'accent': '#3B82F6',
                   'ink': '#F1F5F9', 'sub': '#CAD5E5', 'paper': '#0F172A',
                   'surface': '#1E293B', 'line': '#344354'},
        'fonts': {'cjk': '微软雅黑', 'latin': 'Microsoft YaHei'},
        'type_scale': {'hero': 58, 'h1': 32, 'h2': 28, 'h3': 26, 'body': 24, 'body_sm': 22},
        'mood': '清楚、克制、技术汇报',
    },
    '融合暖白': {
        'colors': {'primary': '#1C1917', 'primary_deep': '#9A3412', 'accent': '#EA580C',
                   'ink': '#1C1917', 'sub': '#57534E', 'paper': '#FDF6EE',
                   'surface': '#FFFBF5', 'line': '#DBCFC1'},
        'fonts': {'cjk': '微软雅黑', 'latin': 'Microsoft YaHei'},
        'type_scale': {'hero': 58, 'h1': 32, 'h2': 28, 'h3': 26, 'body': 24, 'body_sm': 22},
        'mood': '温暖、清爽、人文活动',
    },
    '科技蓝': {
        'colors': {'primary': '#2E6BE6', 'primary_deep': '#14315C', 'accent': '#00C2A8',
                   'ink': '#0B1B33', 'sub': '#3A5680', 'paper': '#FFFFFF',
                   'surface': '#F5F7FB', 'line': '#E3E8F0'},
        'fonts': {'cjk': '微软雅黑', 'latin': 'Segoe UI'},
        'mood': '理性、前沿、可信',
    },
    '沉稳藏青': {
        'colors': {'primary': '#1F3864', 'primary_deep': '#132340', 'accent': '#C9A227',
                   'ink': '#1A1A1A', 'sub': '#4A5568', 'paper': '#FFFFFF',
                   'surface': '#F2F4F8', 'line': '#DFE3EB'},
        'fonts': {'cjk': '微软雅黑', 'latin': 'Georgia'},
        'mood': '稳健、权威、长期主义',
    },
    '政务红': {
        'colors': {'primary': '#B01F24', 'primary_deep': '#7A1317', 'accent': '#C9A227',
                   'ink': '#1A1A1A', 'sub': '#555555', 'paper': '#FFFFFF',
                   'surface': '#F7F3EF', 'line': '#E6DED6'},
        'fonts': {'cjk': '微软雅黑', 'latin': 'Times New Roman'},
        'mood': '庄重、正式、仪式感',
    },
    '墨绿高级': {
        'colors': {'primary': '#1F4E3D', 'primary_deep': '#0F2B21', 'accent': '#C2A878',
                   'ink': '#121A16', 'sub': '#4B5A52', 'paper': '#FCFBF7',
                   'surface': '#EFF2EE', 'line': '#DCE3DC'},
        'fonts': {'cjk': '思源宋体 CN', 'latin': 'Garamond'},
        'mood': '克制、质感、有文化底子',
    },
    '暗黑发布会': {
        'colors': {'primary': '#FFFFFF', 'primary_deep': '#111318', 'accent': '#4D7CFE',
                   'ink': '#FFFFFF', 'sub': '#9AA4B2', 'paper': '#0B0D12',
                   'surface': '#161A22', 'line': '#262C38'},
        'fonts': {'cjk': '思源黑体 CN Heavy', 'latin': 'Inter'},
        'mood': '冲击、聚焦、舞台感',
    },
    '莫兰迪灰': {
        'colors': {'primary': '#7D8C99', 'primary_deep': '#4A5560', 'accent': '#C2A9A0',
                   'ink': '#2E3338', 'sub': '#69737C', 'paper': '#FBFAF8',
                   'surface': '#F1EFEC', 'line': '#DFDCD7'},
        'fonts': {'cjk': '思源黑体 CN', 'latin': 'Helvetica Neue'},
        'mood': '柔和、高级、女性向',
    },
    '金融金': {
        'colors': {'primary': '#0E2A47', 'primary_deep': '#071829', 'accent': '#C9A227',
                   'ink': '#14202E', 'sub': '#5A6B7C', 'paper': '#FFFFFF',
                   'surface': '#F4F6F9', 'line': '#E0E5EC'},
        'fonts': {'cjk': '微软雅黑', 'latin': 'Optima'},
        'mood': '专业、克制、可信赖',
    },
    '教育橙': {
        'colors': {'primary': '#E86A2B', 'primary_deep': '#B34C16', 'accent': '#2E6BE6',
                   'ink': '#22252A', 'sub': '#5C636E', 'paper': '#FFFFFF',
                   'surface': '#FFF6F0', 'line': '#F0E2D8'},
        'fonts': {'cjk': '微软雅黑', 'latin': 'Nunito'},
        'mood': '亲和、有活力、易懂',
    },
}

# 字阶（pt）。hero 只在封面/金句页用，一年用不到三次的东西不该进正文体系。
DEFAULT_TYPE_SCALE = {
    'hero': 54, 'display': 40, 'h1': 32, 'h2': 24, 'h3': 20,
    'body': 16, 'body_sm': 14, 'caption': 12, 'data': 44, 'label': 13,
}
DEFAULT_SPACING = [4, 8, 12, 16, 24, 32, 48, 64, 96]


# ============================================================
#  二、色彩工具
# ============================================================

def hex_to_rgb(h):
    h = h.lstrip('#')
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def _luminance(hexc):
    h = hexc.lstrip('#')
    r, g, b = (int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))

    def f(c):
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def contrast_ratio(a, b):
    """WCAG 对比度。4.5+ 正文合格，3.0+ 大字合格，1.0 即同色。"""
    la, lb = _luminance(a), _luminance(b)
    hi, lo = max(la, lb), min(la, lb)
    return round((hi + 0.05) / (lo + 0.05), 2)


def hex_to_hsl(hexc):
    h = hexc.lstrip('#')
    r, g, b = (int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
    hh, ll, ss = colorsys.rgb_to_hls(r, g, b)
    return round(hh * 360, 1), round(ss * 100, 1), round(ll * 100, 1)


def color_distance(a, b):
    """粗略感知距离（加权 RGB）。<60 视为同一色系。"""
    ha, hb = a.lstrip('#'), b.lstrip('#')
    ra, ga, ba = (int(ha[i:i + 2], 16) for i in (0, 2, 4))
    rb, gb, bb = (int(hb[i:i + 2], 16) for i in (0, 2, 4))
    rm = (ra + rb) / 2.0
    dr, dg, db = ra - rb, ga - gb, ba - bb
    return round(((2 + rm / 256) * dr * dr + 4 * dg * dg +
                  (2 + (255 - rm) / 256) * db * db) ** 0.5, 1)


def is_neutral(hexc):
    r, g, b = (int(hexc.lstrip('#')[i:i + 2], 16) for i in (0, 2, 4))
    return (max(r, g, b) - min(r, g, b)) <= 18


def mix(a, b, t):
    """线性混色，t=0 返回 a。用于派生 surface / line。"""
    ha, hb = a.lstrip('#'), b.lstrip('#')
    out = []
    for i in (0, 2, 4):
        va, vb = int(ha[i:i + 2], 16), int(hb[i:i + 2], 16)
        out.append(int(round(va + (vb - va) * t)))
    return '#%02X%02X%02X' % tuple(out)


# ============================================================
#  三、从已有 PPT 反向抽取
# ============================================================

def _part(z, name):
    try:
        return z.read(name).decode('utf-8', 'ignore')
    except KeyError:
        return ''


def _emu_in(v):
    try:
        return round(int(v) / RES, 3)
    except Exception:
        return None


def extract(path):
    """从一份已有 PPTX 反推设计系统。用于 MODE B 改造——先读懂原稿的设计语言。"""
    toks = {
        'meta': {'source': os.path.abspath(path), 'mode': 'extracted',
                 'generated': datetime.datetime.now().isoformat(timespec='seconds')},
        'colors': {}, 'typography': {}, 'spacing': {}, 'grid': {}, 'shapes': {},
        'tables': {}, 'charts': {}, 'icons': {}, 'images': {}, 'motion': {},
        'confidence': {}, 'notes': [],
    }
    z = zipfile.ZipFile(path)
    with z:
        names = z.namelist()
        pres = _part(z, 'ppt/presentation.xml')
        sz = re.search(r'<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"', pres)
        W = _emu_in(sz.group(1)) if sz else 13.333
        H = _emu_in(sz.group(2)) if sz else 7.5

        slides = [_part(z, n) for n in
                  sorted([n for n in names if re.match(r'ppt/slides/slide\d+\.xml$', n)],
                         key=lambda s: int(re.search(r'(\d+)', s.split('/')[-1]).group(1)))]
        blob = '\n'.join(slides)

        # ---- 主题色 ----
        theme = ''
        for n in sorted(names):
            if re.match(r'ppt/theme/theme1\.xml$', n):
                theme = _part(z, n); break
        scheme = []
        cs = re.search(r'<a:clrScheme[\s\S]*?</a:clrScheme>', theme)
        if cs:
            scheme = [c.upper() for c in
                      re.findall(r'<a:srgbClr\s+val="([0-9A-Fa-f]{6})"', cs.group(0))]

        # ---- 用色频次 ----
        fills = [c.upper() for c in
                 re.findall(r'<a:solidFill>\s*<a:srgbClr\s+val="([0-9A-Fa-f]{6})"', blob)]
        cnt = collections.Counter(fills)
        chromatic = [(c, n) for c, n in cnt.most_common(60) if not is_neutral(c)]
        neutrals = [(c, n) for c, n in cnt.most_common(60) if is_neutral(c)]

        paper = 'FFFFFF'
        for c, _ in neutrals:
            if _luminance(c) > 0.85:
                paper = '#' + c; break
        ink = '#000000'
        for c, _ in neutrals:
            if _luminance(c) < 0.18:
                ink = '#' + c; break

        primary = ('#' + chromatic[0][0]) if chromatic else (('#' + scheme[1]) if len(scheme) > 1 else '#2E6BE6')
        accent = None
        for c, n in chromatic[1:]:
            if color_distance(c, primary.lstrip('#')) > 90:
                accent = '#' + c; break
        if accent is None:
            accent = ('#' + scheme[5]) if len(scheme) > 5 else mix(primary, '#FFFFFF', 0.2)

        toks['colors'] = {
            'primary': primary,
            'primary_deep': mix(primary, '#000000', 0.42),
            'accent': accent,
            'ink': ink,
            'sub': mix(ink, paper, 0.52),
            'paper': paper,
            'surface': mix(paper, primary, 0.05),
            'line': mix(paper, ink, 0.12),
            'theme_scheme': scheme,
            'usage_hist': [{'hex': '#' + c, 'count': n} for c, n in cnt.most_common(16)],
            'semantic': {'up': '#D9342B', 'down': '#0F9D58', 'warn': accent},  # 中式涨红跌绿
        }
        toks['confidence']['colors'] = 'high' if len(chromatic) >= 2 else 'low'

        # ---- 字阶 ----
        sizes = collections.Counter(int(s) / 100.0 for s in re.findall(r'sz="(\d+)"', blob))
        if sizes:
            ranked = [s for s, _ in sizes.most_common()]
            body = next((s for s in ranked if 12 <= s <= 18), 16.0)
            scale = dict(DEFAULT_TYPE_SCALE)
            big = sorted([s for s in ranked if s >= 20], reverse=True)
            for key, fallback in (('hero', 54), ('display', 40), ('h1', 32), ('h2', 24), ('h3', 20)):
                scale[key] = big.pop(0) if big else fallback
            scale['body'] = body
            small = sorted([s for s in ranked if s < body])
            scale['caption'] = small[0] if small else max(10.0, body - 4)
            scale['body_sm'] = max(scale['caption'], body - 2)
            scale['data'] = max([s for s in ranked if s >= 24] or [44])
            toks['typography'] = {
                'scale_pt': scale,
                'size_hist': [{'pt': s, 'count': n} for s, n in sizes.most_common(12)],
                'line_spacing': 1.25,
                'latin_family': '', 'cjk_family': '',
            }
            fams = collections.Counter(re.findall(r'<a:(?:latin|ea|cs)\s+typeface="([^"+][^"]*)"', blob))
            top = [f for f, _ in fams.most_common(6)]
            cjk = [f for f in top if re.search(r'[\u4e00-\u9fff]', f) or
                   f.lower() in ('microsoft yahei', '微软雅黑', 'simhei', 'simsun',
                                 'source han sans', '思源黑体', '等线', '黑体')]
            lat = [f for f in top if f not in cjk]
            toks['typography']['cjk_family'] = cjk[0] if cjk else (lat[0] if lat else '微软雅黑')
            toks['typography']['latin_family'] = lat[0] if lat else 'Segoe UI'
            toks['typography']['families_used'] = top
            toks['confidence']['typography'] = 'high' if len(cjk) else 'medium'
        else:
            toks['typography'] = {'scale_pt': dict(DEFAULT_TYPE_SCALE)}
            toks['confidence']['typography'] = 'low'
            toks['notes'].append('原稿未显式设置字号，字阶为默认建议值，需人工确认')

        # ---- 网格与留白 ----
        lefts = []
        for s in slides:
            for blk in re.findall(r'<p:sp>[\s\S]*?</p:sp>', s):
                xf = re.search(r'<a:off\b[^>]*x="(-?\d+)"[^>]*y="(-?\d+)"[^>]*/>'
                               r'\s*<a:ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"', blk)
                if not xf:
                    continue
                x, y, cx, cy = (int(g) for g in xf.groups())
                if cx > int(0.8 * RES) and 0 <= x and x + cx <= W * RES:
                    lefts.append(round(x / RES, 2))
        margin = round(min(lefts), 2) if lefts else 1.0
        cols = len({round(l, 1) for l in lefts}) if lefts else 0
        toks['grid'] = {'canvas_in': [W, H], 'ratio': round(W / H, 3),
                        'columns': 12, 'margin_in': margin, 'gutter_in': 0.25,
                        'measured_left_edges': cols}
        toks['spacing'] = {'unit': 8, 'scale': list(DEFAULT_SPACING),
                           'margin_in': margin, 'gutter_in': 0.25}
        toks['confidence']['grid'] = 'medium' if cols >= 3 else 'low'

        # ---- 圆角 / 线宽 ----
        rrs = re.findall(r'<a:gd\s+name="adj"\s+fmla="val\s+(\d+)"', blob)
        radii_in = []
        for blk in re.findall(r'<p:sp>[\s\S]*?</p:sp>', blob):
            if 'prst="roundRect"' not in blk:
                continue
            xf = re.search(r'<a:ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"', blk)
            m = re.search(r'<a:gd\s+name="adj"\s+fmla="val\s+(\d+)"', blk)
            if not xf:
                continue
            a = int(m.group(1)) if m else 16667
            mn = min(int(xf.group(1)), int(xf.group(2))) / RES
            radii_in.append(round(a / 100000.0 * mn, 3))
        ln_pt = [int(v) / PT for v in re.findall(r'<a:ln\b[^>]*w="(\d+)"', blob)]
        toks['shapes'] = {
            'round_radius_in': max(set(radii_in), key=radii_in.count) if radii_in else None,
            'round_radius_pt': round(max(set(radii_in), key=radii_in.count) * 72, 1) if radii_in else None,
            'stroke_pt': round(max(set(round(v, 1) for v in ln_pt), key=ln_pt.count), 2) if ln_pt else 1.0,
            'shadow': {'blur_pt': 12, 'dist_pt': 3, 'dir_deg': 90, 'alpha_pct': 12},
            'has_3d': '<a:scene3d>' in blob,
            'has_custgeom': '<a:custGeom>' in blob,
        }

        # ---- 表格 / 图表 / 图标 / 图片 ----
        toks['tables'] = {
            'header_fill': toks['colors']['primary'],
            'header_ink': '#FFFFFF',
            'row_fill': toks['colors']['paper'],
            'row_fill_alt': toks['colors']['surface'],
            'line_pt': 0.75,
            'font_pt': max(10, toks['typography'].get('scale_pt', {}).get('caption', 12)),
            'banded': True,
        }
        toks['charts'] = {
            'palette': [toks['colors']['primary'], toks['colors']['accent'],
                        mix(toks['colors']['primary'], '#FFFFFF', 0.35),
                        mix(toks['colors']['accent'], '#FFFFFF', 0.35),
                        toks['colors']['sub']],
            'font_pt': 10, 'gridline': toks['colors']['line'],
            'show_legend': True, 'label_position': 'outside_end',
        }
        toks['icons'] = {'size_pt': 24, 'stroke_pt': 1.5, 'style': 'line',
                         'tint': toks['colors']['primary'], 'consistent_set': True}
        toks['images'] = {'aspects': ['16:9', '4:3', '1:1'], 'treatment': 'cover',
                          'corner_radius_pt': toks['shapes'].get('round_radius_pt') or 8,
                          'overlay_alpha_pct': 30}

        # ---- 动效 ----
        morph_pages = blob.count('p159:morph')
        trig = len(re.findall(r'nodeType="interactiveSeq"', blob))
        trans = collections.Counter(re.findall(r'<p:transition[^>]*>[\s\S]{0,120}?<p:(\w+)\s*/>', blob))
        toks['motion'] = {
            'transition': 'morph' if morph_pages else (trans.most_common(1)[0][0] if trans else 'fade'),
            'morph_dur_ms': 900,
            'entrance_effect': 'fade',
            'entrance_dur_ms': 500,
            'stagger_ms': 100,
            'exit_effect': 'fade',
            'emphasis_effect': 'pulse',
            'morph_page_count': morph_pages,
            'trigger_count': trig,
            'transition_hist': trans.most_common(4),
        }
        toks['confidence']['motion'] = 'high'
    return toks


# ============================================================
#  四、从需求正向生成
# ============================================================

def from_brief(brief, preset=None):
    """brief 字段（都可选）：
       industry, scene, mood, audience, canvas(16:9|4:3), brand_colors[hex...],
       brand_font, keywords, density(loose|normal|dense), animate(bool)
    """
    brief = brief or {}
    pname = preset or _auto_preset(brief)
    base = PRESETS.get(pname, PRESETS['科技蓝'])
    mood = brief.get('mood') or base.get('mood', '')

    colors = dict(base['colors'])
    brand = [c.upper() if c.startswith('#') else '#' + c.upper()
             for c in brief.get('brand_colors', [])]
    if brand:
        colors['primary'] = brand[0]
        colors['primary_deep'] = mix(brand[0], '#000000', 0.42)
        colors['accent'] = brand[1] if len(brand) > 1 else mix(brand[0], '#FFFFFF', 0.25)
        colors['surface'] = mix(colors['paper'], brand[0], 0.05 if _luminance(colors['paper']) > 0.5 else 0.08)
    if _luminance(colors['paper']) < 0.5:
        colors['ink'] = '#FFFFFF'
        colors['sub'] = mix('#FFFFFF', colors['paper'], 0.45)

    fonts = dict(base['fonts'])
    if brief.get('brand_font'):
        fonts['cjk'] = brief['brand_font']

    density = brief.get('density', 'normal')
    sc = dict(DEFAULT_TYPE_SCALE)
    sc.update(base.get('type_scale', {}))
    if density == 'dense':
        sc = {k: (v - 4 if v >= 24 else v) for k, v in sc.items()}
    elif density == 'loose':
        sc = {k: (v + 4 if v >= 20 else v) for k, v in sc.items()}

    canvas = [13.333, 7.5] if brief.get('canvas', '16:9') == '16:9' else [10.0, 7.5]
    margin = 1.25 if canvas[0] >= 12 else 0.9

    toks = {
        'meta': {'source': 'brief', 'preset': pname, 'mode': 'generated',
                 'mood': mood, 'industry': brief.get('industry', ''),
                 'scene': brief.get('scene', ''),
                 'generated': datetime.datetime.now().isoformat(timespec='seconds')},
        'colors': dict(colors, semantic={'up': '#D9342B', 'down': '#0F9D58',
                                         'warn': colors['accent']}),
        'typography': {'scale_pt': sc, 'line_spacing': 1.25,
                       'cjk_family': fonts['cjk'], 'latin_family': fonts['latin'],
                       'weights': {'hero': 800, 'h1': 700, 'h2': 600,
                                   'body': 400, 'caption': 400}},
        'spacing': {'unit': 8, 'scale': list(DEFAULT_SPACING),
                    'margin_in': margin, 'gutter_in': 0.25},
        'grid': {'canvas_in': canvas, 'ratio': round(canvas[0] / canvas[1], 3),
                 'columns': 12, 'margin_in': margin, 'gutter_in': 0.25},
        'shapes': {'round_radius_in': 0.12, 'round_radius_pt': 8.6,
                   'stroke_pt': 1.0, 'shadow': {'blur_pt': 12, 'dist_pt': 3,
                                                'dir_deg': 90, 'alpha_pct': 12},
                   'has_3d': False, 'has_custgeom': False},
        'tables': {'header_fill': colors['primary'], 'header_ink': '#FFFFFF',
                   'row_fill': colors['paper'], 'row_fill_alt': colors['surface'],
                   'line_pt': 0.75, 'font_pt': max(10, sc['caption']), 'banded': True},
        'charts': {'palette': [colors['primary'], colors['accent'],
                               mix(colors['primary'], '#FFFFFF', 0.35),
                               mix(colors['accent'], '#FFFFFF', 0.35), colors['sub']],
                   'font_pt': 10, 'gridline': colors['line'],
                   'show_legend': True, 'label_position': 'outside_end'},
        'icons': {'size_pt': 24, 'stroke_pt': 1.5, 'style': 'line',
                  'tint': colors['primary'], 'consistent_set': True},
        'images': {'aspects': ['16:9', '4:3', '1:1'], 'treatment': 'cover',
                   'corner_radius_pt': 8.6, 'overlay_alpha_pct': 30},
        'motion': {'transition': 'morph' if brief.get('animate', True) else 'fade',
                   'morph_dur_ms': 900, 'entrance_effect': 'fade',
                   'entrance_dur_ms': 500, 'stagger_ms': 100,
                   'exit_effect': 'fade', 'emphasis_effect': 'pulse'},
        'confidence': {k: 'high' for k in
                       ('colors', 'typography', 'grid', 'motion')},
    }
    return toks


def _auto_preset(brief):
    blob = json.dumps(brief, ensure_ascii=False).lower()
    rules = [('政务红', ['政务', '政府', '党建', '国企', '央企', '报告', '总结', '党史']),
             ('金融金', ['金融', '投资', '银行', '基金', '证券', '保险', '财报']),
             ('暗黑发布会', ['发布', '发布会', '新品', '舞台', '科技感', '炫']),
             ('墨绿高级', ['文化', '艺术', '文旅', '东方', '传统', '质感']),
             ('莫兰迪灰', ['温柔', '女性', '美妆', '生活', '柔和', '高级灰']),
             ('教育橙', ['教育', '培训', '课程', '校园', '青少年']),
             ('沉稳藏青', ['战略', '规划', '制造', '工业', '严谨']),
             ('科技蓝', ['科技', '互联网', '数字', '智能', 'ai', 'saas', '产品'])]
    for name, kws in rules:
        if any(k in blob for k in kws):
            return name
    return '科技蓝'


# ============================================================
#  五、校验与派生
# ============================================================

def validate(toks):
    """返回 (ok, issues)。issues: [{'level','code','detail'}]"""
    iss = []
    c = toks.get('colors', {})
    t = toks.get('typography', {}).get('scale_pt', {})
    g = toks.get('grid', {})

    need = ('primary', 'ink', 'paper', 'surface', 'line', 'sub')
    for k in need:
        if not c.get(k):
            iss.append(dict(level='HIGH', code='color-missing', detail='缺少颜色 %s' % k))

    if c.get('paper') and c.get('ink'):
        r = contrast_ratio(c['ink'], c['paper'])
        if r < 4.5:
            iss.append(dict(level='HIGH', code='contrast-body',
                            detail='正文色 %s 在底色 %s 上对比度仅 %.2f，低于 4.5，'
                                   '投影仪上会糊' % (c['ink'], c['paper'], r)))
        elif r < 7:
            iss.append(dict(level='LOW', code='contrast-body',
                            detail='正文对比度 %.2f，达标但偏紧，深色页需实测' % r))
    if c.get('paper') and c.get('sub'):
        r = contrast_ratio(c['sub'], c['paper'])
        if r < 3.0:
            iss.append(dict(level='MEDIUM', code='contrast-sub',
                            detail='辅助色对比度 %.2f < 3.0，说明文字/资料来源会看不清' % r))
    if c.get('primary') and c.get('paper'):
        r = contrast_ratio(c['primary'], c['paper'])
        if r < 2.5:
            iss.append(dict(level='MEDIUM', code='contrast-primary',
                            detail='主色在白底上对比度仅 %.2f，做大标题会发虚' % r))
    if c.get('accent') and c.get('primary'):
        d = color_distance(c['accent'], c['primary'])
        if d < 60:
            iss.append(dict(level='MEDIUM', code='accent-too-close',
                            detail='强调色与主色感知距离仅 %.0f，强调不出来' % d))

    order = ['hero', 'display', 'h1', 'h2', 'h3', 'body', 'body_sm', 'caption']
    vals = [t.get(k) for k in order if t.get(k)]
    if vals != sorted(vals, reverse=True):
        iss.append(dict(level='HIGH', code='type-scale-order',
                        detail='字阶不是单调递减：%s' % vals))
    if t.get('body') and t['body'] < 12:
        iss.append(dict(level='HIGH', code='type-min',
                        detail='正文字号 %.0fpt < 12pt，投影必糊' % t['body']))
    if t.get('hero') and t.get('body') and t['hero'] / t['body'] < 2.0:
        iss.append(dict(level='LOW', code='type-contrast',
                        detail='hero/body 字号比仅 %.1f，层次不够拉开' % (t['hero'] / t['body'])))

    if g.get('margin_in') is not None and g.get('canvas_in'):
        ratio = g['margin_in'] / g['canvas_in'][0]
        if ratio < 0.04:
            iss.append(dict(level='MEDIUM', code='grid-margin-tight',
                            detail='版心边距仅占宽 %.1f%%，页面会显得憋' % (ratio * 100)))
        elif ratio > 0.18:
            iss.append(dict(level='LOW', code='grid-margin-loose',
                            detail='版心边距占宽 %.1f%%，内容区偏小' % (ratio * 100)))

    ok = not any(i['level'] in ('HIGH', 'MEDIUM') for i in iss)
    return ok, iss


def derive(toks):
    """补齐派生变量，让生成代码可以直接取用（例如 surface_2、hover、chart 网格）。"""
    c = toks.setdefault('colors', {})
    if c.get('paper') and c.get('primary'):
        c.setdefault('surface', mix(c['paper'], c['primary'], 0.05))
        c.setdefault('line', mix(c['paper'], c.get('ink', '#000000'), 0.12))
    if c.get('paper') and c.get('ink'):
        c.setdefault('sub', mix(c['ink'], c['paper'], 0.52))
    if c.get('primary'):
        c.setdefault('primary_deep', mix(c['primary'], '#000000', 0.42))
        c['primary_soft'] = mix(c['primary'], c.get('paper', '#FFFFFF'), 0.82)
        c['primary_tint'] = mix(c['primary'], c.get('paper', '#FFFFFF'), 0.92)
    auto_ink = '#FFFFFF' if _luminance(c.get('primary', '#000000')) < 0.45 else '#000000'
    c['on_primary'] = auto_ink
    tbl = toks.setdefault('tables', {})
    tbl.setdefault('header_ink', auto_ink)
    return toks


def summary(toks):
    c, t, g = toks['colors'], toks.get('typography', {}), toks.get('grid', {})
    sc = t.get('scale_pt', {})
    lines = [
        '主色 %s / 强调 %s / 墨色 %s / 纸色 %s' % (c.get('primary'), c.get('accent'),
                                                 c.get('ink'), c.get('paper')),
        '字体 %s + %s' % (t.get('cjk_family', '?'), t.get('latin_family', '?')),
        '字阶 ' + ' '.join('%s=%.0f' % (k, sc[k]) for k in
                           ('hero', 'h1', 'h2', 'body', 'caption') if k in sc),
        '网格 %s栏 版心%.2fin 画布%s' % (g.get('columns'), g.get('margin_in') or 0,
                                      g.get('canvas_in')),
        '动效 转场=%s morph=%sms 入场=%s/%sms 错峰=%sms'
        % (toks.get('motion', {}).get('transition'), toks.get('motion', {}).get('morph_dur_ms'),
           toks.get('motion', {}).get('entrance_effect'),
           toks.get('motion', {}).get('entrance_dur_ms'),
           toks.get('motion', {}).get('stagger_ms')),
    ]
    return '\n'.join(lines)


def merge(base, override):
    """深合并：override 覆盖 base。用于"模板设计语言 + 品牌色"的融合。"""
    out = json.loads(json.dumps(base))
    for k, v in (override or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = merge(out[k], v)
        else:
            out[k] = v
    return out


def load(path):
    return json.load(open(path, encoding='utf-8'))


def save(toks, path):
    json.dump(toks, open(path, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    return path


# ============================================================
#  六、CLI
# ============================================================

def main():
    ap = argparse.ArgumentParser(description='Design Tokens 抽取 / 生成 / 校验（v3.0）')
    ap.add_argument('--from-pptx', help='从已有 PPTX 反向抽取设计系统')
    ap.add_argument('--from-brief', help='从需求 JSON 正向生成设计系统')
    ap.add_argument('--preset', help='指定预设色板：' + '、'.join(PRESETS))
    ap.add_argument('-o', '--out', default='design_tokens.json')
    ap.add_argument('--check', help='只校验一份 tokens 文件')
    ap.add_argument('--list-presets', action='store_true')
    a = ap.parse_args()

    if a.list_presets:
        for k, v in PRESETS.items():
            print('%-10s %s  %s / %s' % (k, ' '.join('#' + x for x in v['colors'].values()),
                                         v['fonts']['cjk'], v['mood']))
        return

    if a.check:
        toks = load(a.check)
        ok, iss = validate(toks)
        print('校验 %s → %s' % (a.check, 'PASS' if ok else 'ISSUES'))
        for i in iss:
            print('  [%s] %-20s %s' % (i['level'], i['code'], i['detail']))
        sys.exit(0 if ok else 1)

    if a.from_pptx:
        toks = derive(extract(a.from_pptx))
        src = a.from_pptx
    elif a.from_brief:
        brief = load(a.from_brief) if os.path.isfile(a.from_brief) else json.loads(a.from_brief)
        toks = derive(from_brief(brief, a.preset))
        src = 'brief + preset=%s' % (a.preset or 'auto')
    else:
        print('请给 --from-pptx / --from-brief / --check / --list-presets'); sys.exit(2)

    save(toks, a.out)
    ok, iss = validate(toks)
    print('来源: %s' % src)
    print('-' * 62)
    print(summary(toks))
    print('-' * 62)
    print('校验: %s（%d 条提示）' % ('PASS' if ok else '需复核', len(iss)))
    for i in iss:
        print('  [%s] %-20s %s' % (i['level'], i['code'], i['detail']))
    for n in toks.get('notes', []):
        print('  注: %s' % n)
    print('已写入 %s' % a.out)


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    main()


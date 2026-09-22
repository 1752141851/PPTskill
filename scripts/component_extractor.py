#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
component_extractor.py — 页面/组件抽取器与组件库（v3.0 新增）

解决什么问题
    模板库里真正值钱的不是"整套模板"，而是**某一页的某个组件**：
    一个好用的时间轴、一个高级的四宫格卡片、一套干净的图表版式。
    跨模板复用的现实做法是"从 A 模板拆出封面版式，配 B 模板的配色"。
    本脚本把页面按原型归类，抽成**可独立复用的 XML 片段**，登记进
    component_manifest.json，并用 components/ 目录存放。

诚实边界（重要）
    · 抽取出来的是**形状级 XML 片段**，不是"能拖拽的 pptx 幻灯片对象"。
      PowerPoint 没有"导入一页里的一个组件"的正式入口，所以复用方式是：
      用 pptx_effects 的 _into_sptree 把片段塞进目标页，再按目标 deck 的
      design_tokens 重着色/改字号。这条路径是 STRUCTURAL 的、可编程的。
    · 跨模板复用**必然**要改配色与字号。直接搬过来的组件会带原模板的色，
      这在视觉 QA 里会被判为"脱离设计系统"。所以每个组件都记录了
      `recolor_targets`（哪些色值需要被替换成目标色板）。
    · 母版/版式级的元素（页脚、导航条）**不在**抽取范围——它们依赖版式，
      搬走会错位。这类请用"复制整页"的方式。

用法
    # 1) 从一个模板库批量抽组件
    python component_extractor.py --root "A:/.../屎盆子镶金边PPT" \
        --out component_manifest.json --lib components/ --min-score 75

    # 2) 只解剖一份稿子里的可复用页
    python component_extractor.py --one "客户原稿.pptx" --out x.json --lib components/

    # 3) 列出已登记的组件
    python component_extractor.py --list component_manifest.json
"""
import os, re, sys, json, zipfile, argparse, datetime, collections

RES = 914400.0
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    import template_profiler as tp        # 复用页面画像（避免两套逻辑漂移）
except Exception:                         # pragma: no cover
    tp = None


# ============================================================
#  原型 → 组件名
# ============================================================
ARCHETYPE_COMPONENT = {
    '封面': 'cover', '章节分隔/金句页': 'section', '结尾页': 'closing',
    '时间轴/流程页': 'timeline', '卡片矩阵页': 'card-grid',
    '人物/图集页': 'people-grid', 'morph过渡页': 'morph-frame',
    '触发器交互页': 'trigger-frame', '图表数据页': 'chart-block',
    '表格页': 'table-block', '音视频页': 'media-block',
    '正文信息页': 'text-block', '多图排版页': 'gallery',
}
COMPONENT_LABEL = {
    'cover': '封面版式', 'section': '章节页/金句页', 'closing': '结尾页',
    'timeline': '时间轴/流程', 'card-grid': '卡片矩阵', 'people-grid': '人物/团队',
    'morph-frame': 'Morph 过渡范式', 'trigger-frame': '触发器交互范式',
    'chart-block': '图表版式', 'table-block': '表格版式',
    'media-block': '音视频版式', 'text-block': '正文信息页', 'gallery': '多图版式',
}


# ============================================================
#  形状抽取
# ============================================================

def sp_tree_inner(xml):
    """取 <p:spTree> 的内容（去掉 nvGrpSpPr / grpSpPr 两个必备头节点）。"""
    m = re.search(r'<p:spTree>([\s\S]*)</p:spTree>', xml)
    if not m:
        return ''
    body = m.group(1)
    body = re.sub(r'<p:nvGrpSpPr>[\s\S]*?</p:nvGrpSpPr>', '', body, count=1)
    body = re.sub(r'<p:grpSpPr>[\s\S]*?</p:grpSpPr>|<p:grpSpPr\s*/>', '', body, count=1)
    return body.strip()


def split_blocks(body):
    """把 spTree 内容切成顶层形状块（配平计数，不用非贪婪正则）。"""
    out = []
    i = 0
    n = len(body)
    pat = re.compile(r'<p:(sp|pic|graphicFrame|grpSp|cxnSp)\b')
    while i < n:
        m = pat.search(body, i)
        if not m:
            break
        tag = m.group(1)
        # 自闭合形态
        selfclose = re.compile(r'<p:%s\b[^>]*/>' % tag).match(body, m.start())
        if selfclose:
            out.append((tag, selfclose.group(0)))
            i = selfclose.end()
            continue
        open_re = re.compile(r'<p:%s\b[^>]*>' % tag)
        close = '</p:%s>' % tag
        depth, j = 1, m.end()
        while depth > 0:
            no = open_re.search(body, j)
            nc = body.find(close, j)
            if nc < 0:
                return out
            if no and no.start() < nc:
                if not no.group(0).endswith('/>'):
                    depth += 1
                j = no.end()
            else:
                depth -= 1
                j = nc + len(close)
        out.append((tag, body[m.start():j]))
        i = j
    return out


def used_colors(block):
    return sorted({c.upper() for c in
                   re.findall(r'<a:srgbClr\s+val="([0-9A-Fa-f]{6})"', block)})


def used_fonts(block):
    return sorted({f for f in
                   re.findall(r'<a:(?:latin|ea|cs)\s+typeface="([^"+][^"]*)"', block)})


def font_sizes(block):
    return sorted({int(s) / 100.0 for s in re.findall(r'sz="(\d+)"', block)})


def slot_summary(block):
    """标出可编辑的文字槽位（供复用后替换文案）。"""
    out = []
    for i, tb in enumerate(re.findall(r'<p:txBody>[\s\S]*?</p:txBody>', block)):
        t = re.sub(r'<[^>]+>', '', tb).strip()
        if not t:
            continue
        sz = [int(s) / 100.0 for s in re.findall(r'sz="(\d+)"', tb)]
        out.append(dict(slot=i, chars=len(t), preview=t[:26],
                        size_pt=(max(sz) if sz else None)))
    return out


def needs_rel_media(blocks):
    """组件是否依赖媒体/图表关系（依赖的话搬走必须一并搬家，风险更高）。"""
    blob = ''.join(b for _t, b in blocks)
    return {
        'image': len(re.findall(r'<a:blip\b', blob)),
        'video': len(re.findall(r'videoFile', blob)),
        'audio': len(re.findall(r'audioFile', blob)),
        'chart': len(re.findall(r'<c:chart\b', blob)),
        'ole': len(re.findall(r'<p:oleObj\b', blob)),
    }


# ============================================================
#  单页 → 组件
# ============================================================

def extract_page(xml, W, H, page, archetypes, profile_slide_fn=None):
    """返回该页的组件候选（可能多个原型 → 多个组件）。"""
    body = sp_tree_inner(xml)
    blocks = split_blocks(body)
    if not blocks:
        return []

    blob = ''.join(b for _t, b in blocks)
    out = []
    for atype in archetypes:
        comp = ARCHETYPE_COMPONENT.get(atype)
        if not comp:
            continue
        rec = {
            'component': comp,
            'label': COMPONENT_LABEL.get(comp, comp),
            'archetype': atype,
            'source_page': page,
            'shape_count': len(blocks),
            'kinds': dict(collections.Counter(t for t, _ in blocks)),
            'colors': used_colors(blob),
            'fonts': used_fonts(blob),
            'font_sizes_pt': font_sizes(blob),
            'slots': slot_summary(blob),
            'deps': needs_rel_media(blocks),
            'canvas_in': [W, H],
            'recolor_targets': [],      # 填在后面
            'backend': 'STRUCTURAL',    # 形状级 XML 片段，不是可拖拽对象
        }
        # 需要重着色的色：非中性色优先
        rec['recolor_targets'] = [c for c in rec['colors']
                                  if max((int(c[i:i + 2], 16) for i in (0, 2, 4)))
                                  - min((int(c[i:i + 2], 16) for i in (0, 2, 4))) > 18][:10]
        out.append(rec)
    return out


# ============================================================
#  打分与去重
# ============================================================

def score(rec, xml):
    """组件质量分：越"干净、好改、不依赖外部资源"越值得复用。"""
    s = 60
    deps = rec['deps']
    if not any(deps.values()):
        s += 18                                  # 纯形状+文字最好改
    if deps['image'] and deps['image'] <= 6:
        s += 8
    if deps['chart'] or deps['ole']:
        s -= 18                                  # 图表/OLE 迁移成本高
    if deps['video']:
        s -= 8
    if 3 <= rec['shape_count'] <= 24:
        s += 12
    elif rec['shape_count'] > 40:
        s -= 14
    sizes = rec['font_sizes_pt']
    if sizes and 4 <= len(sizes) <= 6:
        s += 6
    if len(rec['colors']) <= 8:
        s += 5
    if len(rec['colors']) > 16:
        s -= 10
    if rec['slots']:
        s += 4
    if '<a:bodyPr' not in xml:
        s -= 10
    return max(0, min(100, s))


def key_of(rec):
    """近似重复的判定键（同原型 + 同形状构成 + 同色数）。"""
    return (rec['component'], rec['shape_count'], tuple(sorted(rec['kinds'].items())),
            len(rec['colors']))


# ============================================================
#  迁移脚手架生成
# ============================================================

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))

MIGRATE_TMPL = '''\
# -*- coding: utf-8 -*-
"""复用组件 {comp}（来源：{src} 第 {page} 页，评分 {score}）

由 component_extractor.py 生成的**可运行脚手架**：默认就能跑通，只需要改 3 处。
  1) TARGET    目标 deck 的路径
  2) color_map 左值＝组件原色（别动），右值＝目标 deck 的设计系统色（改这里）
  3) size_map  左值＝组件原字号（别动），右值＝目标字阶（改这里）
两处默认都是"原样映射"，即不改变外观；不想换就把对应映射清空。
"""
import os
import sys

sys.path.insert(0, {scripts_dir!r})          # 指向 skill 的 scripts/，使 pptx_effects 可导入
from pptx_effects import Pptx

FRAGMENT = open({lib_file!r}, encoding="utf-8").read()
TARGET = {target!r}                          # ← 改成一份**已存在**的 pptx
OUT = "out.pptx"                             # 产物；绝不会覆盖 TARGET

if not os.path.exists(TARGET):
    raise SystemExit('请先把 TARGET 改成已存在的 pptx，当前是：%s' % TARGET)

d = Pptx(TARGET)
NEW_PAGE = d.duplicate_slide(1)              # 复制第 1 页空出一页，返回新页号

d.merge_fragment(
    NEW_PAGE, FRAGMENT,
    color_map={{
{cmap}
    }},
    size_map={{
{smap}
    }},
    dx=0, dy=0,                              # 需要挪位置时填 EMU（1 英寸 = 914400）
{media}    # rename_prefix="cmp_",                   # 与目标页已有形状重名时打开
)

d.save(OUT)
print(Pptx(OUT).verify() or "OK")
'''


def _scaffold_text(rec, lib_abs, target='目标deck.pptx'):
    """按组件记录生成可运行脚手架源码（唯一生成点，build 与 --one 共用）。"""
    colors = rec.get('recolor_targets') or []
    sizes = (rec.get('font_sizes_pt') or [])[:6]
    cmap = ''.join('        %r: %r,%s' % (c, c, chr(10))
                   for c in colors) or '        # 组件不含填充色，无需换色'
    smap = ''.join('        %r: %r,%s' % (float(s), float(s), chr(10))
                   for s in sizes) or '        # 组件无文字，无需改字号'
    deps = rec.get('deps') or {}
    has_media = any(deps.get(k) for k in ('image', 'video', 'audio', 'chart', 'ole'))
    if has_media:
        media = ('    src=%r, src_page=%d,%s'
                 % (rec.get('_path') or rec.get('path') or '', rec['source_page'],
                    chr(10)))
    else:
        media = ('    # src="源deck.pptx", src_page=%d,          # 组件含图/视频/图表时才需要%s'
                 % (rec['source_page'], chr(10)))
    return MIGRATE_TMPL.format(
        comp=rec['component'], src=rec['source_file'], page=rec['source_page'],
        score=rec['score'], scripts_dir=SCRIPTS_DIR, lib_file=lib_abs,
        target=target, cmap=cmap.rstrip(chr(10)), smap=smap.rstrip(chr(10)),
        media=media)


def _write_scaffold(rec, lib_dir):
    """在组件库目录里落一份 <id>.scaffold.py，返回相对路径。"""
    lib_abs = os.path.abspath(os.path.join(lib_dir, '%s.xml' % rec['id']))
    scaf = os.path.join(lib_dir, '%s.scaffold.py' % rec['id'])
    with open(scaf, 'w', encoding='utf-8') as f:
        f.write(_scaffold_text(rec, lib_abs))
    return os.path.relpath(scaf, os.path.dirname(lib_dir)).replace(os.sep, '/')


# ============================================================
#  主流程
# ============================================================

def extract_deck(path, lib_dir=None, min_score=70, verbose=False):
    rec = {'file': os.path.basename(path), 'path': os.path.abspath(path),
           'components': []}
    try:
        z = zipfile.ZipFile(path)
    except Exception as e:
        rec['error'] = 'zip: %s' % e
        return rec

    with z:
        pres = z.read('ppt/presentation.xml').decode('utf-8', 'ignore')
        m = re.search(r'<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"', pres)
        W = int(m.group(1)) / RES if m else 13.333
        H = int(m.group(2)) / RES if m else 7.5

        slides = sorted([n for n in z.namelist()
                         if re.match(r'ppt/slides/slide\d+\.xml$', n)],
                        key=lambda s: int(re.search(r'(\d+)', s.split('/')[-1]).group(1)))
        for n in slides:
            page = int(re.search(r'(\d+)', n.split('/')[-1]).group(1))
            xml = z.read(n).decode('utf-8', 'ignore')
            types = []
            if tp:
                s = tp.profile_slide(xml, W, H)
                types = [t for t, _c in tp.classify(s, page, len(slides), W, H)]
            if not types:
                continue
            for c in extract_page(xml, W, H, page, types):
                c['source_file'] = rec['file']
                c['_path'] = rec['path']
                c['score'] = score(c, xml)
                c['key'] = key_of(c)
                if c['score'] >= min_score:
                    rec['components'].append(c)
    rec['components'].sort(key=lambda c: -c['score'])
    return rec


def build(root, lib_dir, min_score=70, limit_per_component=8, verbose=False):
    files = []
    for dp, _d, fs in os.walk(root):
        for f in fs:
            if f.lower().endswith('.pptx') and not f.startswith('~$'):
                files.append(os.path.join(dp, f))
    files.sort()

    allc, fails = [], []
    for i, p in enumerate(files, 1):
        r = extract_deck(p, min_score=min_score)
        if r.get('error'):
            fails.append(r)
            continue
        allc.extend(r['components'])
        if verbose:
            print('[%3d/%3d] %-42s 组件 %d' % (i, len(files), os.path.basename(p)[:42],
                                            len(r['components'])))

    # 去重：同 key 只保留最高分，避免 100 个"封面"塞满库
    best = {}
    for c in allc:
        k = c['key']
        if k not in best or c['score'] > best[k]['score']:
            best[k] = c
    uniq = sorted(best.values(), key=lambda c: -c['score'])

    # 每个组件类型限量
    by_comp = collections.defaultdict(list)
    kept = []
    for c in uniq:
        if len(by_comp[c['component']]) < limit_per_component:
            by_comp[c['component']].append(c)
            kept.append(c)

    # 落盘组件 XML
    os.makedirs(lib_dir, exist_ok=True)
    for i, c in enumerate(kept, 1):
        cid = '%s-%03d' % (c['component'], i)
        c['id'] = cid
        xml = _component_xml(c) or ''
        fn = os.path.join(lib_dir, '%s.xml' % cid)
        with open(fn, 'w', encoding='utf-8') as f:
            f.write('<!-- 来源: %s 第 %d 页 | 原型: %s | 评分: %d | 后端: %s -->\n'
                    % (c['source_file'], c['source_page'], c['archetype'],
                       c['score'], c['backend']))
            f.write(xml)
        c['lib_file'] = os.path.relpath(fn, os.path.dirname(lib_dir)).replace('\\', '/')
        # 迁移脚手架（改了常量就能直接在目标 deck 上跑）
        c['scaffold'] = _write_scaffold(c, lib_dir)

    for c in kept:
        c.pop('_path', None)
        c.pop('key', None)

    manifest = {
        'generated': datetime.datetime.now().isoformat(timespec='seconds'),
        'root': os.path.abspath(root),
        'scanned': len(files),
        'candidates': len(allc),
        'kept': len(kept),
        'by_component': {k: len(v) for k, v in sorted(by_comp.items())},
        'failed': [{'file': f['file'], 'error': f['error']} for f in fails],
        'boundary': ('组件是形状级 XML 片段（STRUCTURAL），不是可拖拽的 pptx 对象。'
                     '复用必须重新着色/改字号，并注意 cNvPr id 冲突；'
                     '母版级元素（页脚、导航条）不在抽取范围。'),
        'components': kept,
    }
    return manifest


def _component_xml(rec):
    """按 id 从源文件重新取一次 XML（build 时统一取，避免 manifest 里塞大段 XML）。"""
    try:
        with zipfile.ZipFile(rec['_path']) as z:
            xml = z.read('ppt/slides/slide%d.xml' % rec['source_page'])
        return sp_tree_inner(xml.decode('utf-8', 'ignore'))
    except Exception:
        return ''


def main():
    ap = argparse.ArgumentParser(description='组件抽取器（v3.0）')
    ap.add_argument('--root', help='模板库根目录')
    ap.add_argument('--one', help='只处理一份 pptx')
    ap.add_argument('--lib', default='components', help='组件 XML 存放目录')
    ap.add_argument('--out', default='component_manifest.json')
    ap.add_argument('--min-score', type=int, default=70)
    ap.add_argument('--limit', type=int, default=8, help='每类组件最多保留几个')
    ap.add_argument('--list', help='列出某份 manifest 的内容')
    ap.add_argument('-v', '--verbose', action='store_true')
    a = ap.parse_args()

    if a.list:
        m = json.load(open(a.list, encoding='utf-8'))
        print('组件库: %s  |  候选 %d → 保留 %d'
              % (a.list, m['candidates'], m['kept']))
        print('分类: %s' % m['by_component'])
        print('-' * 78)
        for c in m['components']:
            print('%-22s %-12s %3d分  形状%-3d 色%-3d 依赖%-22s 来源 %s P%d'
                  % (c['id'], c['label'], c['score'], c['shape_count'],
                     len(c['colors']), c['deps'], c['source_file'][:24],
                     c['source_page']))
        print('-' * 78)
        print('边界: %s' % m['boundary'])
        return

    if a.one:
        r = extract_deck(a.one, min_score=a.min_score)
        cs = r['components']
        # 同一份稿子里高度相似的页会重复产出，先按 key 去重、再按类型限量
        best, uniq = {}, []
        for c in cs:
            k = c['key']
            if k not in best:
                best[k] = c
                uniq.append(c)
        uniq.sort(key=lambda c: -c['score'])
        seen_comp, kept0 = collections.Counter(), []
        for c in uniq:
            if seen_comp[c['component']] < a.limit:
                seen_comp[c['component']] += 1
                kept0.append(c)
        cs = kept0
        os.makedirs(a.lib, exist_ok=True)
        kept = []
        for i, x in enumerate(cs, 1):
            x['id'] = '%s-%03d' % (x['component'], i)
            fn = os.path.join(a.lib, '%s.xml' % x['id'])
            with open(fn, 'w', encoding='utf-8') as f:
                f.write('<!-- 来源: %s 第 %d 页 | 原型: %s | 评分: %d -->' % (
                    x['source_file'], x['source_page'], x['archetype'], x['score'])
                    + chr(10))
                f.write(_component_xml(x) or '')
            x['lib_file'] = (os.path.relpath(fn, os.path.dirname(a.lib))
                             .replace(os.sep, '/'))
            x['scaffold'] = _write_scaffold(x, a.lib)
            kept.append(x)
        for x in kept:
            x.pop('_path', None)
            x.pop('key', None)
        out = {'generated': datetime.datetime.now().isoformat(timespec='seconds'),
               'root': os.path.abspath(a.one), 'scanned': 1,
               'candidates': len(cs), 'kept': len(kept),
               'by_component': dict(collections.Counter(x['component'] for x in kept)),
               'failed': [], 'components': kept,
               'boundary': '组件是形状级 XML 片段（STRUCTURAL），复用需重新着色与改字号。'}
        json.dump(out, open(a.out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        print('%s：候选 %d 个组件（评分≥%d）' % (os.path.basename(a.one),
                                            len(cs), a.min_score))
        for x in kept[:24]:
            print('  %-20s %-12s %3d分  形状%-3d 色%d  依赖%s'
                  % (x['id'], x['label'], x['score'], x['shape_count'],
                     len(x['colors']), x['deps']))
        print('已写入 %s 与 %s/' % (a.out, a.lib))
        return

    if not a.root:
        print('请给 --root 或 --one 或 --list'); sys.exit(2)
    man = build(a.root, a.lib, a.min_score, a.limit, a.verbose)
    json.dump(man, open(a.out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('\n组件库建立完成 → %s（XML 在 %s/）' % (a.out, a.lib))
    print('扫描 %d 份，候选 %d 个，去重后保留 %d 个' % (man['scanned'], man['candidates'], man['kept']))
    print('分类: %s' % man['by_component'])
    print('Top 组件:')
    for c in man['components'][:10]:
        print('  %-20s %-12s %3d分  %s P%d'
              % (c['id'], c['label'], c['score'], c['source_file'][:26], c['source_page']))
    if man['failed']:
        print('失败 %d 份' % len(man['failed']))
    print('边界: %s' % man['boundary'])


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    main()

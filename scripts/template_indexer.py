#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
template_indexer.py — 模板库快速索引器（v3.0 新增）

作用
    批量扫描一个目录下的所有 .pptx 模板，为每个文件快速抽取"可检索的结构指纹"，
    产出一份 index.json。它只做**轻量静态扫描**（不解压媒体、不做几何重建），
    因此 100+ 个模板通常几秒内跑完，用于第一步筛选。

    深度画像（配色聚类、网格推断、圆角统计、页面原型识别、复用推荐、技术风险）
    由 template_profiler.py 完成，它会读取本索引并逐个深挖。

输出 index.json 结构
    {
      "generated": "2026-09-19T16:30:00",
      "root": "...",
      "count": 125,
      "templates": [
        {
          "file": "01 品牌发布会.pptx",
          "rel": "更新23套/01 品牌发布会.pptx",
          "size_mb": 12.4,
          "slides": 24,
          "size_in": [13.333, 7.5],         # 英寸，SlideSize
          "aspect": "16:9",
          "media": 18,                       # ppt/media 文件数
          "theme_colors": ["1F3864", ...],   # theme1 clrScheme
          "major_font": "Source Han Sans",
          "minor_font": "Source Han Sans",
          "fonts_used": ["思源黑体 CN Heavy", ...],   # 正文里真正出现的字体
          "morph_pages": 3,
          "trigger_pages": 2,
          "transition_pages": 24,
          "timing_pages": 9,
          "video": 1, "audio": 0,
          "hidden": 0,
          "has_master_bg": true,
          "layout_count": 11,
          "notes_pages": 4,
          "text_chars": 4820,
          "error": null
        }, ...
      ]
    }

用法
    python template_indexer.py "A:/BaiduNetdiskDownload/屎盆子镶金边PPT" -o index.json
    python template_indexer.py "..." -o index.json --pattern "*.pptx" -v
"""
import os, re, sys, json, zipfile, argparse, datetime

# ---------- 极小的 XML 取值工具（不依赖任何第三方库） ----------

def _first(txt, pat, default=''):
    m = re.search(pat, txt, re.S)
    if not m:
        return default
    return m.group(1) if m.groups() else m.group(0)


def _all(txt, pat):
    return re.findall(pat, txt, re.S)


def _part(z, name):
    try:
        return z.read(name).decode('utf-8', 'ignore')
    except KeyError:
        return ''


def _emu_to_in(v):
    try:
        return round(int(v) / 914400.0, 4)
    except Exception:
        return None


# ---------- 单个模板的指纹抽取 ----------

def index_one(path):
    rec = {
        'file': os.path.basename(path),
        'rel': path,
        'size_mb': round(os.path.getsize(path) / 1048576.0, 2),
        'slides': 0, 'size_in': None, 'aspect': None,
        'media': 0, 'theme_colors': [], 'major_font': '', 'minor_font': '',
        'fonts_used': [], 'morph_pages': 0, 'trigger_pages': 0,
        'transition_pages': 0, 'timing_pages': 0, 'video': 0, 'audio': 0,
        'hidden': 0, 'has_master_bg': False, 'layout_count': 0,
        'notes_pages': 0, 'text_chars': 0, 'error': None,
    }
    try:
        z = zipfile.ZipFile(path)
    except Exception as e:
        rec['error'] = 'zip: %s' % e
        return rec

    with z:
        names = z.namelist()

        # --- 页面尺寸 ---
        pres = _part(z, 'ppt/presentation.xml')
        sz = re.search(r'<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"', pres)
        if not sz:
            sz = re.search(r'<p:sldSz\b[^>]*cy="(\d+)"[^>]*cx="(\d+)"', pres)
            w, h = (_emu_to_in(sz.group(2)), _emu_to_in(sz.group(1))) if sz else (None, None)
        else:
            w, h = _emu_to_in(sz.group(1)), _emu_to_in(sz.group(2))
        rec['size_in'] = [w, h]
        if w and h:
            r = round(w / h, 3)
            rec['aspect'] = {1.778: '16:9', 1.333: '4:3', 2.37: '21:9',
                             1.6: '16:10', 1.414: 'A4横'}.get(r, '%.2f:1' % r)

        rec['layout_count'] = sum(1 for n in names
                                  if re.match(r'ppt/slideLayouts/slideLayout\d+\.xml$', n))

        # --- 主题配色 / 字体 ---
        theme = ''
        for n in sorted(names):
            if re.match(r'ppt/theme/theme\d+\.xml$', n):
                theme = _part(z, n)
                break
        if theme:
            cs = _first(theme, r'<a:clrScheme[\s\S]*?</a:clrScheme>')
            rec['theme_colors'] = [c.upper() for c in
                                   _all(cs, r'<a:srgbClr val="([0-9A-Fa-f]{6})"')][:14]
            fs = _first(theme, r'<a:fontScheme[\s\S]*?</a:fontScheme>')
            if fs:
                maj = _first(fs, r'<a:majorFont>[\s\S]*?<a:latin typeface="([^"]*)"')
                minr = _first(fs, r'<a:minorFont>[\s\S]*?<a:latin typeface="([^"]*)"')
                rec['major_font'] = maj
                rec['minor_font'] = minr

        # --- 主版背景 ---
        for n in names:
            if re.match(r'ppt/slideMasters/slideMaster\d+\.xml$', n):
                m = _part(z, n)
                if '<p:bg>' in m or 'blipFill' in m:
                    rec['has_master_bg'] = True
                break

        # --- 媒体与音视频 ---
        # 排除 ZIP 目录项 'ppt/media/'（不是文件，会让媒体数虚高 1）。
        rec['media'] = sum(1 for n in names
                           if n.startswith('ppt/media/') and not n.endswith('/'))
        for n in names:
            if n.startswith('ppt/media/') and not n.endswith('/'):
                ext = os.path.splitext(n)[1].lower()
                if ext in ('.mp4', '.wmv', '.avi', '.mov', '.m4v'):
                    rec['video'] += 1
                elif ext in ('.mp3', '.wav', '.m4a', '.aac', '.wma'):
                    rec['audio'] += 1

        # --- 逐页扫描 ---
        slides = sorted([n for n in names
                         if re.match(r'ppt/slides/slide\d+\.xml$', n)],
                        key=lambda s: int(re.search(r'(\d+)', s.split('/')[-1]).group(1)))
        rec['slides'] = len(slides)
        fonts = set()
        for n in slides:
            x = _part(z, n)
            if not x:
                continue
            if '<p:transition' in x:
                rec['transition_pages'] += 1
            if 'p159:morph' in x:
                rec['morph_pages'] += 1
            if 'nodeType="interactiveSeq"' in x:
                rec['trigger_pages'] += 1
            if '<p:timing>' in x:
                rec['timing_pages'] += 1
            if 'show="0"' in x:
                rec['hidden'] += 1
            if '<p:notes' in x or 'notesSlide' in x:
                rec['notes_pages'] += 1
            for f in _all(x, r'<a:(?:latin|ea|cs) typeface="([^"+][^"]*)"'):
                fonts.add(f)
            # 正文字数（去掉标签）
            rec['text_chars'] += len(re.sub(r'<[^>]+>', '', _first(
                x, r'<p:txBody>[\s\S]*?</p:txBody>', '')))
        rec['fonts_used'] = sorted(fonts)[:24]
    return rec


# ---------- 主流程 ----------

def index_dir(root, pattern='*.pptx', verbose=False, follow_subdirs=True):
    targets = []
    if follow_subdirs:
        for dirpath, _dirs, files in os.walk(root):
            for f in files:
                if f.startswith('~$'):
                    continue
                if pattern == '*.pptx' and f.lower().endswith('.pptx'):
                    targets.append(os.path.join(dirpath, f))
    else:
        for f in os.listdir(root):
            if f.lower().endswith('.pptx') and not f.startswith('~$'):
                targets.append(os.path.join(root, f))
    targets.sort()

    out = []
    for i, p in enumerate(targets, 1):
        r = index_one(p)
        out.append(r)
        if verbose:
            flag = 'ERR' if r['error'] else 'ok '
            print('[%3d/%3d] %s %-46s %2d页 %6.1fMB morph=%-2d trig=%-2d %s'
                  % (i, len(targets), flag, r['file'][:46], r['slides'],
                     r['size_mb'], r['morph_pages'], r['trigger_pages'],
                     r['error'] or r['aspect'] or ''))

    return {
        'generated': datetime.datetime.now().isoformat(timespec='seconds'),
        'root': os.path.abspath(root),
        'count': len(out),
        'templates': out,
    }


def main():
    ap = argparse.ArgumentParser(description='模板库快速索引器')
    ap.add_argument('root')
    ap.add_argument('-o', '--out', default='index.json')
    ap.add_argument('-p', '--pattern', default='*.pptx')
    ap.add_argument('--flat', action='store_true', help='只看当前目录，不递归')
    ap.add_argument('-v', '--verbose', action='store_true')
    a = ap.parse_args()

    if not os.path.isdir(a.root):
        print('目录不存在: %s' % a.root); sys.exit(2)
    idx = index_dir(a.root, a.pattern, a.verbose, not a.flat)
    json.dump(idx, open(a.out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

    ok = [t for t in idx['templates'] if not t['error']]
    print('\n索引完成: %d/%d 可读，写入 %s' % (len(ok), idx['count'], a.out))
    if ok:
        tot = sum(t['slides'] for t in ok)
        mor = sum(t['morph_pages'] for t in ok)
        trg = sum(t['trigger_pages'] for t in ok)
        med = sum(t['media'] for t in ok)
        print('总页数 %d ｜ 含 Morph 页 %d ｜ 含触发器页 %d ｜ 媒体文件 %d'
              % (tot, mor, trg, med))


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    main()

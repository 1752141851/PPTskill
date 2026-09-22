from opc import zip_slide_map
# -*- coding: utf-8 -*-
"""
deck_audit.py — 交付前 QA 审计

检查那些"肉眼容易漏、但交付就是事故"的问题：
  1. 客户批注 / 占位文字混在正文里
  2. 空白页与内容过薄的页面
  3. 重复导航条/进度条的逐页一致性
  4. 遗留的隐藏对象
  5. 孤儿媒体（占用体积但没被引用）
  6. 多余 clickEffect（会导致"要按两次"）

用法:
    python deck_audit.py "deck.pptx"
    python deck_audit.py "deck.pptx" --json out.json
"""
import zipfile, re, os, sys, json, collections

# 复用取证器的形状迭代器（同目录）
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    from pptx_forensics import _iter_shapes
except ImportError:  # 独立运行时退化
    def _iter_shapes(x):
        for m in re.finditer(r'<p:(sp|pic|grpSp|graphicFrame|contentPart)(\s[^>]*)?>(.*?)</p:\1>',
                             x, re.S):
            yield m.group(1), (m.group(2) or ''), m.group(3)

# 高置信度：几乎不可能是正文内容的措辞
HINTS_HIGH = [
    '做漂亮', '漂亮一点', '排版一下', '排下版', '留一个视频', '留个视频', '留一个位置',
    '模板按', '好假', '按一下', '自动播放', '循环播放', '你排版', '帮我', '麻烦',
    '这个表', '这页', '这里要', '改成', '放大一点', '变大一点', '变小一点', '大一点',
    '要自动', '再播放', '留位置', '置入', '插入图', '补图', '加点', '换个',
]
# 低置信度：本身可能是正文，需额外条件才判定
HINTS_LOW = ['待补', '待定', '补充说明', '占位', 'placeholder', 'TODO', 'FIXME', 'xxx', 'XXX']

# 正文里常见的"像批注但其实是内容"的词 —— 命中则降级忽略
CONTENT_WHITELIST = [
    '目标与内容调整', '分层教学过程', '分层教学效果', '注意：', '注意:', '重点关注',
    '注意事项', '不要', '不需要', '重要提示', '安全提示', '操作要点', '核心原则',
]

PLACEHOLDER_PAT = re.compile(
    r'^(?:x{3,}|X{3,}|待[补定]|占位符?|placeholder|TODO|lorem ipsum|'
    r'点击(?:此处|输入|添?加).*|输入(?:标题|文字|内容).*)$', re.I)


def classify_annotation(t):
    """返回 (是否批注, 命中词, 置信度)。宁可漏报也不要刷屏误报。"""
    if any(w in t for w in CONTENT_WHITELIST):
        return False, None, None
    for k in HINTS_HIGH:
        if k in t:
            return True, k, 'high'
    if PLACEHOLDER_PAT.match(t):
        return True, 'placeholder', 'high'
    for k in HINTS_LOW:
        if k in t:
            return True, k, 'low'
    return False, None, None


def read(z, n):
    try:
        return z.read(n).decode('utf-8', 'ignore')
    except KeyError:
        return ''


def texts_of(xml):
    return [t for t in (m.strip() for m in re.findall(r'<a:t>(.*?)</a:t>', xml, re.S)) if t]


def audit(path, verbose=True):
    z = zipfile.ZipFile(path)
    names = z.namelist()
    page_map = zip_slide_map(z)
    slides = [r['part'] for r in page_map]
    display_pages = {r['part']:r['page'] for r in page_map}
    rep = dict(file=os.path.basename(path),
               size_mb=round(os.path.getsize(path) / 1048576, 1),
               slides=len(slides), page_map=page_map, findings={})

    # ---- 1. 批注 / 占位 ----
    ann = []
    for p in slides:
        i = display_pages[p]
        for t in texts_of(read(z, p)):
            if len(t) < 3:
                continue
            ok, hit, conf = classify_annotation(t)
            if ok:
                ann.append(dict(page=i, text=t[:70], hit=hit, conf=conf))
    # 高置信度优先展示
    ann.sort(key=lambda a: (a['conf'] != 'high', a['page']))
    rep['findings']['annotations'] = ann

    # ---- 2. 空白/过薄 ----
    thin, empty = [], []
    for p in slides:
        i = display_pages[p]
        x = read(z, p)
        ts = texts_of(x)
        n_shape = len(re.findall(r'<p:(?:sp|pic|grpSp|graphicFrame)[ >]', x))
        chars = sum(len(t) for t in ts)
        if n_shape == 0:
            empty.append(i)
        elif chars < 40 and n_shape < 8:
            thin.append(dict(page=i, shapes=n_shape, chars=chars))
    rep['findings']['empty_pages'] = empty
    rep['findings']['thin_pages'] = thin

    # ---- 3. 导航条一致性 ----
    # 判定不靠频次，靠「位置一致性」：
    # 同一个短文本若在多页出现在几乎相同的 y 坐标 → 是导航/页眉类固定元素。
    # 这样能自动把「全局导航」和「章节标题」（位置逐页变化）区分开。
    import statistics
    pos = collections.defaultdict(list)   # text -> [(page, x, y)]
    per_page = {}
    for p in slides:
        i = display_pages[p]
        x = read(z, p)
        ts = set()
        for tag, attrs, blk in _iter_shapes(x):
            off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>', blk)
            if not off:
                continue
            ox, oy = int(off.group(1)), int(off.group(2))
            for t in re.findall(r'<a:t>(.*?)</a:t>', blk, re.S):
                t = t.strip()
                if 2 <= len(t) <= 8:
                    ts.add(t)
                    pos[t].append((i, ox, oy))
        per_page[i] = ts

    n = len(slides)
    nav_items = []
    for t, occ in pos.items():
        pages = set(o[0] for o in occ)
        if len(pages) < max(3, n * 0.4):
            continue
        ys = [o[2] for o in occ]
        if len(ys) > 1 and statistics.pstdev(ys) < 200000:   # y 抖动 < ~0.22 英寸
            nav_items.append(t)
    nav_items.sort()
    nav_inconsistent = []
    for i in sorted(per_page):
        missing = [t for t in nav_items if t not in per_page[i]]
        if missing:
            nav_inconsistent.append(dict(page=i, missing=missing,
                                         present=len(nav_items) - len(missing),
                                         total=len(nav_items)))
    rep['findings']['global_nav'] = nav_items
    rep['findings']['section_nav'] = sorted(
        [t for t in pos if t not in nav_items and len(set(o[0] for o in pos[t])) >= max(3, n * 0.3)])
    rep['findings']['nav_inconsistent'] = nav_inconsistent

    # ---- 4. 隐藏对象 ----
    hidden = []
    for p in slides:
        i = display_pages[p]
        x = read(z, p)
        if 'show="0"' in x:
            hidden.append(i)
    rep['findings']['hidden_slides'] = hidden

    # ---- 5. 孤儿媒体 ----
    referenced = set()
    for n in names:
        if n.endswith('.rels'):
            referenced |= set(re.findall(r'Target="\.\./media/([^"]+)"', read(z, n)))
            referenced |= set(re.findall(r'Target="media/([^"]+)"', read(z, n)))
    # 只取真正的媒体文件。ZIP 里的目录项（'ppt/media/'）不是文件，
    # 若放进来，rsplit 会得到空名字，报告里就出现"孤儿媒体 1 个 / 0.0 MB"
    # 且文件名是空字符串——PowerPoint 存盘的文件基本都带这个目录项，
    # 所以这会变成一条**每次都会出现的假警报**。
    allmedia = [n.rsplit('/', 1)[1] for n in names
                if n.startswith('ppt/media/') and not n.endswith('/')]
    orphans = [m for m in allmedia if m not in referenced]
    orphan_bytes = 0
    for m in orphans:
        try:
            orphan_bytes += z.getinfo('ppt/media/' + m).file_size
        except KeyError:
            pass
    rep['findings']['orphan_media'] = dict(count=len(orphans), mb=round(orphan_bytes / 1048576, 1),
                                           files=orphans[:20])

    # ---- 6. 逐点击步进 与 重复点击条件（双重点击 bug）----
    # 关键区分：
    #   (a) 主动画序列 mainSeq 里"每点击一次前进一档"是正常的构建式动画，
    #       不是缺陷，只作为信息统计 click_steps。
    #   (b) 真正的事故是同一个点击条件被写了两层——PowerPoint 表现为
    #       "要按两次才动"，或第一次点击空过。只对这种情况告警。
    click_steps, double_click = [], []
    for p in slides:
        i = display_pages[p]
        x = read(z, p)

        # (a) 主序列点击步数：一个顶层 <p:par> 组（其 cTn 等 delay="indefinite"）
        #     = 一步。注意 OOXML 里**没有** <p:mainSeq> 元素——主序列是
        #     <p:seq><p:cTn nodeType="mainSeq">，早期版本按 <p:mainSeq> 找，
        #     永远匹配不到，导致这一步形同虚设。
        steps = len(re.findall(
            r'<p:par><p:cTn id="\d+" fill="hold">\s*<p:stCondLst>\s*'
            r'<p:cond delay="indefinite"', x))
        if steps:
            click_steps.append(dict(page=i, steps=steps))

        # (b) 重复点击条件：一个 interactiveSeq 内 onClick 出现次数 > 1
        #     （正确结构：只有根 cTn 带 onClick，内层 effect par 用 delay）
        #     注意 nodeType="interactiveSeq" 写在内层 <p:cTn> 上，不在 <p:seq> 上；
        #     若把它写进 <p:seq ...> 的属性匹配里，这条检查会永远匹配不到（等于失效）。
        if 'interactiveSeq' in x:
            for blk in re.findall(r'<p:seq\b[^>]*>[\s\S]*?</p:seq>', x):
                if 'interactiveSeq' not in blk:
                    continue
                n_onclick = len(re.findall(r'<p:cond\s+evt="onClick"', blk))
                if n_onclick > 1:
                    double_click.append(dict(page=i, onClick=n_onclick))
    rep['findings']['click_steps'] = click_steps
    rep['findings']['double_click_risk'] = double_click
    # 向后兼容：旧字段名保留，但语义已修正为"真正的重复点击条件"
    rep['findings']['multi_click_pages'] = double_click

    # 注：孤儿动效（动效指向已删除的形状）检查**不在这里**，而在
    # Pptx.verify() 里（pptx_effects.py）。safe_write.validate() 会先跑
    # check_structure()→verify()，所以提交链路照样拦得住。刻意不重复实现：
    # 同一件事写两遍，早晚会分叉成两种判定。

    if verbose:
        print('=' * 70)
        print('FILE %s  |  %s MB  |  %d 页' % (rep['file'], rep['size_mb'], rep['slides']))
        f = rep['findings']
        print('\n[1] 疑似客户批注/占位  共 %d 处（高置信 %d）' % (
            len(f['annotations']), sum(1 for a in f['annotations'] if a['conf'] == 'high')))
        for a in f['annotations'][:40]:
            print('    [%s] P%-4d %-40s ← 「%s」' % (a['conf'], a['page'], a['text'], a['hit']))
        if len(f['annotations']) > 40:
            print('    ... 另有 %d 处' % (len(f['annotations']) - 40))
        print('\n[2] 空白页 %s' % (f['empty_pages'] or '无'))
        print('    内容过薄页 %s' % ([t['page'] for t in f['thin_pages']] or '无'))
        print('\n[3] 全局导航项 %s' % (f['global_nav'] or '未检出'))
        print('    章节指示器 %s' % (f['section_nav'] or '无'))
        print('    缺全局导航的页 %d 个' % len(f['nav_inconsistent']))
        for x in f['nav_inconsistent'][:15]:
            print('    P%-4d 缺 %d/%d: %s' % (x['page'], len(x['missing']), x['total'],
                                             '、'.join(x['missing'])))
        print('\n[4] 隐藏幻灯片 %s' % (f['hidden_slides'] or '无'))
        print('\n[5] 孤儿媒体 %d 个 / %.1f MB' % (f['orphan_media']['count'], f['orphan_media']['mb']))
        if f['orphan_media']['files']:
            print('    %s' % ', '.join(f['orphan_media']['files']))
        print('\n[6] 逐点击步进页 %s' % (
            ['P%d(%d步)' % (c['page'], c['steps']) for c in f['click_steps']] or '无'))
        print('    真正的重复点击条件 %s' % (
            ['P%d(onClick×%d)' % (c['page'], c['onClick']) for c in f['double_click_risk']] or '无'))
        print('    （孤儿动效不在本表统计范围：由 Pptx.verify() 负责，见上注释）')
        print()
    return rep


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    if len(sys.argv) < 2:
        print(__doc__); sys.exit()
    r = audit(sys.argv[1])
    if '--json' in sys.argv:
        out = sys.argv[sys.argv.index('--json') + 1]
        json.dump(r, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        print('saved', out)

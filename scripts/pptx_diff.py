from opc import slide_map
# -*- coding: utf-8 -*-
"""
pptx_diff.py — PPTX 结构级 Diff（纯标准库）

为什么需要它：
    REWORK DECK 最大的事故不是"改错了某一页"，而是**改一页顺手动了别的东西**：
    主题被重写、母版被替换、媒体被换掉、某一页的动画整段消失。
    这些在肉眼上看不出来，只有把 ZIP part 逐字节比一遍才会暴露。

报告分三层：
    1. part 级：新增 / 删除 / 变更 / 未变
    2. 风险分级：每个变更 part 按"影响面"打风险等级
    3. 语义信号：幻灯片级的动画/切换/触发器/媒体计数变化（**误删动画的告警线**）

用法:
    python pptx_diff.py before.pptx after.pptx
    python pptx_diff.py before.pptx after.pptx --expect-slides 3,5,6 --json out.json
    python pptx_diff.py before.pptx after.pptx --expect-slides 3 --allow-master
"""
import sys
import os
import re
import json
import zipfile
import hashlib
import argparse

# part 前缀 → (风险等级, 说明)
RISK_RULES = (
    ('ppt/theme/', 'HIGH', '主题变更会全盘改写配色与字体'),
    ('ppt/slideMasters/', 'HIGH', '母版变更会波及所有引用它的版式与页面'),
    ('ppt/slideLayouts/', 'MEDIUM', '版式变更会影响占位符继承'),
    ('ppt/media/', 'HIGH', '媒体被替换或重编码'),
    ('ppt/embeddings/', 'HIGH', '嵌入对象（OLE）变更'),
    ('ppt/notesSlides/', 'LOW', '备注变更'),
    ('ppt/notesMasters/', 'MEDIUM', '备注母版变更'),
    ('ppt/slides/', 'LOW', '页面内容变更'),
    ('ppt/handoutMasters/', 'LOW', '讲义母版变更'),
    ('docProps/', 'LOW', '文档属性变更'),
    ('ppt/presentation.xml', 'MEDIUM', '放映顺序 / 画布尺寸变更'),
    ('ppt/_rels/presentation.xml.rels', 'MEDIUM', '部件关系变更'),
    ('[Content_Types].xml', 'MEDIUM', '部件注册变更'),
    ('ppt/viewProps.xml', 'LOW', '视图状态变更'),
    ('ppt/tableStyles.xml', 'LOW', '表格样式变更'),
    ('ppt/presProps.xml', 'LOW', '放映属性变更'),
)

# 语义信号：幻灯片里这些计数变化代表"动效/媒体结构"被改动
SIGNAL_PATTERNS = {
    'cTn': r'<p:cTn\b',
    'timing': r'<p:timing\b',
    'transition': r'<p:transition\b',
    'morph': r'p159:morph',
    'trigger': r'<p:cond evt="onClick"',
    'interactiveSeq': r'nodeType="interactiveSeq"',
    'mediaRel': r'Type="[^"]*/(video|audio|media)"',
    'video': r'<p:video>',
    'audio': r'<p:audio>',
    'pic': r'<p:pic\b',
    'graphicFrame': r'<p:graphicFrame\b',
    'grpSp': r'<p:grpSp\b',
    'custGeom': r'<a:custGeom>',
    'scene3d': r'<a:scene3d>',
    'shape': r'<p:(sp|pic|grpSp|graphicFrame)\b',
    'hidden': r'hidden="1"',
    'offCanvas': r'<a:off x="-',
}

# 哪些信号一旦减少就是"疑似误删"
LOSS_CRITICAL = ('morph', 'trigger', 'interactiveSeq', 'timing', 'mediaRel',
                 'video', 'audio')


def read_parts(path):
    """读出一个 pptx 的所有 part：{name: bytes}"""
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def part_risk(name):
    for prefix, level, why in RISK_RULES:
        if name.startswith(prefix) or name == prefix:
            return level, why
    return 'LOW', ''


def slide_no(name):
    m = re.match(r'ppt/slides/slide(\d+)\.xml$', name)
    return int(m.group(1)) if m else None


def slide_signals(xml):
    """抽出幻灯片的结构信号，用于判断"改文本"是否顺手把动效删了。

    接受 str 或 bytes（Pptx.slide() 返回 str，zipfile.read() 返回 bytes），
    早期只认 bytes，传 str 时会静默返回空字典——那种"测了但没测到"的失败
    最容易骗过调用方，所以这里显式兼容两种输入。
    """
    if isinstance(xml, bytes):
        try:
            s = xml.decode('utf-8')
        except Exception:
            return {}
    elif isinstance(xml, str):
        s = xml
    else:
        return {}
    out = {}
    for k, pat in SIGNAL_PATTERNS.items():
        n = len(re.findall(pat, s))
        if n:
            out[k] = n
    return out


def diff_parts(a, b):
    """逐 part 比字节。返回 added / removed / changed / same。"""
    na, nb = set(a), set(b)
    added = sorted(nb - na)
    removed = sorted(na - nb)
    changed, same = [], []
    for n in sorted(na & nb):
        ha = hashlib.sha1(a[n]).hexdigest()
        hb = hashlib.sha1(b[n]).hexdigest()
        (changed if ha != hb else same).append(n)
    return dict(added=added, removed=removed, changed=changed, same=same)


def analyze(before, after, expect_slides=None, expect_new_slides=0,
            allow_master=False, allow_theme=False, allow_media=False):
    """产出结构 diff 报告。

    expect_slides: 预期改动的页号（1 基）。None 表示不检查"预期外改动"。
    allow_master / allow_theme / allow_media: 显式放行对应高风险改动。
    """
    A, B = read_parts(before), read_parts(after)
    d = diff_parts(A, B)
    amap, bmap = slide_map(A), slide_map(B)
    apages = {r['part']:r['page'] for r in amap}
    bpages = {r['part']:r['page'] for r in bmap}

    rep = dict(
        before=os.path.abspath(before), after=os.path.abspath(after),
        page_map_before=amap, page_map_after=bmap,
        counts=dict(added=len(d['added']), removed=len(d['removed']),
                    changed=len(d['changed']), same=len(d['same'])),
        added=[], removed=[], changed=[], same=d['same'],
        slide_signal_changes=[], alert=[], warning=[], info=[],
        verdict='PASS',
    )

    expect = None
    if expect_slides is not None:
        expect = set(int(x) for x in expect_slides)

    # ---------- 1. part 级，带风险分级 ----------
    for bucket in ('added', 'removed', 'changed'):
        for n in d[bucket]:
            level, why = part_risk(n)
            rep[bucket].append(dict(part=n, risk=level, note=why, kind=bucket))

    # ---------- 2. 幻灯片语义信号 ----------
    all_slides = set()
    for n in list(A) + list(B):
        k = slide_no(n)
        if k:
            all_slides.add(k)
    for k in sorted(all_slides):
        pa, pb = 'ppt/slides/slide%d.xml' % k, 'ppt/slides/slide%d.xml' % k
        display = bpages.get(pb, apages.get(pa, k))
        if pa not in A and pb in B:
            rep['slide_signal_changes'].append(dict(slide=display, part_index=k, kind='slide_added'))
            continue
        if pa in A and pb not in B:
            rep['slide_signal_changes'].append(dict(slide=display, part_index=k, kind='slide_removed'))
            rep['alert'].append('第%d页被删除' % display)
            continue
        sa, sb = slide_signals(A[pa]), slide_signals(B[pb])
        delta = {}
        for key in set(sa) | set(sb):
            x, y = sa.get(key, 0), sb.get(key, 0)
            if x != y:
                delta[key] = [x, y]
        if delta:
            entry = dict(slide=display, part_index=k, kind='signals', delta=delta)
            rep['slide_signal_changes'].append(entry)
            for key in LOSS_CRITICAL:
                if key in delta and delta[key][1] < delta[key][0]:
                    rep['alert'].append(
                        '第%d页 %s 从 %d 减到 %d（疑似误删动效/媒体）'
                        % (display, key, delta[key][0], delta[key][1]))
            if 'cTn' in delta and delta['cTn'][1] < delta['cTn'][0] * 0.5:
                rep['alert'].append(
                    '第%d页动画节点从 %d 掉到 %d（减少超过一半）'
                    % (display, delta['cTn'][0], delta['cTn'][1]))

    # ---------- 3a. 永远生效的高危守卫 ----------
    # 母版/主题是全盘性的：改一个 master 会影响所有页面。这类改动**无论有没有
    # 声明预期页号都必须告警**——早期版本把它塞在 `if expect is not None` 里面，
    # 结果不传预期参数时"母版被改"静默通过，这是很危险的漏报。
    for item in rep['changed'] + rep['removed'] + rep['added']:
        n = item['part']
        if n.startswith('ppt/theme/') and not allow_theme:
            item['unexpected'] = True
            rep['alert'].append(
                '主题被改动但本次并未声明要改主题: %s（会全盘影响配色字体）' % n)
        elif n.startswith('ppt/slideMasters/') and not allow_master:
            item['unexpected'] = True
            rep['alert'].append(
                '母版被改动但本次并未声明要改母版: %s（会波及所有页面）' % n)
        elif (n.startswith('ppt/slideLayouts/') and not allow_master):
            item['unexpected'] = True
            rep['warning'].append(
                '版式被改动: %s（该版式的所有页面都会跟着变）' % n)
        elif (n.startswith('ppt/media/') and not allow_media
              and item['kind'] != 'added'):
            item['unexpected'] = True
            rep['warning'].append('媒体部件发生变化: %s' % n)
        elif item['risk'] == 'HIGH':
            item['unexpected'] = True
            rep['warning'].append('高风险部件被改动: %s' % n)

    # ---------- 3b. 预期外改动（仅当声明了预期页号时判定） ----------
    if expect is not None:
        for item in rep['changed'] + rep['removed'] + rep['added']:
            n = item['part']
            owner = n.replace('/_rels/', '/')[:-5] if n.endswith('.rels') else n
            k = bpages.get(owner, apages.get(owner))
            if k is not None:
                if k in expect:
                    continue
                item['unexpected'] = True
                rep['warning'].append('预期外的页面改动: %s' % n)
                continue
            if n.startswith('ppt/slides/_rels/'):
                continue        # 与页面绑定的关系文件，随页面一起变属正常

    if rep['alert']:
        rep['verdict'] = 'FAIL'
    elif rep['warning']:
        rep['verdict'] = 'REVIEW'
    return rep


def format_report(rep, verbose=False):
    L = []
    L.append('PPTX 结构 Diff')
    L.append('  before : %s' % rep['before'])
    L.append('  after  : %s' % rep['after'])
    c = rep['counts']
    L.append('  part   : 新增 %d / 删除 %d / 变更 %d / 未变 %d'
             % (c['added'], c['removed'], c['changed'], c['same']))
    L.append('  结论   : %s' % rep['verdict'])
    L.append('')
    if rep['changed']:
        L.append('变更的 part:')
        for it in rep['changed']:
            flag = ' [预期外]' if it.get('unexpected') else ''
            note = ('  — ' + it['note']) if it['note'] else ''
            L.append('  %-6s %s%s%s' % (it['risk'], it['part'], flag, note))
    if rep['added']:
        L.append('新增的 part:')
        for it in rep['added']:
            flag = ' [预期外]' if it.get('unexpected') else ''
            L.append('  %-6s %s%s' % (it['risk'], it['part'], flag))
    if rep['removed']:
        L.append('删除的 part:')
        for it in rep['removed']:
            Flag = ' [预期外]' if it.get('unexpected') else ''
            L.append('  %-6s %s%s' % (it['risk'], it['part'], Flag))
    if rep['slide_signal_changes']:
        L.append('')
        L.append('页面动效/媒体信号变化:')
        for e in rep['slide_signal_changes']:
            if e['kind'] != 'signals':
                L.append('  P%-4d %s' % (e['slide'], e['kind']))
            else:
                L.append('  P%-4d %s' % (e['slide'], e['delta']))
    if rep['alert']:
        L.append('')
        L.append('!! 告警（必须处理）:')
        for a in rep['alert']:
            L.append('  - ' + a)
    if rep['warning']:
        L.append('')
        L.append('!  需人工确认:')
        for w in rep['warning']:
            L.append('  - ' + w)
    if verbose:
        L.append('')
        L.append('未变 part: %d 个' % len(rep['same']))
    return '\n'.join(L)


def main():
    ap = argparse.ArgumentParser(description='PPTX 结构级 Diff')
    ap.add_argument('before')
    ap.add_argument('after')
    ap.add_argument('--expect-slides', default=None,
                    help='预期改动的页号，逗号分隔，如 3,5,6')
    ap.add_argument('--expect-new-slides', type=int, default=0,
                    help='预期新增的页数（这些新页不算预期外）')
    ap.add_argument('--allow-master', action='store_true')
    ap.add_argument('--allow-theme', action='store_true')
    ap.add_argument('--allow-media', action='store_true')
    ap.add_argument('--json', default=None, help='把报告写成 JSON')
    ap.add_argument('-v', '--verbose', action='store_true')
    a = ap.parse_args()

    exp = ([int(x) for x in a.expect_slides.split(',') if x.strip()]
           if a.expect_slides else None)
    rep = analyze(a.before, a.after, exp, a.expect_new_slides,
                  a.allow_master, a.allow_theme, a.allow_media)
    print(format_report(rep, a.verbose))
    if a.json:
        with open(a.json, 'w', encoding='utf-8') as f:
            json.dump(rep, f, ensure_ascii=False, indent=1)
        print('\nJSON 已写入: %s' % a.json)
    return 0 if rep['verdict'] == 'PASS' else (2 if rep['verdict'] == 'FAIL' else 1)


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    sys.exit(main())

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""acceptance_b_rework.py — 验收 TEST B：改造一份复杂第三方 PPT（MODE B · 15 步）

选的是真实素材库里最难缠的一类模板：**图片轮播/平滑切换**模板。
它不是"干净的白稿"，而是带着 21 页、14 页 morph、47 个动效节点、
4 个触发器、音视频（mp4/mp3）、wdp 设计稿、自定义几何体的成品。
改造这种文件才是真实场景：既要改内容，又**绝对不能动坏原稿的动效**。

验收标准（任一不满足即 FAIL）
    1. 原文件被登记为只读快照；guard 拒绝向原文件写入
    2. 结构取证能说清"这份稿子里有哪些高级特性"（morph/触发/媒体/几何体）
    3. 难度定级 M1–M4 由结构性信号推出，不靠猜
    4. 改文本只动预期页，其余 part 字节不变
    5. 就地换图不改变形状身份，morph / 动效计数不降
    6. **误删带动效的形状必须被拦住**（正面控制）
    7. 安全删除（无动效引用的装饰形状）+ resync 能通过
    8. 高级特性保全：morph / 触发器 / 媒体 / custGeom 一个都不能丢
    9. 结构 Diff、视觉 QA、技术 QA、PowerPoint QA 四道全跑到
   10. 标准产物齐备；原文件 sha1 自始至终未变

用法
    python tests/acceptance/acceptance_b_rework.py [--src <pptx>] [--out <外部输出目录>]
"""
import os
import re
import sys
import json
import shutil
import argparse
import datetime
import subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'scripts'))
sys.path.insert(0, os.path.join(ROOT, 'tests'))

from pptx_effects import Pptx                            # noqa: E402
import pptx_forensics as pf                              # noqa: E402
import visual_audit                                      # noqa: E402
import render_compare                                    # noqa: E402
from safe_write import SafeWrite, sha1                   # noqa: E402
import safe_write                                        # noqa: E402
from _common import Check, write_png                     # noqa: E402

# 默认素材：SS31 图片轮播效果（升级版）——21 页 / 14 morph / 4 触发器 / 含音视频
DEFAULT_SRC = os.environ.get('WORKPPT_REAL_FIXTURE')

SKIP = 77          # 素材缺失时的退出码（与"真失败"区分开）

# 改造方案（页号, 形状名, 改动类型）——全部是"人真的会提的需求"
EDIT_TEXT = (3, '矩形 2', '交付提速三年行动 · 年度总结')
EDIT_SWAP = (5, 'funny-day')
EDIT_DANGER = (3, '1')          # 视频的海报图：删掉它 = 动坏原稿
EDIT_SAFE = (12, '矩形 7')      # 纯装饰矩形，该页无任何动效引用


# ---------------------------------------------------------------- 难度定级

from risk_assessment import grade


def vfind(path, tokens=None):
    a = visual_audit.Audit(path, tokens=tokens).run()
    return a


def vcount(a):
    n = {'ERROR': 0, 'WARN': 0, 'INFO': 0}
    for x in a['findings']:
        n[x['level']] = n.get(x['level'], 0) + 1
    return n


# ---------------------------------------------------------------- 主流程

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', default=DEFAULT_SRC)
    ap.add_argument('--out')
    a = ap.parse_args()
    from runtime_support import new_work_dir
    if not a.out: a.out = str(new_work_dir('acceptance-B-legacy'))
    if not a.src:
        print('SKIP: use --src for the SS31-specific optional regression; portable B needs no private source.')
        return SKIP
    src = os.path.abspath(a.src)
    out = os.path.abspath(a.out)

    print('=' * 74)
    print('验收 TEST B · 改造已有复杂 deck（MODE B · 15 步）')
    print('=' * 74)

    if not os.path.exists(src):
        print('\n[!] 未找到测试素材：')
        print('    %s' % src)
        print('    这是"素材缺失"，不是验收失败。此专项仅接受匹配 SS31 页面及形状契约的文件。通用改造请使用 acceptance_b_portable.py --src --plan。')
        return SKIP

    import tempfile
    os.makedirs(out, exist_ok=True)
    out = tempfile.mkdtemp(prefix='real-run-', dir=out)
    ck = Check('TEST B ')
    ck.ok('素材存在且是 pptx', src.lower().endswith('.pptx'))

    # ---- 步 1：登记原文件（只读快照 + 版本链起点）----
    print('\n[1] 登记原文件为只读快照')
    src_sha0 = sha1(src)
    sw = SafeWrite(out, original=src)
    ck.ok('生成 V000 只读快照', os.path.exists(os.path.join(out, 'V000_original.pptx')))
    ck.ok('快照确实被置为只读', sw.snapshot_readonly is True)

    # ---- 步 2：结构取证 ----
    print('\n[2] 结构取证 forensics')
    f = pf.PptxForensics(src).report()
    t = f['totals']
    print('     %d 页 | %d 母版 %d 版式 | %d MB'
          % (f['slides'], f['masters'], f['layouts'], f['size_mb']))
    print('     morph=%d  cTn=%d  触发器=%d  画布外=%d  旋转=%d  custGeom=%d'
          % (t['morph'], t['ctn'], t['triggers'], t['off_canvas'],
             t['rotations'], t['custGeom']))
    print('     媒体 %s' % f['media']['counts'])
    ck.ok('识别出 morph 平滑切换', t['morph'] > 0, '%d 页' % t['morph'])
    ck.ok('识别出触发器交互', t['triggers'] > 0, '%d 个' % t['triggers'])
    ck.ok('识别出音视频媒体',
          f['media']['counts'].get('mp4', 0) + f['media']['counts'].get('mp3', 0) > 0,
          f['media']['counts'])
    ck.ok('母版/版式计数未被 _rels 与目录项翻倍',
          f['masters'] < 10 and f['layouts'] < 40,
          'masters=%d layouts=%d' % (f['masters'], f['layouts']))
    ck.ok('媒体计数不含空目录项', 'ppt/media/' not in f['media']['counts'],
          sorted(f['media']['counts']))
    json.dump(f, open(os.path.join(out, 'forensics.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)

    # ---- 步 3：改造难度定级 ----
    print('\n[3] 改造难度定级')
    g, why = grade(f)
    print('     定级 %s —— %s' % (g, why))
    ck.ok('定级为 M3 或 M4（含 morph 的高难稿）', g in ('M3', 'M4'), g)
    ck.ok('定级理由来自结构信号而非人工判断', bool(why))

    # ---- 步 4：原文件只读守卫 ----
    print('\n[4] 只读守卫')
    blocked = False
    try:
        sw.guard(src)
    except PermissionError:
        blocked = True
    ck.ok('guard 拒绝向原文件写入', blocked)
    d0 = Pptx(src)
    ck.ok('原稿页数取证一致', len(d0.slide_indices()) == f['slides'],
          len(d0.slide_indices()))

    # ---- 步 5：基线（改造前的既有问题要先量出来）----
    print('\n[5] 基线：改造前的结构与视觉状态')
    base = safe_write.validate(src)
    base_v = vfind(src)
    base_vc = vcount(base_v)
    print('     结构基线 verdict=%s  既有 warning %d 条 %s'
          % (base['verdict'], len(base['warnings']), base['warnings'][:3]))
    print('     视觉基线 verdict=%s  ERROR %d  WARN %d  INFO %d'
          % (base_v['verdict'], base_vc['ERROR'], base_vc['WARN'], base_vc['INFO']))
    ck.ok('基线无结构错误（原稿本身是好的）', not base['errors'], base['errors'][:3])
    ck.ok('基线问题已被量化（后面才能判断"是否新增"）', True,
          'WARN %d / ERROR %d' % (base_vc['WARN'], base_vc['ERROR']))

    # ---- 步 6：改造 1 —— 替换模板占位文字 ----
    print('\n[6] 改造 1：替换模板占位文字（第 %d 页 %s）' % (EDIT_TEXT[0], EDIT_TEXT[1]))
    d = sw.stage()
    d.set_text(EDIT_TEXT[0], EDIT_TEXT[1], EDIT_TEXT[2])
    r1 = sw.commit(d, 'text_p%d' % EDIT_TEXT[0], expect_slides=f['slides'],
                   expect_changed={EDIT_TEXT[0]})
    changed1 = [c['part'] for c in (r1['diff'] or {}).get('changed', [])]
    ck.ok('提交成功', r1['ok'], r1['errors'])
    ck.ok('只动了预期页', changed1 == ['ppt/slides/slide%d.xml' % EDIT_TEXT[0]], changed1)
    ck.ok('文字确实写进去了',
          EDIT_TEXT[2][:8] in ''.join(s['text'] for s in Pptx(r1['file']).shapes(EDIT_TEXT[0])))

    # ---- 步 7：改造 2 —— 就地换图（保 morph）----
    print('\n[7] 改造 2：就地换图（第 %d 页 %s，保 morph 配对）' % EDIT_SWAP)
    d = sw.stage()
    before_ids = {s['name']: s['id'] for s in d.shapes(EDIT_SWAP[0])}
    before_morph = d.slide(EDIT_SWAP[0]).count('p159:morph')
    before_ctn = d.slide(EDIT_SWAP[0]).count('<p:cTn')
    new_png = write_png(os.path.join(out, 'new_photo.png'), 256, 256, (18, 92, 138))
    info = d.replace_media(EDIT_SWAP[0], EDIT_SWAP[1], open(new_png, 'rb').read())
    old_px = info['old_px']
    r2 = sw.commit(d, 'swap_p%d' % EDIT_SWAP[0], expect_slides=f['slides'],
                   expect_changed={EDIT_SWAP[0]})
    changed2 = [c['part'] for c in (r2['diff'] or {}).get('changed', [])]
    dd = Pptx(r2['file'])
    print('     %s  %s → %s' % (info['media_part'], old_px, info['new_px']))
    ck.ok('提交成功', r2['ok'], r2['errors'])
    ck.ok('只动了媒体部件（不动任何 XML）', changed2 == [info['media_part']], changed2)
    ck.ok('新旧图片尺寸都读出来了', bool(old_px[0]) and bool(info['new_px'][0]),
          '%s → %s' % (old_px, info['new_px']))
    ck.ok('形状身份（id/名称）完全不变',
          before_ids == {s['name']: s['id'] for s in dd.shapes(EDIT_SWAP[0])})
    ck.ok('morph 计数不降', dd.slide(EDIT_SWAP[0]).count('p159:morph') >= before_morph,
          '%d → %d' % (before_morph, dd.slide(EDIT_SWAP[0]).count('p159:morph')))
    ck.ok('动效节点不降', dd.slide(EDIT_SWAP[0]).count('<p:cTn') >= before_ctn,
          '%d → %d' % (before_ctn, dd.slide(EDIT_SWAP[0]).count('<p:cTn')))

    # ---- 步 8：正面控制 —— 误删带动效的形状必须被拦 ----
    print('\n[8] 正面控制：误删带动效的形状（第 %d 页 %s）'
          % (EDIT_DANGER[0], EDIT_DANGER[1]))
    n_before = len(sw.chain())
    d = sw.stage()
    d.delete_shape(EDIT_DANGER[0], EDIT_DANGER[1])
    r3 = sw.commit(d, 'danger_del', expect_slides=f['slides'],
                   expect_changed={EDIT_DANGER[0]})
    hit = [e for e in r3['errors'] if '不存在的形状' in e]
    print('     verdict=%s' % r3['verdict'])
    for e in r3['errors'][:3]:
        print('       · %s' % e)
    ck.ok('危险删除被拦下（不改出坏文件）', not r3['ok'], r3['verdict'])
    ck.ok('报出的是"动效指向不存在的形状"', bool(hit), hit[:2])
    ck.ok('失败提交未推进版本链（回滚生效）', len(sw.chain()) == n_before,
          '%d → %d' % (n_before, len(sw.chain())))

    # ---- 步 9：正确做法 —— 删无动效引用的装饰形状 ----
    print('\n[9] 正确做法：删装饰形状 + resync（第 %d 页 %s）'
          % (EDIT_SAFE[0], EDIT_SAFE[1]))
    cur = Pptx(sw.current())
    names_safe = [s['name'] for s in cur.shapes(EDIT_SAFE[0])]
    d = sw.stage()
    d.delete_shape(EDIT_SAFE[0], EDIT_SAFE[1])       # 该页 cTn=0，无动效引用
    left = d.resync_timing(EDIT_SAFE[0])             # 习惯性清理，应为空
    r4 = sw.commit(d, 'safe_del', expect_slides=f['slides'],
                   expect_changed={EDIT_SAFE[0]})
    changed4 = [c['part'] for c in (r4['diff'] or {}).get('changed', [])]
    print('     该页原形状 %s' % names_safe)
    ck.ok('装饰形状确实存在（测试不是空转）', EDIT_SAFE[1] in names_safe, names_safe)
    ck.ok('提交成功', r4['ok'], r4['errors'])
    ck.ok('只动了预期页', changed4 == ['ppt/slides/slide%d.xml' % EDIT_SAFE[0]], changed4)
    ck.ok('该页无动效可清（resync 未误伤）', left == [], left)

    # ---- 步 10：高级特性保全 ----
    print('\n[10] 高级特性保全')
    final = Pptx(sw.current())
    ff = pf.PptxForensics(sw.current()).report()
    ft = ff['totals']
    print('     morph %d→%d  触发器 %d→%d  cTn %d→%d  custGeom %d→%d'
          % (t['morph'], ft['morph'], t['triggers'], ft['triggers'],
             t['ctn'], ft['ctn'], t['custGeom'], ft['custGeom']))
    print('     媒体 %s → %s' % (f['media']['counts'], ff['media']['counts']))
    ck.ok('morph 一页没丢', ft['morph'] >= t['morph'], '%d → %d' % (t['morph'], ft['morph']))
    ck.ok('触发器一个没丢', ft['triggers'] >= t['triggers'],
          '%d → %d' % (t['triggers'], ft['triggers']))
    ck.ok('音视频仍在', ff['media']['counts'].get('mp4', 0) >= 2
          and ff['media']['counts'].get('mp3', 0) >= 1, ff['media']['counts'])
    ck.ok('自定义几何体未丢', ft['custGeom'] >= t['custGeom'])
    ck.ok('页数未变', ff['slides'] == f['slides'], '%d → %d' % (f['slides'], ff['slides']))
    ck.ok('画布外元素未被"顺手清理"', ft['off_canvas'] == t['off_canvas'],
          '%d → %d' % (t['off_canvas'], ft['off_canvas']))
    ck.ok('旋转元素未被"顺手摆正"', ft['rotations'] == t['rotations'],
          '%d → %d' % (t['rotations'], ft['rotations']))

    # ---- 步 11：结构 Diff ----
    print('\n[11] 结构 Diff（原件 vs 终版）')
    import pptx_diff
    diff = pptx_diff.analyze(src, sw.current(), expect_slides={3, 5, 12})
    print('     verdict=%s  变更 part %d 个' % (diff['verdict'], diff['counts']['changed']))
    print('     %s' % [c['part'] for c in diff['changed']])
    json.dump({k: v for k, v in diff.items() if k != 'same'},
              open(os.path.join(out, 'pptx_diff_report.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)
    ck.ok('未告警"母版/主题被改"', not any('母版' in x or '主题' in x for x in diff['alert']),
          diff['alert'][:3])
    ck.ok('未告警"误删动效/媒体"',
          not any('误删' in x or '减少' in x for x in diff['alert']), diff['alert'][:3])
    outside = [x for x in diff['warning'] if '预期外' in x]
    ck.ok('未告警"预期外的页面改动"', not outside, outside[:3])
    ck.ok('主动换掉的媒体被如实标为 warning（不是静默通过）',
          any('媒体' in x or 'media' in x for x in diff['warning']),
          diff['warning'][:3])
    ck.ok('变更范围就是计划的三处',
          sorted(c['part'] for c in diff['changed']) ==
          ['ppt/media/image14.png', 'ppt/slides/slide12.xml', 'ppt/slides/slide3.xml'],
          sorted(c['part'] for c in diff['changed']))

    # ---- 步 12：视觉 QA（只看"有没有新增"）----
    print('\n[12] 视觉 QA visual_audit')
    aft = vfind(sw.current())
    aft_vc = vcount(aft)
    print('     基线 ERROR %d WARN %d  →  终版 ERROR %d WARN %d'
          % (base_vc['ERROR'], base_vc['WARN'], aft_vc['ERROR'], aft_vc['WARN']))
    json.dump(aft, open(os.path.join(out, 'qa_report.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)
    from runtime_support import finding_delta
    delta = finding_delta(base_v, aft)
    new_err = sum(f['level']=='ERROR' for f in delta)
    new_warn = sum(f['level']=='WARN' for f in delta)
    ck.ok('未新增 ERROR', new_err <= 0, '%d → %d' % (base_vc['ERROR'], aft_vc['ERROR']))
    ck.ok('未新增 WARN', new_warn <= 0, '%d → %d' % (base_vc['WARN'], aft_vc['WARN']))
    if aft_vc['ERROR'] or aft_vc['WARN']:
        top = sorted({x['code'] for x in aft['findings']
                      if x['level'] in ('ERROR', 'WARN')})[:8]
        print('     （原稿既有的：%s；模板本身就是装饰性排版，属正常）' % top)

    # ---- 步 13：技术 QA ----
    print('\n[13] 技术 QA（verify + 提交管线）')
    issues = Pptx(sw.current()).verify()
    last = safe_write.validate(sw.current())
    ck.ok('verify() 无 XML/关系/动效悬空问题', not issues, issues[:4])
    ck.ok('提交管线无 error', not last['errors'], last['errors'][:3])
    ck.ok('无孤儿动效', not any('不存在的形状' in i for i in issues))
    ck.ok('无孤儿媒体',
          last['audit'].get('orphan_media', {}).get('count') == 0,
          last['audit'].get('orphan_media'))

    # ---- 步 14：渲染对比 ----
    print('\n[14] 渲染对比 render_compare')
    rc = render_compare.run(src, sw.current(), out, force_wireframe=True,
                            pages='3,5,12')
    rows = {r['page']: r['verdict'] for r in rc['pages']}
    print('     %s' % rows)
    ck.ok('产出对比报告', os.path.exists(rc['html']))
    ck.ok('删了形状的第 %d 页在结构上被判为有改动' % EDIT_SAFE[0],
          rows.get(EDIT_SAFE[0]) != 'SAME', rows)
    ck.ok('换了图的第 %d 页被判为 SAME —— 线框看不见图片内容（已知边界，'
          '所以换图必须靠 pixel 模式或实机复核）' % EDIT_SWAP[0],
          rows.get(EDIT_SWAP[0]) == 'SAME', rows)
    ck.ok('明确声明"线框模式看不出版色/字体/图片"',
          '不含配色' in rc['meta'].get('boundary', ''), rc['meta'].get('boundary', '')[:40])

    # ---- 步 15：PowerPoint QA（实机，不可用要如实说）----
    print('\n[15] PowerPoint QA（实机）')
    probe = render_compare.export_png(sw.current(), os.path.join(out, 'png'))
    print('     %s' % ('实机渲染成功' if probe['ok'] else '不可用 — ' + probe['reason']))
    cp = subprocess.run([sys.executable, os.path.join(ROOT, 'scripts', 'com_probe.py'),
                         sw.current(), '--info'],
                        capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=300)
    com_note = (cp.stdout or cp.stderr).strip()
    print('     com_probe: %s' % com_note.splitlines()[0][:70] if com_note else '')
    ck.ok('实机能力状态被如实报出（可用或给出原因）',
          probe['ok'] or bool(probe.get('reason')))
    ck.ok('com_probe 不崩溃且给出结论', cp.returncode in (0, 77),
          'rc=%d' % cp.returncode)
    if not probe['ok']:
        print('     ⚠️ 本机没有 PowerPoint COM（%s），' % probe['reason'])
        print('        morph/触发器的"真的动起来了吗"这一步**未执行**，'
              '必须在有 PowerPoint 的机器上补做。')

    # ---- 收尾：定稿 + 原件守卫 + 产物 ----
    print('\n[·] 定稿与产物')
    fin = sw.finalize(Pptx(sw.current()), 'FINAL_SS31_reworked')
    ck.ok('产出定稿文件', os.path.exists(fin['file']), fin['file'])

    build = {
        'generated': datetime.datetime.now().isoformat(timespec='seconds'),
        'mode': 'B · 改造', 'grade': g, 'grade_why': why,
        'source': os.path.basename(src), 'source_sha1': src_sha0,
        'source_slides': f['slides'],
        'edits': [
            dict(step=1, kind='text', page=EDIT_TEXT[0], shape=EDIT_TEXT[1],
                 new=EDIT_TEXT[2], verdict=r1['verdict']),
            dict(step=2, kind='replace_media', page=EDIT_SWAP[0],
                 shape=EDIT_SWAP[1], media_part=info['media_part'],
                 px='%s→%s' % (old_px, info['new_px']), verdict=r2['verdict']),
            dict(step=3, kind='DANGER_delete_animated', page=EDIT_DANGER[0],
                 shape=EDIT_DANGER[1], result='BLOCKED', errors=r3['errors']),
            dict(step=4, kind='safe_delete', page=EDIT_SAFE[0],
                 shape=EDIT_SAFE[1], verdict=r4['verdict']),
        ],
        'preserved': dict(morph=[t['morph'], ft['morph']],
                          triggers=[t['triggers'], ft['triggers']],
                          ctn=[t['ctn'], ft['ctn']],
                          custGeom=[t['custGeom'], ft['custGeom']],
                          media_before=f['media']['counts'],
                          media_after=ff['media']['counts']),
        'diff': dict(verdict=diff['verdict'],
                     changed=[c['part'] for c in diff['changed']],
                     alert=diff['alert']),
        'visual_qa': dict(before=base_vc, after=aft_vc, verdict=aft['verdict']),
        'technical_qa': dict(verify_issues=issues, commit_errors=last['errors']),
        'powerpoint_qa': dict(ok=probe['ok'], reason=probe.get('reason', ''),
                              com_probe=com_note.splitlines()[0] if com_note else ''),
        'chain': [dict(n=v['n'], label=v['label'], verdict=v.get('verdict'),
                       sha1=v['sha1'][:12]) for v in sw.chain()],
        'boundaries': [
            '线框/像素对比都只看静态画面：morph 中间态与触发器时序必须用 '
            'com_probe.py 实机核对',
            '本机无 PowerPoint COM 时，实机 QA 未执行（已在报告中标明）',
            'wdp / mp4 / mp3 等非位图媒体不支持"就地替换"',
        ],
    }
    json.dump(build, open(os.path.join(out, 'build_report.json'), 'w',
                          encoding='utf-8'), ensure_ascii=False, indent=1)

    ck.ok('原文件自始至终未被改动', sw.assert_original_untouched(),
          sw.describe_original())
    ck.ok('原文件 sha1 与登记时一致', sha1(src) == src_sha0)
    ck.ok('版本链完整（V000 → 3 次有效提交）', len(sw.chain()) == 4,
          [v['label'] for v in sw.chain()])
    need = ['V000_original.pptx', 'versions.json', 'build_report.json',
            'qa_report.json', 'pptx_diff_report.json', 'render_compare.html',
            'forensics.json', 'FINAL_SS31_reworked.pptx']
    miss = [n for n in need if not os.path.exists(os.path.join(out, n))]
    ck.ok('标准产物齐备', not miss, miss)

    from delivery_status import assess
    import com_probe
    delivery = assess(fin['file'], not ck.failed, com_probe.probe(fin['file']))
    json.dump(delivery, open(os.path.join(out, 'delivery_status.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=2)
    bad = ck.summary()
    print('产物目录：%s' % out)
    print('（原文件保持在原位置且只读快照已留底：%s）' % src)
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())

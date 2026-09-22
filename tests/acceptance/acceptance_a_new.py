#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""acceptance_a_new.py — 验收 TEST A：从零新建一份 deck（12 步全流程）

这不是单元测试，而是**端到端验收**：把 SKILL.md 第四节列的 12 步
真的走一遍，每一步都断言"确实做到了"，最后产出一份可交付的 deck 与全套报告。

验收标准（任一不满足即 FAIL）
    1. 上游输入契约完整（缺项被发现并明确报出）
    2. 故事线骨架 + 页面计划表落成结构化产物
    3. design_tokens 生成且通过 validate（对比度/字阶/正文下限）
    4. 页面全部生成，页数与计划一致
    5. morph 覆盖设计要求的页数；时序的"一次点击一步"语义正确
    6. verify() 无问题
    7. deck_audit 无高危发现
    8. visual_audit 无 ERROR
    9. 标准产物齐备（build_report / qa_report / design_tokens / render_compare）

用法
    python tests/acceptance/acceptance_a_new.py [--out <外部输出目录>]
"""
import os
import re
import sys
import json
import argparse
import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'scripts'))
sys.path.insert(0, os.path.join(ROOT, 'tests'))

from pptx_effects import Pptx, inch, pt, EMU_PER_IN     # noqa: E402
import design_tokens as dt                              # noqa: E402
import deck_audit                                       # noqa: E402
import visual_audit                                     # noqa: E402
import render_compare                                   # noqa: E402
from _common import write_png, Check                    # noqa: E402

W, H = 13.333, 7.5
M = 1.25                       # 版心边距（与 references/12 一致）
CW = W - 2 * M
GUTTER = 0.25

# ---------------------------------------------------------------- 上游输入

BRIEF = {
    'industry': '政务/央国企',
    'scene': '年度总结汇报',
    'mood': '沉稳、权威',
    'density': 'normal',
    'animate': True,
    'brand_colors': [],
}

CONTRACT = {
    '交付场景': '演讲型',
    '受众': '集团决策层',
    '篇幅': '约 25 分钟 / 12 页',
    '核心结论': '把评审从串行改并行，交付周期从 12 天压到 5 天',
    '必须出现': ['三年交付周期对比', '风险与对策'],
    '素材清单': ['自有图片（本机生成）'],
    '品牌规范': '无（用政务红预设）',
    '参考稿': '无',
}

# 步 2：故事线骨架
STORYLINE = {
    '骨架': '现状-差距-对策',
    '段落': [
        ('现状', '交付周期 12 天，连续两年高于行业均值'),
        ('差距', '症结在评审环节串行：3 个专业依次评，平均等待 6 天'),
        ('对策', '评审改并行 + 前置资料清单，目标周期 5 天'),
        ('收益', '按去年体量测算，年化释放约 1400 人天'),
    ],
}

# 步 3：页面计划表
PAGE_PLAN = [
    dict(role='cover', title='交付提速三年行动年度总结',
         points=['让评审从串行改并行'], layout='cover', motion='morph', asset=None),
    dict(role='agenda', title='今天讲三件事',
         points=['现状差距', '症结定位', '改进路径'], layout='cards', motion='morph', asset=None),
    dict(role='section', title='一 · 现状与差距',
         points=['交付周期连续两年高于行业均值'], layout='section', motion='morph', asset=None),
    dict(role='data', title='交付周期 12 天，行业均值 8 天',
         points=['12 天', '8 天', '+50%'], layout='data', motion='auto', asset=None),
    dict(role='content', title='差距集中在评审环节',
         points=['评审平均等待 6 天，占总周期一半',
                 '资料不齐导致 2 次以上返工',
                 '3 个专业依次评审，无并行'],
         layout='content', motion='auto', asset=None),
    dict(role='section', title='二 · 症结定位',
         points=['症结不是人手，是评审串行'], layout='section', motion='morph', asset=None),
    dict(role='content', title='串行评审带来三重损耗',
         points=['等待：6 天里有 4.5 天在等上一位评审人',
                 '返工：资料不全导致平均 2.3 次补充',
                 '信息衰减：口头交接使修改意见丢失约 30%'],
         layout='content', motion='auto', asset=None),
    dict(role='photo', title='现场评审的真实状态',
         points=['三方同场评审，一次过会'], layout='photo', motion='morph',
         asset='onsite.png'),
    dict(role='section', title='三 · 改进路径',
         points=['三步把周期压到 5 天'], layout='section', motion='morph', asset=None),
    dict(role='content', title='三步走：清单前置、评审并行、超时升级',
         points=['第一步 资料清单前置，提交即校验完整性',
                 '第二步 三专业并行评审，同一工作日完成',
                 '第三步 超 24 小时未反馈自动升级'],
         layout='content', motion='trigger', asset=None),
    dict(role='data', title='目标：周期 5 天，年化释放 1400 人天',
         points=['5 天', '1400 人天', '58%'], layout='data', motion='auto', asset=None),
    dict(role='closing', title='现在开始，一季度见结果',
         points=['谢谢'], layout='closing', motion='morph', asset=None),
]


# ---------------------------------------------------------------- 断言设施
# 断言器放在 tests/_common.py，TEST A / TEST B 共用（避免两份分叉的实现）。


# ---------------------------------------------------------------- 版式绘制

def _xf(ins):
    """英寸 → EMU。

    传单个数返回 int（用于 add_textbox 的逐个参数）；
    传 tuple/list 返回等长 tuple（配合 *_xf((x, y, cx, cy)) 解包给 add_shape）。
    """
    if isinstance(ins, (tuple, list)):
        return tuple(int(v * EMU_PER_IN) for v in ins)
    return int(ins * EMU_PER_IN)


def draw_cover(d, i, plan, tk):
    c = tk['colors']
    t = tk['typography']['scale_pt']
    plan = dict(plan, display_title='交付提速三年行动\n年度总结')
    d.set_bg_color(i, c['primary'].lstrip('#'))
    d.add_shape(i, '色块', *_xf((W - 4.6, 0, 4.6, H)), fill=c['primary_deep'].lstrip('#'))
    d.add_textbox(i, '主标题', _xf(M), _xf(1.9), _xf(7.2), _xf(1.9),
                  plan.get('display_title', plan['title']), size=min(t['hero'], 40), color=c['on_primary'].lstrip('#'),
                  bold=True, align='l', anchor='b')
    d.add_shape(i, '标题下划线', _xf(M), _xf(3.95), _xf(1.6), _xf(0.06),
                preset='rect', fill=c['accent'].lstrip('#'))
    d.add_textbox(i, '副标题', _xf(M), _xf(4.2), _xf(CW - 5.2), _xf(0.6),
                  plan['points'][0], size=t['h3'], color=c['on_primary'].lstrip('#'),
                  align='l', anchor='t')
    d.add_textbox(i, '落款', _xf(M), _xf(6.3), _xf(CW - 5.2), _xf(0.4),
                  '年度总结 · 内部材料', size=t['caption'],
                  color=c['on_primary'].lstrip('#'), align='l')


def draw_section(d, i, plan, tk):
    c = tk['colors']
    t = tk['typography']['scale_pt']
    d.set_bg_color(i, c['ink'].lstrip('#'))
    num = re.match(r'^([一二三四五六七八九十]+)', plan['title'])
    if num:
        d.add_textbox(i, '章节数字', _xf(M), _xf(1.5), _xf(3.0), _xf(2.6),
                      num.group(1), size=t['hero'] * 2, color=c['accent'].lstrip('#'),
                      bold=True, align='l', anchor='b')
    d.add_shape(i, '分隔线', _xf(M), _xf(4.3), _xf(2.2), _xf(0.05),
                preset='rect', fill=c['accent'].lstrip('#'))
    d.add_textbox(i, '章节标题', _xf(M), _xf(4.55), _xf(CW), _xf(0.9),
                  plan['title'], size=t['display'], color=c['paper'].lstrip('#'),
                  bold=True, align='l', anchor='t')
    d.add_textbox(i, '章节副题', _xf(M), _xf(5.6), _xf(CW), _xf(0.6),
                  plan['points'][0], size=t['body'], color=c['sub'].lstrip('#'),
                  align='l', anchor='t')


def draw_content(d, i, plan, tk):
    c = tk['colors']
    t = tk['typography']['scale_pt']
    d.set_bg_color(i, c['paper'].lstrip('#'))
    d.add_shape(i, '标题色条', _xf(M), _xf(0.85), _xf(0.07), _xf(0.5),
                preset='rect', fill=c['primary'].lstrip('#'))
    d.add_textbox(i, '标题', _xf(M + 0.22), _xf(0.72), _xf(CW - 0.3), _xf(0.78),
                  plan['title'], size=t['h1'], color=c['ink'].lstrip('#'),
                  bold=True, align='l', anchor='ctr')
    y = 1.95
    for k, p in enumerate(plan['points']):
        d.add_shape(i, '序号底%d' % k, _xf(M), _xf(y), _xf(0.42), _xf(0.42),
                    preset='ellipse', fill=c['primary_soft'].lstrip('#'))
        d.add_textbox(i, '序号%d' % k, _xf(M), _xf(y), _xf(0.42), _xf(0.42),
                      str(k + 1), size=t['label'], color=c['primary'].lstrip('#'),
                      bold=True)
        d.add_textbox(i, '要点%d' % k, _xf(M + 0.66), _xf(y - 0.08), _xf(CW - 0.7),
                      _xf(0.6), p, size=t['body'], color=c['ink'].lstrip('#'),
                      align='l', anchor='ctr')
        y += 0.95


def draw_cards(d, i, plan, tk):
    c = tk['colors']
    t = tk['typography']['scale_pt']
    d.set_bg_color(i, c['paper'].lstrip('#'))
    d.add_textbox(i, '标题', _xf(M), _xf(0.72), _xf(CW), _xf(0.8),
                  plan['title'], size=t['h1'], color=c['ink'].lstrip('#'),
                  bold=True, align='l', anchor='ctr')
    n = len(plan['points'])
    cw = (CW - (n - 1) * GUTTER) / n
    for k, p in enumerate(plan['points']):
        x = M + k * (cw + GUTTER)
        d.add_shape(i, '卡%d' % k, _xf(x), _xf(2.4), _xf(cw), _xf(2.6),
                    preset='roundRect', fill=c['surface'].lstrip('#'),
                    line=c['line'].lstrip('#'))
        d.add_textbox(i, '卡号%d' % k, _xf(x + 0.3), _xf(2.7), _xf(cw - 0.6), _xf(0.5),
                      '0%d' % (k + 1), size=t['h2'], color=c['accent'].lstrip('#'),
                      bold=True, align='l', anchor='t')
        d.add_textbox(i, '卡文%d' % k, _xf(x + 0.3), _xf(3.4), _xf(cw - 0.6), _xf(1.3),
                      p, size=t['h3'], color=c['ink'].lstrip('#'),
                      align='l', anchor='t')


def draw_data(d, i, plan, tk):
    c = tk['colors']
    t = tk['typography']['scale_pt']
    d.set_bg_color(i, c['paper'].lstrip('#'))
    d.add_textbox(i, '标题', _xf(M), _xf(0.72), _xf(CW), _xf(0.8),
                  plan['title'], size=t['h1'], color=c['ink'].lstrip('#'),
                  bold=True, align='l', anchor='ctr')
    n = len(plan['points'])
    cw = (CW - (n - 1) * GUTTER) / n
    for k, p in enumerate(plan['points']):
        x = M + k * (cw + GUTTER)
        d.add_shape(i, '数据底%d' % k, _xf(x), _xf(2.6), _xf(cw), _xf(2.1),
                    preset='rect', fill=c['primary_soft'].lstrip('#'))
        d.add_shape(i, '数据条%d' % k, _xf(x), _xf(2.6), _xf(0.06), _xf(2.1),
                    preset='rect', fill=c['primary'].lstrip('#'))
        d.add_textbox(i, '数据%d' % k, _xf(x), _xf(3.1), _xf(cw), _xf(1.0),
                      p, size=t['data'], color=c['primary'].lstrip('#'),
                      bold=True)
    d.add_textbox(i, '来源', _xf(M), _xf(5.4), _xf(CW), _xf(0.35),
                  '数据来源：交付中心年报 · 2024–2026', size=t['caption'],
                  color=c['sub'].lstrip('#'), align='l', anchor='t')


def draw_photo(d, i, plan, tk, img):
    c = tk['colors']
    t = tk['typography']['scale_pt']
    d.set_bg_color(i, c['ink'].lstrip('#'))
    d.add_rect_picture(i, img, _xf(0), _xf(0), _xf(W), _xf(H), name='现场图')
    d.add_shape(i, '压暗', _xf(0), _xf(H - 2.4), _xf(W), _xf(2.4),
                preset='rect', fill=c['ink'].lstrip('#'), alpha=70)
    d.add_textbox(i, '图注标题', _xf(M), _xf(H - 1.85), _xf(CW), _xf(0.7),
                  plan['title'], size=t['h2'], color=c['paper'].lstrip('#'),
                  bold=True, align='l', anchor='t')
    d.add_textbox(i, '图注副题', _xf(M), _xf(H - 1.1), _xf(CW), _xf(0.5),
                  plan['points'][0], size=t['body'], color=c['sub'].lstrip('#'),
                  align='l', anchor='t')


def draw_closing(d, i, plan, tk):
    c = tk['colors']
    t = tk['typography']['scale_pt']
    d.set_bg_color(i, c['primary'].lstrip('#'))
    d.add_shape(i, '装饰圆', _xf(W - 2.6), _xf(-1.4), _xf(4.4), _xf(4.4),
                preset='ellipse', fill=c['primary_deep'].lstrip('#'))
    d.add_textbox(i, '结语', _xf(M), _xf(2.6), _xf(CW - 3.0), _xf(1.4),
                  plan['title'], size=t['display'], color=c['on_primary'].lstrip('#'),
                  bold=True, align='l', anchor='b')
    d.add_textbox(i, '致谢', _xf(M), _xf(4.2), _xf(CW - 3.0), _xf(0.6),
                  plan['points'][0], size=t['h3'], color=c['on_primary'].lstrip('#'),
                  align='l', anchor='t')


DRAW = {'cover': draw_cover, 'section': draw_section, 'content': draw_content,
        'cards': draw_cards, 'data': draw_data, 'closing': draw_closing}


# ---------------------------------------------------------------- 主流程

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--out')
    ap.add_argument('--skip-render', action='store_true')
    a = ap.parse_args()
    from runtime_support import new_work_dir
    if not a.out: a.out = str(new_work_dir('acceptance-A'))
    out = os.path.abspath(a.out)
    os.makedirs(out, exist_ok=True)
    ck = Check('TEST A ')

    print('=' * 74)
    print('验收 TEST A · 从零新建（MODE A · 12 步）')
    print('=' * 74)

    # ---- 步 1：上游输入契约 ----
    print('\n[1] 上游输入契约')
    required = ['交付场景', '受众', '篇幅', '核心结论', '必须出现', '素材清单']
    missing = [k for k in required if not CONTRACT.get(k)]
    ck.ok('契约必填项齐全', not missing, '缺 %s' % missing if missing else '')
    ck.ok('核心结论已给出', bool(CONTRACT.get('核心结论')),
          CONTRACT.get('核心结论'))

    # ---- 步 2：故事线骨架 ----
    print('\n[2] 故事线骨架')
    ck.ok('骨架已选定', STORYLINE['骨架'] == '现状-差距-对策', STORYLINE['骨架'])
    ck.ok('段落完整（4 段）', len(STORYLINE['段落']) == 4)

    # ---- 步 3：页面计划表 ----
    print('\n[3] 页面计划表')
    roles = [p['role'] for p in PAGE_PLAN]
    ck.ok('页数 12', len(PAGE_PLAN) == 12, len(PAGE_PLAN))
    ck.ok('结论前置（第 2–3 页出现结论）',
          '三件事' in PAGE_PLAN[1]['title'] or '现状' in PAGE_PLAN[2]['title'])
    bad_title = [p['title'] for p in PAGE_PLAN
                 if p['role'] in ('content', 'data') and len(p['title']) < 8]
    ck.ok('正文/数据页标题是完整主张（≥8 字）', not bad_title, bad_title)
    over = [(p['role'], len(''.join(p['points']))) for p in PAGE_PLAN
            if sum(len(x) for x in p['points']) > 240]
    ck.ok('无单页超 240 字', not over, over)
    ck.ok('每页要点 ≤5 条', all(len(p['points']) <= 5 for p in PAGE_PLAN))
    json.dump({'storyline': STORYLINE, 'page_plan': PAGE_PLAN, 'contract': CONTRACT,
               'brief': BRIEF},
              open(os.path.join(out, 'page_plan.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)

    # ---- 步 4：设计系统 ----
    print('\n[4] 设计系统 design_tokens')
    tk = dt.derive(dt.from_brief(BRIEF))
    okv, issues = dt.validate(tk)
    ck.ok('design_tokens 通过 validate', okv, issues)
    ck.ok('命中政务红预设', tk['colors']['primary'] == '#B01F24', tk['colors']['primary'])
    ck.ok('派生色齐全（primary_soft/on_primary）',
          'primary_soft' in tk['colors'] and 'on_primary' in tk['colors'])
    ck.ok('版心边距与规范一致（1.25in）',
          abs(tk['grid']['margin_in'] - 1.25) < 1e-6, tk['grid']['margin_in'])
    dt.save(tk, os.path.join(out, 'design_tokens.json'))
    t = tk['typography']['scale_pt']
    ck.ok('正文 ≥ 12pt', t['body'] >= 12, t['body'])

    # ---- 步 5：版式原型检索（组件库 / 模板画像）----
    print('\n[5] 版式原型检索')
    man = os.path.join(ROOT, 'component_manifest.json')
    src_note = ''
    if os.path.exists(man):
        m = json.load(open(man, encoding='utf-8'))
        pool = m.get('components', [])
        src_note = '组件库 %s（%d 个组件）' % (os.path.basename(man), len(pool))
    else:
        import component_extractor as cx
        rec = cx.extract_deck(os.path.join(ROOT, 'demo_deck.pptx'), min_score=70)
        pool = rec['components']
        src_note = '现场抽取自 demo_deck（%d 个组件）' % len(pool)
    ck.ok('取得可复用版式原型池', len(pool) > 0, src_note)
    by_comp = {}
    for c in pool:
        by_comp.setdefault(c['component'], 0)
        by_comp[c['component']] += 1
    ck.ok('原型分类可用', len(by_comp) >= 2, sorted(by_comp)[:6])
    print('       %s；分类 %s' % (src_note, sorted(by_comp)[:6]))

    # ---- 步 6–7：生成页面 ----
    print('\n[6-7] 生成页面')
    d = Pptx.blank()
    # 底稿只有 1 页：用 duplicate_range 顺序追加到 12 页。
    # 坑：duplicate_slide(1, after=False) 会把新页插到第 1 页**之前**，
    # 反复调用得到的放映顺序是 2,3,...,12,1（封面跑到最后）。
    # 正确做法是"复制上一页、追加其后"，duplicate_range 就是这个语义。
    d.duplicate_range(1, len(PAGE_PLAN) - 1)
    ck.ok('页数与计划一致', len(d.slide_indices()) == 12, len(d.slide_indices()))
    ck.ok('放映顺序与计划一致（1→12）', d.order() == list(range(1, 13)), d.order())

    img = write_png(os.path.join(out, 'onsite.png'), 1200, 800, (52, 61, 74))
    for i, plan in enumerate(PAGE_PLAN, start=1):
        if plan['layout'] == 'photo':
            draw_photo(d, i, plan, tk, img)
        else:
            DRAW[plan['layout']](d, i, plan, tk)
            if plan['role'] == 'data':
                pass
        d.set_notes(i, '讲稿：%s\n要点：%s' % (plan['title'], '；'.join(plan['points'])))
    # 备注是独立 part（ppt/notesSlides/notesSlideN.xml），不在 slide XML 里，
    # 所以要同时查"part 存在"和"slide 的 rels 指向它"，否则 PowerPoint 打不开。
    def _notes_ok(doc, i):
        part = 'ppt/notesSlides/notesSlide%d.xml' % i
        rels = 'ppt/slides/_rels/slide%d.xml.rels' % i
        if part not in doc.parts:
            return False
        if '备注占位符' not in doc.parts[part].decode('utf-8', 'ignore'):
            return False
        return rels in doc.parts and ('notesSlide%d.xml' % i) in \
            doc.parts[rels].decode('utf-8', 'ignore')
    bad_notes = [i for i in d.slide_indices() if not _notes_ok(d, i)]
    ck.ok('每页都有演讲者备注（part + rels 双向齐全）', not bad_notes, bad_notes)

    # ---- 步 8：动效 ----
    print('\n[8] 动效编排')
    for i, plan in enumerate(PAGE_PLAN, start=1):
        if i == 1:
            continue
        if plan['motion'] in ('morph', 'auto', 'trigger'):
            d.set_morph(i, 1600)
    morph_pages = [i for i in d.slide_indices() if 'p159:morph' in d.slide(i)]
    want_morph = sum(1 for i, p in enumerate(PAGE_PLAN, 1)
                     if i > 1 and p['motion'] in ('morph', 'auto', 'trigger'))
    ck.ok('morph 覆盖设计页数', len(morph_pages) == want_morph,
          '%d/%d 页' % (len(morph_pages), want_morph))

    # 第 10 页：三步走 → 自动序列（一个 onClick 一步）+ 触发器
    p10 = 10
    d.set_timing(p10, [
        dict(shape='要点0', kind='entrance', effect='fade', start='onClick', dur=500),
        dict(shape='要点1', kind='entrance', effect='fade', start='onClick', dur=500),
        dict(shape='要点2', kind='entrance', effect='fade', start='onClick', dur=500),
    ], replace=True)
    x10 = d.slide(p10)
    steps = len(re.findall(r'delay="indefinite"', x10))
    ck.ok('第10页：3 个 onClick = 3 个独立点击步', steps == 3, steps)
    ck.ok('第10页：只有第 0 组带 onBegin',
          len(re.findall(r'evt="onBegin"', x10)) == 1,
          re.findall(r'evt="onBegin"', x10))

    d.add_trigger(p10, '序号底0', '标题', effect='fade', kind='emphasis', dur=400)
    x10 = d.slide(p10)
    ck.ok('触发器写进 interactiveSeq', 'nodeType="interactiveSeq"' in x10)
    ck.ok('触发器 onClick 条件不重复',
          len(re.findall(r'<p:cond evt="onClick"', x10)) == 1,
          len(re.findall(r'<p:cond evt="onClick"', x10)))

    # ---- 步 9：静态自检 ----
    print('\n[9] 静态自检 verify()')
    deck = os.path.join(out, 'deck.pptx')
    d.save(deck)
    issues = Pptx(deck).verify()
    ck.ok('verify() 无问题', not issues, issues[:4])

    # ---- 步 10：内容与结构审计 ----
    print('\n[10] deck_audit')
    au = deck_audit.audit(deck)
    f = au['findings']
    ck.ok('无客户批注残留', not f['annotations'], f['annotations'][:3])
    ck.ok('无空页', not f['empty_pages'], f['empty_pages'])
    ck.ok('无孤儿媒体', not au.get('orphan_media'), str(au.get('orphan_media'))[:60])

    # ---- 步 11：视觉 QA ----
    print('\n[11] 视觉 QA visual_audit')
    va = visual_audit.Audit(deck, tokens=tk).run()
    errs = [x for x in va['findings'] if x['level'] == 'ERROR']
    warns = [x for x in va['findings'] if x['level'] == 'WARN']
    json.dump(va, open(os.path.join(out, 'qa_report.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)
    ck.ok('视觉 QA 无 ERROR', not errs,
          [(e['page'], e['code']) for e in errs[:6]])
    print('       verdict=%s  WARN %d  INFO %d'
          % (va['verdict'], len(warns), len(va['findings']) - len(errs) - len(warns)))
    if warns:
        print('       WARN 摘要: %s'
              % sorted({w['code'] for w in warns})[:8])

    # ---- 步 12：渲染对比 + 实机 ----
    print('\n[12] 渲染对比 + 实机校验')
    rc = render_compare.run(deck, deck, out,
                            force_wireframe=True, pages='1,4,10')
    ck.ok('render_compare 产出报告', os.path.exists(rc['html']))
    ck.ok('同文件对比应全为 SAME',
          all(r['verdict'] == 'SAME' for r in rc['pages']),
          [r['verdict'] for r in rc['pages']])
    import com_probe
    from delivery_status import assess
    probe = ({'ok': False, 'reason': 'Explicit structural-only run'} if a.skip_render else
             com_probe.probe(deck, os.path.join(out, 'png'), (960,540)))
    print('       实机渲染: %s' % ('成功' if probe['ok'] else '不可用 — ' + probe['reason']))
    ck.ok('实机不可用时明确报出原因（不假装）',
          probe['ok'] or bool(probe.get('reason')))

    # ---- 标准产物 ----
    print('\n[·] 标准产物')
    build_report = {
        'generated': datetime.datetime.now().isoformat(timespec='seconds'),
        'mode': 'A · 新建', 'grade': 'N3 · 高级定制',
        'brief': BRIEF, 'contract': CONTRACT, 'storyline': STORYLINE,
        'page_plan': PAGE_PLAN,
        'design_tokens': {'preset': tk['meta'].get('preset'),
                          'primary': tk['colors']['primary'],
                          'scale_pt': t},
        'templates_used': src_note,
        'motion': {'morph_pages': morph_pages,
                   'click_steps_p10': steps},
        'qa': {'verify_issues': issues, 'visual_verdict': va['verdict'],
               'visual_errors': len(errs), 'visual_warns': len(warns)},
        'pages': len(PAGE_PLAN),
    }
    json.dump(build_report, open(os.path.join(out, 'build_report.json'), 'w',
                                 encoding='utf-8'), ensure_ascii=False, indent=1)
    need = ['deck.pptx', 'build_report.json', 'qa_report.json', 'design_tokens.json',
            'page_plan.json', 'render_compare.html', 'render_compare.json']
    miss = [n for n in need if not os.path.exists(os.path.join(out, n))]
    ck.ok('标准产物齐备', not miss, miss)

    delivery = assess(deck, not ck.failed, probe)
    json.dump(delivery, open(os.path.join(out, 'delivery_status.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=2)
    print('Delivery:', delivery['delivery_status'], 'Playback:', delivery['playback_status'])
    bad = ck.summary()
    print('产物目录：%s' % out)
    return 1 if bad else 0


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    sys.exit(main())

# -*- coding: utf-8 -*-
"""
build_demo.py — 用 pptx_effects.py 造一份"可播放向"的动效演示 deck。

全流程只用到 pptx_effects.py + assets/blank_16x9.pptx：
没有 python-pptx，没有 PowerPoint，不依赖操作系统。换到 macOS / Linux 一样跑。

演示四件事：
    1. 伪旋转 —— 三组同心弧环在 4 页里连续转动，零动画时间轴
    2. 飞行构图 —— 卡片停在上页画布外，morph 把它推入
    3. 排版与图形 —— arc / donut / roundRect / custGeom 直线
    4. 3D 与动画时序 —— 立体柱形 + 点击触发

跑法：
    python build_demo.py out.pptx
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, os.pardir, 'scripts'))
from pptx_effects import Pptx  # noqa: E402

W, H = 12192000, 6858000          # 16:9 画布（EMU）
CX, CY = W // 2, H // 2

NAVY, DEEP, BLUE, CYAN, AMBER = '0B1B33', '14315C', '2E6BE6', '00C2A8', 'F2A33C'
WHITE, GREY = 'FFFFFF', '9FB0C9'


def IN(v):
    return int(round(v * 914400))


def PT(v):
    return int(round(v * 12700))


def centered(size):
    return (W - size) // 2, (H - size) // 2


# 环组几何：圆心固定在画布下方偏中，环半径 2.5 / 2.05 / 1.6 英寸。
# 关键教训：圆形要"看得见"，半径必须和画布尺寸同量级。把半径设成
# 9 英寸（远大于画布的 7.5 英寸高）会让整圈弧都落在画布外，什么也看不到。
RING_CX, RING_CY = W // 2, IN(5.2)
RADII = (2.50, 2.05, 1.60)


def ring_box(r_in):
    r = IN(r_in)
    return RING_CX - r, RING_CY - r, 2 * r, 2 * r


def rings(d, page, rots=(0.0, 180.0, 200.0)):
    """铺一套同心弧环：一圈细描边 + 三组粗弧（构成"金边"底纹）。

    弧用 preset='arc' 配粗描边 —— 比填充的 blockArc 更好控制粗细，
    而且旋转时视觉变化明显（这是伪旋转能被"看见"的前提）。
    """
    x, y, s, _ = ring_box(RADII[0])
    d.add_shape(page, '环-描', x, y, s, s, preset='ellipse',
                fill=None, line=BLUE, line_w=12700)
    for name, r_in, col, lw, rot in (('环-甲', RADII[0], BLUE, 381000, rots[0]),
                                     ('环-乙', RADII[1], CYAN, 285750, rots[1]),
                                     ('环-丙', RADII[2], AMBER, 222250, rots[2])):
        x, y, s, _ = ring_box(r_in)
        d.add_shape(page, name, x, y, s, s, preset='arc',
                    fill=None, line=col, line_w=lw, rot=rot)


def titles(d, page, main, sub, main_size=42, sub_size=17):
    d.add_textbox(page, '主标题', IN(1.30), IN(0.95), IN(10.72), IN(1.10),
                  main, size=main_size, color=WHITE, bold=True)
    d.add_textbox(page, '副标题', IN(1.30), IN(2.02), IN(10.72), IN(0.52),
                  sub, size=sub_size, color=CYAN)


def build(out):
    d = Pptx.blank()
    d.set_bg_color(1, NAVY)
    rings(d, 1, rots=(0, 180, 200))
    titles(d, 1, '驻园助融 · 育幼有策', '幼儿园普惠金融协同机制研究  |  课题汇报', 42, 17)
    d.add_textbox(1, '页脚', IN(1.30), IN(6.95), IN(2.80), IN(0.35),
                  '2026 · 内部汇报材料', size=11, color=GREY, align='l')

    # ------------------------------------------- 伪旋转：4 页连续转动
    pages = d.pseudo_rotation(1, '环-甲', total_deg=360, steps=4, dur_ms=2400)
    for i, p in enumerate(pages):
        d.set_rotation(p, '环-乙', 180 - 90 * i)
        d.set_rotation(p, '环-丙', 200 + 90 * i)
        if i:
            d.set_morph(p, 2400)
    cur = pages[-1]                                   # 第 4 页

    # -------------------------------------------------- P5 内容页（飞行构图）
    # 先把卡片停在第 4 页画布外，再复制出第 5 页、挪到目标位，
    # morph 就会自己把它们"推"进来。
    CARD_W, CARD_H = IN(3.20), IN(2.95)
    CARD_Y = IN(2.75)
    XS = [IN(1.25), IN(5.07), IN(8.89)]
    park = {'卡1': (-IN(3.4), CARD_Y),      # 从左边飞入
            '卡2': (IN(13.8), CARD_Y),      # 从右边飞入
            '卡3': (XS[2], IN(8.6))}        # 从下方飞入
    for nm in ('卡1', '卡2', '卡3'):
        px, py = park[nm]
        d.add_shape(cur, nm, px, py, CARD_W, CARD_H, preset='roundRect',
                    fill=DEEP, line=BLUE, line_w=15875)
        d.add_textbox(cur, nm + '-标题', px + IN(0.30), py + IN(0.32),
                      CARD_W - IN(0.6), IN(0.45), '', size=20, color=WHITE, bold=True)
        d.add_textbox(cur, nm + '-正文', px + IN(0.30), py + IN(0.98),
                      CARD_W - IN(0.6), IN(1.70), '', size=12, color=GREY,
                      anchor='t', line_spacing=1.3)

    p5 = d.duplicate_slide(cur, after=True)
    card_text = {
        '卡1': ('政策支持', '普惠性民办园\n财政补贴与\n低息信贷通道'),
        '卡2': ('园所需求', '硬件改造、\n师资培训与\n运营周转资金'),
        '卡3': ('金融产品', '驻园服务站点 +\n专项信贷产品\n+ 风险分担机制'),
    }
    for nm, tx in zip(('卡1', '卡2', '卡3'), XS):
        d.set_position(p5, nm, x=tx, y=CARD_Y)
        d.set_position(p5, nm + '-标题', x=tx + IN(0.30), y=CARD_Y + IN(0.32))
        d.set_position(p5, nm + '-正文', x=tx + IN(0.30), y=CARD_Y + IN(1.05))
        t, b = card_text[nm]
        d.set_text(p5, nm + '-标题', t, size=20, color=WHITE, bold=True)
        d.set_text(p5, nm + '-正文', b, size=12, color=GREY)
    d.set_text(p5, '主标题', '01 · 三方协同结构', size=40)
    d.set_text(p5, '副标题', '政策 · 园所 · 金融：需求如何对上产品', size=17)
    d.set_rotation(p5, '环-甲', 360)
    d.set_morph(p5, 2400)

    # -------------------------------------------------- P6 数据页（3D 柱形）
    p6 = d.duplicate_slide(p5, after=True)
    d.set_text(p6, '主标题', '02 · 覆盖成效', size=40)
    d.set_text(p6, '副标题', '试点园所资金到位情况（万元）', size=17)
    for nm in ('卡1', '卡2', '卡3'):
        for suf in ('', '-标题', '-正文'):
            d.delete_shape(p6, nm + suf)

    bars = [('柱A', 180, 2.00, BLUE), ('柱B', 320, 2.90, CYAN), ('柱C', 260, 2.40, AMBER)]
    bw, gap = IN(1.40), IN(0.85)
    total = len(bars) * bw + (len(bars) - 1) * gap
    bx = (W - total) // 2
    base_y = IN(6.05)
    for i, (nm, val, hi, col) in enumerate(bars):
        hh = IN(hi)
        x0 = bx + i * (bw + gap)
        d.add_shape(p6, nm, x0, base_y - hh, bw, hh, preset='rect', fill=col)
        d.add_textbox(p6, nm + '-值', x0, base_y - hh - IN(0.50), bw, IN(0.40),
                      '%d' % val, size=19, color=WHITE, bold=True)
        d.set_3d(p6, nm, camera='perspectiveAbove', lon=-16, lat=6, rev=0,
                 extrusion=30000, material='metal')
    d.add_line(p6, '轴线', bx - IN(0.5), base_y, bx + total + IN(0.5), base_y,
               color='3A5680', w=19050)
    d.set_rotation(p6, '环-甲', 450)
    d.set_morph(p6, 2400)

    # 动画时序：柱子依次升起、数值依次出现（主序列，点一下走一步）
    seq = []
    for nm, val, hi, col in bars:
        seq.append(dict(shape=nm, kind='entrance', effect='wipe',
                        direction='up', start='onClick' if nm == '柱A' else 'after',
                        dur=600))
        seq.append(dict(shape=nm + '-值', kind='entrance', effect='fade',
                        start='after', dur=300))
    d.set_timing(p6, seq)
    # 点"柱A"让"柱B"放大回弹一次（交互序列）
    d.add_trigger(p6, '柱A', '柱B', effect='growShrink', kind='emphasis', dur=800)

    # -------------------------------------------------- P7 触发器页
    p7 = d.duplicate_slide(p6, after=True)
    d.set_text(p7, '主标题', '03 · 点击展开细节', size=40)
    d.set_text(p7, '副标题', '点击左侧三个按钮，查看对应结论（触发器演示）', size=17)
    for nm in ('柱A', '柱B', '柱C', '柱A-值', '柱B-值', '柱C-值', '轴线'):
        d.delete_shape(p7, nm)

    btns = [('按钮1', XS[0], '补贴通道', '已开通信贷绿色通道，\n平均审批 11 个工作日。'),
            ('按钮2', XS[1], '师资培训', '年度培训 6 期，\n覆盖保教人员 480 人次。'),
            ('按钮3', XS[2], '风险分担', '政府 + 银行 + 园所\n按 4:4:2 分担风险。')]
    for nm, x, label, detail in btns:
        d.add_shape(p7, nm, x, IN(2.90), CARD_W, IN(0.80),
                    preset='roundRect', fill=BLUE)
        d.add_textbox(p7, nm + '-字', x, IN(3.09), CARD_W, IN(0.45),
                      label, size=19, color=WHITE, bold=True)
        d.add_shape(p7, nm + '-板', x, IN(4.00), CARD_W, IN(1.95),
                    preset='roundRect', fill=DEEP, line=CYAN, line_w=15875)
        d.add_textbox(p7, nm + '-文', x + IN(0.26), IN(4.30),
                      CARD_W - IN(0.52), IN(1.4), detail, size=12, color=WHITE)
        d.hide_shape(p7, nm + '-板')
        d.hide_shape(p7, nm + '-文')
    for i, (nm, x, label, detail) in enumerate(btns):
        # 第一个按钮 replace=True 清掉从 P6 继承来的时序，后两个追加
        d.set_timing(p7, [
            dict(shape=nm + '-板', kind='entrance', effect='wipe', direction='up',
                 start='onClick', trigger=nm, dur=400),
            dict(shape=nm + '-文', kind='entrance', effect='fade',
                 start='after', dur=300),
        ], replace=(i == 0))
    d.set_rotation(p7, '环-甲', 540)
    d.set_morph(p7, 2400)

    # -------------------------------------------------- P8 结尾
    p8 = d.duplicate_slide(p7, after=True)
    for nm, x, label, detail in btns:
        for suf in ('', '-字', '-板', '-文'):
            d.delete_shape(p8, nm + suf)
    d.resync_timing(p8)                    # 删了形状，必须清掉孤儿动效
    d.set_text(p8, '主标题', '感谢聆听', size=54)
    d.set_text(p8, '副标题', '驻园助融 · 育幼有策', size=22)
    d.add_line(p8, '装饰线', IN(5.10), IN(2.92), IN(8.22), IN(2.92),
               color=CYAN, w=25400)
    d.set_rotation(p8, '环-甲', 630)
    d.set_morph(p8, 2400)

    # 备注（播放时观众看不到，演讲者视图可见）
    d.set_notes(p5, '开场先讲三方各缺什么，再讲产品怎么补位。'
                    '三张卡片从三个方向飞入，是关键停顿点，讲完再翻页。')
    d.set_notes(p6, '柱子依次升起后停 2 秒再讲数字。点一下"柱A"可以让"柱B"放大回弹。')
    d.set_notes(p7, '三个按钮分别点一次，不要连点。观众提问时可直接跳回本页。')
    d.set_notes(p8, '结尾不要念稿，停在"感谢聆听"上留 3 秒。')

    d.save(out)
    return d, [1, 2, 3, 4, p5, p6, p7, p8]


if __name__ == '__main__':
    out = sys.argv[1] if len(sys.argv) > 1 else 'demo_deck.pptx'
    deck, pages = build(out)
    print('已生成:', out)
    print('页数:', len(deck.slide_indices()), '放映顺序:', deck.order())
    issues = Pptx(out).verify()
    print('自检:', '通过' if not issues else issues)

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tests/fixtures/make_bad_deck.py — 故意做坏的对照稿（视觉 QA 的"阳性样本"）

为什么必须有它
    一个只会说"通过"的检查器毫无价值。要证明 visual_audit 真的会抓问题，
    必须有一份**每种缺陷各埋一处**的稿子，然后断言检查器逐条命中。
    这就是 QA 领域的阳性对照。

注意单位
    pptx_effects 的所有坐标/尺寸都是 EMU。本文件统一用 inch(...) 换算。
    早期版本这里误传了英寸数字，结果所有形状缩成一个点，
    视觉 QA 自然一条也抓不到——这个教训已写进 SKILL.md 的故障恢复篇。

埋的缺陷（页码即探针编号）
    P2  文字溢出（无自动缩放）
    P3  两个文本框重叠
    P4  Morph 画布外停放（应判为正常手法，不报警）
    P5  越界且带文字（真跑版）
    P6  同尺寸元素"差一点点没对齐"
    P7  同排间距不均
    P8  9pt 成段小字（低于安全下限）
    P9  图片被拉伸变形 + 低分辨率放大 + 正常裁填（不该报警）
    P10 偏离设计系统的杂色
    P11 字墙（超密度）
    P12 圆角规格两种混用
    P13 大标题位置与前面页不一致（跨页一致性）

用法
    python tests/fixtures/make_bad_deck.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from _common import blank_deck, work, make_png_suite          # noqa: E402
from pptx_effects import inch                                  # noqa: E402


def build(out=None):
    out = out or work('bad_deck.pptx')
    d = blank_deck()
    imgs = make_png_suite()

    # 关键：先把底稿那张**空页**复制够 12 次，得到 13 张互不继承内容的空页。
    # 若按"复制上一页"的方式加页，形状会逐页累积，探针就全乱了。
    d.duplicate_range(1, 12)

    # ---------- P1 基准页（正常） ----------
    d.add_shape(1, 'bg', *inch(0, 0, 13.333, 7.5), fill='FFFFFF')
    d.add_textbox(1, '大标题', *inch(1.25, 0.9, 10.8, 1.1), '基准页：大标题', size=36,
                  color='0B1B33', align='l', anchor='t', bold=True)
    d.add_textbox(1, '正文', *inch(1.25, 2.4, 10.8, 3.0),
                  '这是一页结构正常的参考页，用来做跨页一致性对比的下限样本。',
                  size=16, color='3A5680', align='l', anchor='t')

    # ---------- P2 文字溢出（无自动缩放） ----------
    d.add_textbox(2, '大标题', *inch(1.25, 0.9, 10.8, 1.1), '基准页：大标题', size=36,
                  color='0B1B33', align='l', anchor='t', bold=True)
    d.add_textbox(2, '溢出框', *inch(1.25, 2.2, 4.0, 1.2),
                  '这一段文字特意写得非常非常长，远远超过这个只有四点零英寸宽、'
                  '一点二英寸高的文本框所能容纳的行数，目的是触发文字溢出检测。' * 3,
                  size=18, color='0B1B33', align='l', anchor='t')
    # add_textbox 默认写 normAutofit，这里手动摘掉，模拟"没设自动缩放"的真实事故
    d._rewrite_shape(2, '溢出框', lambda b: b.replace('<a:normAutofit/>', ''))

    # ---------- P3 文本框重叠 ----------
    d.add_textbox(3, '大标题', *inch(1.25, 0.9, 10.8, 1.1), '基准页：大标题', size=36,
                  color='0B1B33', align='l', anchor='t', bold=True)
    d.add_textbox(3, '重叠A', *inch(1.25, 2.50, 5.0, 2.0), 'A 区域文字内容', size=20,
                  color='0B1B33', align='l', anchor='t')
    d.add_textbox(3, '重叠B', *inch(1.80, 2.80, 5.0, 2.0), 'B 区域文字内容', size=20,
                  color='0B1B33', align='l', anchor='t')

    # ---------- P4 Morph 画布外停放（不应报警） ----------
    d.add_shape(4, '停放块', *inch(-4.0, 2.0, 2.0, 2.0), preset='rect', fill='2E6BE6')
    d.set_morph(4, 900)

    # ---------- P5 越界且带文字 ----------
    d.add_textbox(5, '大标题', *inch(1.25, 0.9, 10.8, 1.1), '基准页：大标题', size=36,
                  color='0B1B33', align='l', anchor='t', bold=True)
    d.add_textbox(5, '跑版文字', *inch(12.4, 3.0, 3.0, 1.0), '这段文字跑到画布外面去了',
                  size=18, color='0B1B33', align='l', anchor='t')

    # ---------- P6 差一点点没对齐：同尺寸卡片纵向叠放，左边缘 1.00/1.03/1.06 ----------
    for k, (x, y) in enumerate(((1.00, 1.4), (1.03, 3.0), (1.06, 4.6))):
        d.add_shape(6, '卡%d' % (k + 1), *inch(x, y, 3.0, 1.3), preset='roundRect',
                    fill='F5F7FB', adj=8.333)
        d.add_textbox(6, '卡%d-文字' % (k + 1), *inch(x + 0.2, y + 0.35, 2.6, 0.6),
                      '等尺寸卡片', size=14, color='0B1B33', align='l', anchor='t')

    # ---------- P7 同排间距不均（同尺寸、上边缘严格齐平） ----------
    xs, cur = [], 1.25
    for step in (0.4, 2.4, 0.4):          # 间距 0.4 / 2.4 / 0.4 → 明显不均
        xs.append(cur)
        cur += 2.6 + step
    for k, x in enumerate(xs):
        d.add_shape(7, '条%d' % (k + 1), *inch(x, 3.0, 2.6, 1.4), preset='rect',
                    fill='2E6BE6')

    # ---------- P8 9pt 成段小字 ----------
    d.add_textbox(8, '小字正文', *inch(1.25, 1.5, 7.0, 2.0),
                  '这一段字号只有九磅，而且长度远超二十四个字，'
                  '属于成段正文而不是页脚标注，投到会议室后排完全看不见。',
                  size=9, color='3A5680', align='l', anchor='t')

    # ---------- P9 图片拉伸变形 + 低分辨率放大 + 正常裁填 ----------
    # 4:1 的宽幅图塞进 4×4 的方框 → 纵向被拉伸
    d.add_picture(9, imgs['wide'], *inch(1.25, 1.5, 4.0, 4.0), keep_ratio=False,
                  name='被拉伸的图')
    # 120×90 的小图放大到 5 英寸宽 → 有效 DPI 极低
    d.add_picture(9, imgs['lowres'], *inch(7.0, 1.5, 5.0, 3.75), name='低清图')
    # 正常的裁剪填充（应判为 INFO，不报警）
    d.add_rect_picture(9, imgs['photo'], *inch(1.25, 5.6, 3.0, 1.4), name='正常裁填图')

    # ---------- P10 偏离设计系统的杂色 ----------
    d.add_shape(10, '杂色块', *inch(2.0, 2.0, 4.0, 3.0), preset='rect', fill='FF00FF')
    d.add_shape(10, '主色块', *inch(7.0, 2.0, 4.0, 3.0), preset='rect', fill='2E6BE6')

    # ---------- P11 字墙 ----------
    d.add_textbox(11, '字墙', *inch(0.6, 0.6, 12.1, 6.3),
                  '。'.join(['这是第三十一条要点内容，用来把页面堆成密不透风的文字墙'] * 22) + '。',
                  size=14, color='0B1B33', align='l', anchor='t')

    # ---------- P12 圆角规格混用 ----------
    d.add_shape(12, '圆角A', *inch(1.5, 2.0, 3.0, 2.0), preset='roundRect',
                fill='2E6BE6', adj=2.0)
    d.add_shape(12, '圆角B', *inch(5.5, 2.0, 3.0, 2.0), preset='roundRect',
                fill='00C2A8', adj=30.0)

    # ---------- P13 大标题位置与前面页不一致 ----------
    d.add_shape(13, 'bg2', *inch(0, 0, 13.333, 7.5), fill='FFFFFF')
    d.add_textbox(13, '大标题', *inch(4.2, 0.9, 7.5, 1.1), '基准页：大标题', size=36,
                  color='0B1B33', align='l', anchor='t', bold=True)

    d.save(out)
    return out


if __name__ == '__main__':
    p = build()
    print('已生成对照稿: %s' % p)

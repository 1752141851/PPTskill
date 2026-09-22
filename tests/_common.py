#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tests/_common.py — 测试公共设施（v3.0 新增）

统一解决三件事：
  1. 把 scripts/ 加进 sys.path，让各测试直接 import pptx_effects 等模块
  2. 提供临时工作目录（技能外的独立运行目录）与演示稿路径
  3. 提供纯标准库生成 PNG 的能力（用于测试插图与"图片变形"检测）
"""
import os, sys, zlib, struct
os.environ['PYTHONIOENCODING'] = 'utf-8'
os.environ['PYTHONUTF8'] = '1'

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SCRIPTS = os.path.join(ROOT, 'scripts')


if SCRIPTS not in sys.path:
    sys.path.insert(0, SCRIPTS)
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from runtime_support import new_work_dir
WORK = str(new_work_dir('tests'))


def work(*p):
    return os.path.join(WORK, *p)


def demo_deck():
    """演示稿：不存在就现场生成（保证测试可独立运行）。"""
    p = os.path.join(ROOT, 'demo_deck.pptx')
    if not os.path.exists(p):
        import subprocess
        subprocess.run([sys.executable, os.path.join(ROOT, 'examples', 'build_demo.py')],
                       cwd=ROOT, check=True, stdout=subprocess.DEVNULL)
    return p


def blank_deck():
    from pptx_effects import Pptx
    return Pptx.blank()


# ---------------------------------------------------------------- PNG 生成

def write_png(path, w, h, rgb=(46, 107, 230)):
    """写一张纯色 PNG（纯标准库）。用于图片插入 / 变形 / 分辨率测试。"""
    row = b'\x00' + bytes(rgb) * w
    raw = row * h

    def chunk(tag, data):
        body = tag + data
        return (struct.pack('>I', len(data)) + body +
                struct.pack('>I', zlib.crc32(body) & 0xffffffff))

    png = b'\x89PNG\r\n\x1a\n'
    png += chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0))
    png += chunk(b'IDAT', zlib.compress(raw, 6))
    png += chunk(b'IEND', b'')
    with open(path, 'wb') as f:
        f.write(png)
    return path


def make_png_suite():
    """生成测试用图片：宽幅图、方图、低分辨率小图。返回 dict。"""
    return {
        'wide': write_png(work('wide_4x1.png'), 400, 100, (46, 107, 230)),
        'square': write_png(work('square_1x1.png'), 300, 300, (0, 194, 168)),
        'lowres': write_png(work('lowres.png'), 120, 90, (242, 163, 60)),
        'photo': write_png(work('photo_16x9.png'), 1600, 900, (20, 49, 92)),
    }


# ---------------------------------------------------------------- 断言辅助

class Check:
    """验收脚本用的极简断言器：逐条打印 PASS/FAIL，末尾汇总失败项。

    TEST A / TEST B 共用。刻意不抛异常、只记账——验收要一次把**所有**
    问题都列出来，而不是碰到第一个就中断。
    """

    def __init__(self, title='验收', width=74):
        self.title = title
        self.width = width
        self.rows = []

    def ok(self, name, cond, detail=''):
        self.rows.append((bool(cond), name, detail))
        print('  [%s] %s%s' % ('PASS' if cond else 'FAIL', name,
                               ('  — ' + str(detail)) if detail else ''))
        return bool(cond)

    @property
    def failed(self):
        return [r for r in self.rows if not r[0]]

    def summary(self):
        n = len(self.rows)
        bad = len(self.failed)
        print('-' * self.width)
        print('%s断言：共 %d 项，失败 %d 项 → %s'
              % (self.title, n, bad, 'PASS' if not bad else 'FAIL'))
        for _, name, detail in self.failed:
            print('   ✗ %s  %s' % (name, detail))
        return bad


def codes(findings):
    return {f['code'] for f in findings}


def codes_on(findings, page):
    return {f['code'] for f in findings if f['page'] == page}


def by_code(findings, code):
    return [f for f in findings if f['code'] == code]

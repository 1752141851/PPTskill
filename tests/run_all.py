#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tests/run_all.py — 一键回归总入口（v3.0）

用法
    python tests/run_all.py               # 全部
    python tests/run_all.py core          # 只跑生成库核心
    python tests/run_all.py visual tooling
    python tests/run_all.py -v            # 详细

退出码 0 = 全绿；非 0 = 有失败。可直接挂到 CI / 交付前自检。
"""
import os, sys, unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.dirname(HERE))

SUITES = {
    'motion': ['test_native_motion'],
    'core': ['test_core'],
    'visual': ['test_visual_audit'],
    'render': ['test_render_compare'],
    'rework': ['test_rework'],
    'tooling': ['test_tooling'],
    'regressions': ['test_regressions'],
}


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('-')]
    verbose = any(a in ('-v', '--verbose') for a in sys.argv[1:])
    names = args or list(SUITES)
    mods = []
    for n in names:
        mods.extend(SUITES.get(n, [n]))

    loader = unittest.TestLoader()
    suite = unittest.TestSuite()
    for m in mods:
        suite.addTests(loader.loadTestsFromName(m))

    print('=' * 74)
    print('动画PPTskill 回归测试  |  套件: %s' % '、'.join(mods))
    print('=' * 74)
    res = unittest.TextTestRunner(verbosity=2 if verbose else 1).run(suite)
    n = res.testsRun
    bad = len(res.failures) + len(res.errors)
    print('-' * 74)
    print('共 %d 项，失败 %d 项 → %s' % (n, bad, 'PASS' if not bad else 'FAIL'))
    if res.skipped:
        print('跳过 %d 项: %s' % (len(res.skipped), [s[0].id().split('.')[-1]
                                                  for s in res.skipped]))
    print('（注：本套测试只验证结构正确性；"PowerPoint 里真的动起来了吗"'
          '需另做播放验证；com_probe 只检查打开、导图和属性）')
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())

# -*- coding: utf-8 -*-
"""
env_check.py — 开工前的环境自检

回答三个问题：
    1. 生成与自检能力能不能用？（决定"能不能做出 deck"）
    2. 有没有随包底稿？（没有底稿就没法从零新建）
    3. 本机能不能做实机校验？（只影响"验收的保险程度"，不影响能否产出）

第 1、2 项是硬前提且全平台无依赖；第 3 项仅 Windows + PowerPoint 才有。

用法:
    python env_check.py
    python env_check.py --json
"""
import os
import sys
import json
import platform

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.abspath(os.path.join(HERE, os.pardir))
BLANK = os.path.join(PKG, 'assets', 'blank_16x9.pptx')
EFFECTS = os.path.join(HERE, 'pptx_effects.py')

results = []


def add(name, ok, detail, level='hard'):
    results.append(dict(name=name, ok=bool(ok), detail=detail, level=level))
    return ok


def check_python():
    v = sys.version_info
    return add('Python 版本', v >= (3, 8),
               '%d.%d.%d' % (v[0], v[1], v[2]), 'hard')


def check_stdlib():
    """生成库只依赖标准库。逐个 import 确认。"""
    mods = ['zipfile', 're', 'os', 'shutil', 'copy', 'sys',
            'xml.dom.minidom', 'collections', 'argparse']
    missing = []
    for m in mods:
        try:
            __import__(m)
        except Exception:
            missing.append(m)
    return add('标准库依赖', not missing,
               '齐全（%d 个模块）' % len(mods) if not missing
               else '缺失: %s' % ', '.join(missing), 'hard')


def check_effects():
    """能不能 import 生成库，并跑一次最小闭环。"""
    try:
        sys.path.insert(0, HERE)
        from pptx_effects import Pptx            # noqa: F401
    except Exception as e:
        return add('生成库 pptx_effects', False, 'import 失败: %s' % str(e)[:100], 'hard')
    if not os.path.exists(EFFECTS):
        return add('生成库 pptx_effects', False, '找不到 %s' % EFFECTS, 'hard')
    return add('生成库 pptx_effects', True, 'import 正常', 'hard')


def check_blank():
    if not os.path.exists(BLANK):
        return add('随包底稿 blank_16x9.pptx', False,
                   '缺失：%s（无法用 Pptx.blank() 新建）' % BLANK, 'hard')
    try:
        sys.path.insert(0, HERE)
        from pptx_effects import Pptx
        d = Pptx(BLANK)
        return add('随包底稿 blank_16x9.pptx', True,
                   '%d 页，画布 %d×%d EMU' % (len(d.slide_indices()), d.cw, d.ch), 'hard')
    except Exception as e:
        return add('随包底稿 blank_16x9.pptx', False, str(e)[:100], 'hard')


def check_roundtrip():
    """最小闭环：新建 → 加形状/文字 → 复制 → morph → 时序 → 自检。"""
    import tempfile
    try:
        sys.path.insert(0, HERE)
        from pptx_effects import Pptx
        d = Pptx.blank()
        d.set_bg_color(1, '0B1B33')
        d.add_shape(1, '测试环', 3000000, 1500000, 6000000, 6000000,
                    preset='arc', fill=None, line='2E6BE6', line_w=381000)
        d.add_textbox(1, '测试字', 1000000, 1000000, 6000000, 800000,
                      '自检', size=40, color='FFFFFF', bold=True)
        p = d.duplicate_slide(1)
        d.set_rotation(p, '测试环', 90)
        d.set_morph(p, 2400)
        d.set_timing(p, [dict(shape='测试字', kind='entrance', effect='fade',
                              start='onClick', dur=500)])
        fd, out = tempfile.mkstemp(prefix='ppt_envcheck-', suffix='.pptx')
        os.close(fd)
        d.save(out)
        issues = Pptx(out).verify()
        try:
            os.remove(out)
        except OSError:
            pass
        return add('最小闭环（建→改→morph→时序→自检）', not issues,
                   '通过' if not issues else '; '.join(issues)[:160], 'hard')
    except Exception as e:
        return add('最小闭环（建→改→morph→时序→自检）', False, str(e)[:160], 'hard')


def check_com():
    """Read-only capability detection; never starts or quits a user application."""
    from com_probe import capability
    cap = capability()
    return add('实机校验（COM）', cap['ok'], cap['reason'], 'soft')


def run():
    """程序化自检（供 tests/ 与自动化调用）。

    返回 dict：
        results : 全部检查项
        hard    : {'ok': bool, 'items': [...]}  硬前提——不满足就无法产出 deck
        soft    : {'ok': bool, 'items': [...]}  可选能力——只影响能否实机验收
    """
    global results
    results = []
    for fn in (check_python, check_stdlib, check_effects, check_blank,
               check_roundtrip, check_com):
        fn()
    hard = [r for r in results if r['level'] == 'hard']
    soft = [r for r in results if r['level'] == 'soft']
    return {
        'results': results,
        'hard': {'ok': all(r['ok'] for r in hard), 'items': hard},
        'soft': {'ok': all(r['ok'] for r in soft), 'items': soft},
    }


def main():
    as_json = '--json' in sys.argv
    print('== workPPTskill 环境自检 ==')
    print('平台: %s %s | Python: %s' % (platform.system(), platform.release(),
                                        sys.version.split()[0]))
    print('技能包: %s' % PKG)
    print()
    rep = run()

    hard_fail = [r for r in rep['hard']['items'] if not r['ok']]
    soft_fail = [r for r in rep['soft']['items'] if not r['ok']]

    if as_json:
        print(json.dumps(dict(platform=platform.system(), results=rep['results'],
                              hard_ok=rep['hard']['ok'], soft_ok=rep['soft']['ok']),
                         ensure_ascii=False, indent=1))
    else:
        for r in rep['results']:
            mark = 'OK  ' if r['ok'] else ('致命' if r['level'] == 'hard' else '可选')
            print('[%-4s] %-38s %s' % (mark, r['name'], r['detail']))
        print()
        if hard_fail:
            print('结论：**当前无法产出 deck**，先解决上面标记为「致命」的项。')
        elif soft_fail:
            print('结论：可以产出 deck ✅')
            print('      只是本机不能做实机校验，建议在任一有 PowerPoint 的机器上')
            print('      跑一次 com_probe.py 再交付。')
        else:
            print('结论：全绿 ✅ 生成 + 自检可用，检测到实机接口；文件打开、渲染与播放需分别验收。')

    return 1 if hard_fail else 0


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    sys.exit(main())

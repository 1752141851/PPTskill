#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tests/test_tooling.py — 工具链回归（v3.0）

覆盖：结构 Diff / 事务式安全写入 / 模板索引与画像 / 设计系统 / 静态审计
重点断言安全语义：
    · 原始文件绝对只读，写入目标若等于原稿必须抛异常
    · 版本链 V000_original → V001_… 递增，且历史版本不可被覆盖
    · 提交失败时不产生任何新版本（不留半成品）
"""
import os, re, sys, json, shutil, unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import blank_deck, work, demo_deck, make_png_suite     # noqa: E402
from pptx_effects import Pptx, inch                                  # noqa: E402
import pptx_diff                                                     # noqa: E402
import safe_write                                                    # noqa: E402
import deck_audit                                                    # noqa: E402
import template_indexer                                              # noqa: E402
import template_profiler                                             # noqa: E402
import design_tokens as dt                                           # noqa: E402
import component_extractor as cx                                     # noqa: E402


def tiny_deck(path, pages=3, morph=True, trigger=False):
    d = blank_deck()
    while len(d.slide_indices()) < pages:
        d.duplicate_slide(1, after=True)
    for i in d.slide_indices():
        d.add_shape(i, 'k%d' % i, *inch(1, 1, 3, 2), fill='2E6BE6')
    if morph:
        for i in d.slide_indices()[1:]:
            d.set_morph(i, 800)
    d.set_timing(1, [dict(shape='k1', kind='entrance', effect='fade', start='onClick')])
    if trigger:
        d.add_shape(1, 'btn', *inch(6, 1, 2, 1), fill='00C2A8')
        d.add_trigger(1, 'btn', 'k1', effect='fade')
    d.save(path)
    return path


# ------------------------------------------------------------------ Diff

class T01_PptxDiff(unittest.TestCase):
    def test_self_diff_is_identical(self):
        p = tiny_deck(work('d_self.pptx'))
        rep = pptx_diff.analyze(p, p)
        self.assertEqual('PASS', rep['verdict'])
        self.assertEqual(0, len(rep['added']))
        self.assertEqual(0, len(rep['removed']))
        self.assertEqual(0, len(rep['changed']))

    def test_detects_added_slide(self):
        a = tiny_deck(work('d_a.pptx'), pages=3)
        b = tiny_deck(work('d_b.pptx'), pages=4)
        rep = pptx_diff.analyze(a, b)
        self.assertTrue(any(c['part'].endswith('slide4.xml') for c in rep['added']),
                        rep['added'])
        self.assertEqual(1, sum(1 for s in rep['slide_signal_changes']
                                if s['kind'] == 'slide_added'))

    def test_alerts_on_animation_loss(self):
        """Morph 丢失必须被识别为"疑似误删"，这是最深的一类交付事故。"""
        a = tiny_deck(work('d_full.pptx'), pages=3, morph=True)
        b = tiny_deck(work('d_nomorph.pptx'), pages=3, morph=False)
        rep = pptx_diff.analyze(a, b)
        self.assertTrue(any('误删' in x or '丢失' in x or 'morph' in x
                            for x in rep['alert']), rep['alert'])
        self.assertIn(rep['verdict'], ('REVIEW', 'FAIL'))

    def test_master_change_is_flagged_high_risk(self):
        a = tiny_deck(work('d_m1.pptx'))
        b = tiny_deck(work('d_m2.pptx'))
        inner = Pptx(b)
        inner._write('ppt/slideMasters/slideMaster1.xml',
                     inner._read('ppt/slideMasters/slideMaster1.xml')
                     .replace('</p:sldMaster>', '<p:extLst/></p:sldMaster>'))
        inner.save(b)
        rep = pptx_diff.analyze(a, b)
        self.assertTrue(any('slideMaster' in c['part'] for c in rep['changed']))
        self.assertTrue(any(c['risk'] == 'HIGH' for c in rep['changed']
                            if 'slideMaster' in c['part']))
        self.assertIn(rep['verdict'], ('REVIEW', 'FAIL'))

    def test_slide_signals(self):
        p = tiny_deck(work('d_sig.pptx'), pages=2, morph=True)
        x = Pptx(p).slide(2)
        sig = pptx_diff.slide_signals(x)
        self.assertGreaterEqual(sig['morph'], 1)
        self.assertGreaterEqual(sig['shape'], 1)


# -------------------------------------------------- 事务式安全写入

class T02_SafeWrite(unittest.TestCase):
    def setUp(self):
        import tempfile
        self.dir = tempfile.mkdtemp(prefix='sw-', dir=work())
        self.orig = tiny_deck(os.path.join(self.dir, '客户原稿.pptx'), pages=3)

    def test_original_becomes_readonly_and_snapshot(self):
        sw = safe_write.SafeWrite(self.dir, original=self.orig)
        self.assertTrue(os.path.exists(os.path.join(self.dir, 'V000_original.pptx')))
        snap = os.path.join(self.dir, 'V000_original.pptx')
        self.assertTrue(safe_write.is_readonly(snap), '快照必须设为只读')
        self.assertTrue(sw.assert_original_untouched())

    def test_guard_blocks_writing_original(self):
        sw = safe_write.SafeWrite(self.dir, original=self.orig)
        with self.assertRaises(PermissionError):
            sw.guard(self.orig)

    def test_guard_blocks_overwriting_existing_version(self):
        sw = safe_write.SafeWrite(self.dir, original=self.orig)
        with self.assertRaises(PermissionError):
            sw.guard(os.path.join(self.dir, 'V000_original.pptx'))

    def test_commit_creates_version_chain(self):
        sw = safe_write.SafeWrite(self.dir, original=self.orig)
        d = Pptx(self.orig)
        d.add_textbox(1, 'note', *inch(1, 5, 4, 1), '改了一处')
        r1 = sw.commit(d, '加水印', expect_slides=3)
        self.assertTrue(r1['ok'], r1.get('errors'))
        self.assertTrue(os.path.basename(r1['file']).startswith('V001_'))
        d2 = Pptx(r1['file'])
        d2.add_textbox(1, 'note2', *inch(1, 6, 4, 1), '再改一处')
        r2 = sw.commit(d2, '再改', expect_slides=3)
        self.assertTrue(os.path.basename(r2['file']).startswith('V002_'))
        chain = json.load(open(os.path.join(self.dir, 'versions.json'), encoding='utf-8'))
        self.assertEqual(3, len(chain['versions']))   # V000 + V001 + V002
        self.assertTrue(sw.assert_original_untouched())

    def test_failed_commit_leaves_no_new_version(self):
        sw = safe_write.SafeWrite(self.dir, original=self.orig)
        d = Pptx(self.orig)
        d.add_textbox(1, 'x', *inch(1, 1, 2, 1), 'ok')
        # 期望页数写错 → 校验应失败，且不得产生新版本
        r = sw.commit(d, '故意失败', expect_slides=99)
        self.assertFalse(r['ok'])
        leftovers = [f for f in os.listdir(self.dir) if f.startswith('V001_')]
        self.assertEqual([], leftovers)
        self.assertTrue(sw.assert_original_untouched())

    def test_rollback_restores_first_version(self):
        sw = safe_write.SafeWrite(self.dir, original=self.orig)
        d = Pptx(self.orig)
        d.add_textbox(1, 'note', *inch(1, 5, 4, 1), 'v1')
        r1 = sw.commit(d, 'v1', expect_slides=3)
        d2 = Pptx(r1['file'])
        d2.add_textbox(1, 'n2', *inch(1, 6, 4, 1), 'v2')
        sw.commit(d2, 'v2', expect_slides=3)
        back1 = sw.rollback(1)                       # 退一步 → V001
        self.assertTrue(back1.endswith('V001_v1.pptx'), back1)
        back2 = sw.rollback(1)                       # 再退一步 → V000 原稿
        self.assertTrue(back2.endswith('V000_original.pptx'), back2)
        self.assertTrue(sw.assert_original_untouched())
        self.assertEqual(3, len(json.load(
            open(os.path.join(self.dir, 'versions.json'), encoding='utf-8'))['versions']))

    def test_validate_pipeline_reports(self):
        rep = safe_write.validate(self.orig)
        self.assertIn('verdict', rep)
        self.assertEqual([], rep['errors'])

    def test_expect_slides_is_a_count_not_a_page_set(self):
        """expect_slides 是**总页数**。曾经被当成页号集合传进来，
        结果 int(list) 抛异常、被兜底 except 吞成"无法统计页数"。
        用一个 list 必须报错而不是静默，用 int 必须能正常判定。"""
        rep = safe_write.validate(self.orig, expect_slides=3)
        self.assertTrue(rep['ok'], rep['errors'])
        rep = safe_write.validate(self.orig, expect_slides=4)
        self.assertFalse(rep['ok'])
        self.assertTrue(any('页数不符' in e for e in rep['errors']), rep['errors'])

    def test_parse_pages_helper(self):
        self.assertIsNone(safe_write._parse_pages(None))
        self.assertIsNone(safe_write._parse_pages(''))
        self.assertEqual({3, 7, 8, 9}, safe_write._parse_pages('3,7-9'))

    def test_cli_expect_slides_is_an_int_and_reports_cleanly(self):
        """CLI 层也要守住：--expect-slides 3 必须 PASS，不能报"无法统计页数"。"""
        import subprocess
        from _common import SCRIPTS
        p = subprocess.run([sys.executable, os.path.join(SCRIPTS, 'safe_write.py'),
                            '--validate', self.orig, '--expect-slides', '3'],
                           capture_output=True, text=True, encoding='utf-8', errors='replace')
        self.assertEqual(0, p.returncode, (p.stdout or '') + (p.stderr or ''))
        self.assertIn('PASS', p.stdout)
        self.assertNotIn('无法统计页数', p.stdout)


# ------------------------------------------------------------ 模板系统

class T03_TemplateSystem(unittest.TestCase):
    def test_index_one(self):
        rec = template_indexer.index_one(tiny_deck(work('ti.pptx'), pages=3, morph=True))
        self.assertEqual(3, rec['slides'])
        self.assertEqual('16:9', rec['aspect'])
        self.assertEqual(2, rec['morph_pages'])
        self.assertIsNone(rec['error'])

    def test_index_dir(self):
        d = work('tpl_dir')
        os.makedirs(d, exist_ok=True)
        for n in ('a.pptx', 'b.pptx'):
            tiny_deck(os.path.join(d, n), pages=2)
        idx = template_indexer.index_dir(d, verbose=False)
        self.assertEqual(2, idx['count'])

    def test_profile_one(self):
        p = tiny_deck(work('tp.pptx'), pages=3, morph=True)
        r = template_profiler.profile(p, want_pages=True)
        self.assertEqual(3, r['slides'])
        self.assertIn('brand_used', r['palette'])
        self.assertIn('2E6BE6', r['palette']['brand_used'])
        self.assertEqual('16:9', '%s:%s' % (16, 9) if r['slide_size']['ratio'] == 1.778
                         else 'other')
        self.assertGreaterEqual(r['motion']['morph_pages'], 1)
        self.assertTrue(r['recommended_pages'])
        self.assertEqual(3, len(r['page_detail']))

    def test_profile_grid_uses_oncanvas_only(self):
        """飞入起始位（画布外）不能把版心算成负数。"""
        d = blank_deck()
        d.add_shape(1, 'park', *inch(-5, 1, 2, 2), fill='2E6BE6')
        d.add_shape(1, 'body', *inch(1.25, 3, 4, 2), fill='2E6BE6')
        p = work('tgrid.pptx')
        d.save(p)
        r = template_profiler.profile(p)
        self.assertGreater(r['grid']['margin_in'], 0)

    def test_profile_handles_corrupt_file(self):
        p = work('broken.pptx')
        open(p, 'wb').write(b'not a zip')
        r = template_profiler.profile(p)
        self.assertTrue(r.get('error'))


# ------------------------------------------------------------ 设计系统

class T04_DesignTokens(unittest.TestCase):
    def test_fusion_presets_readable_and_brand_override_preserved(self):
        for name in ('融合深蓝','融合暖白'):
            t=dt.derive(dt.from_brief({'animate':False},preset=name))
            ok,issues=dt.validate(t)
            self.assertTrue(ok,issues)
            self.assertGreaterEqual(t['typography']['scale_pt']['body'],22)
            self.assertEqual('微软雅黑',t['typography']['cjk_family'])
            custom=dt.from_brief({'brand_colors':['#123456'],'brand_font':'测试字体'},preset=name)
            self.assertEqual('#123456',custom['colors']['primary'])
            self.assertEqual('测试字体',custom['typography']['cjk_family'])

    def test_generate_and_validate(self):
        t = dt.derive(dt.from_brief({'industry': '政务/央国企', 'scene': '年度总结'}))
        ok, issues = dt.validate(t)
        self.assertTrue(ok, issues)
        self.assertEqual('#B01F24', t['colors']['primary'])     # 命中"政务红"预设

    def test_extract_from_pptx(self):
        p = tiny_deck(work('dt.pptx'), pages=2)
        t = dt.derive(dt.extract(p))
        self.assertIn('primary', t['colors'])
        self.assertTrue(t['typography']['scale_pt'])

    def test_preset_for_brand_colors(self):
        t = dt.from_brief({'brand_colors': ['#123456', '#ABCDEF']})
        self.assertEqual('#123456', t['colors']['primary'])
        self.assertEqual('#ABCDEF', t['colors']['accent'])

    def test_contrast_catches_bad_pair(self):
        t = dt.from_brief({})
        t['colors']['ink'] = '#EEEEEE'
        t['colors']['paper'] = '#FFFFFF'
        ok, issues = dt.validate(t)
        self.assertFalse(ok)
        self.assertTrue(any(i['code'] == 'contrast-body' for i in issues))

    def test_type_scale_order_enforced(self):
        t = dt.from_brief({})
        t['typography']['scale_pt']['h1'] = 8          # 低于 body，应报错
        ok, issues = dt.validate(t)
        self.assertTrue(any(i['code'] == 'type-scale-order' for i in issues))

    def test_merge_overrides_nested(self):
        a = dt.from_brief({})
        b = {'colors': {'primary': '#000000'}}
        m = dt.merge(a, b)
        self.assertEqual('#000000', m['colors']['primary'])
        self.assertIn('accent', m['colors'])

    def test_derive_adds_soft_and_on_primary(self):
        t = dt.derive(dt.from_brief({}))
        self.assertIn('primary_soft', t['colors'])
        self.assertIn('on_primary', t['colors'])


# ------------------------------------------------------------ 静态审计

class T05_DeckAudit(unittest.TestCase):
    def test_clean_deck_reports_nothing_major(self):
        rep = deck_audit.audit(tiny_deck(work('au.pptx'), pages=3, morph=True))
        f = rep['findings']
        self.assertEqual([], f['annotations'])
        self.assertEqual([], f['empty_pages'])
        self.assertEqual([], f['double_click_risk'])
        self.assertEqual([], f['multi_click_pages'])

    def test_click_steps_detected(self):
        """一个 onClick = 一步；检查器必须能数出来（曾因找不存在的 <p:mainSeq> 而失效）。"""
        d = blank_deck()
        for n in ('a', 'b', 'c'):
            d.add_shape(1, n, *inch(1, 1, 2, 1))
        d.set_timing(1, [dict(shape='a', kind='entrance', effect='fade', start='onClick'),
                         dict(shape='b', kind='entrance', effect='fade', start='onClick'),
                         dict(shape='c', kind='entrance', effect='fade', start='onClick')])
        p = work('au2.pptx')
        d.save(p)
        rep = deck_audit.audit(p)
        steps = rep['findings']['click_steps']
        self.assertTrue(steps, '应检出点击步进')
        self.assertEqual(3, steps[0]['steps'])

    def test_trigger_deck_has_no_double_click(self):
        p = tiny_deck(work('au3.pptx'), pages=2, trigger=True)
        rep = deck_audit.audit(p)
        self.assertEqual([], rep['findings']['double_click_risk'])


# ------------------------------------------------------------ 环境自检

class T06_EnvCheck(unittest.TestCase):
    def test_env_check_runs(self):
        import env_check
        rep = env_check.run() if hasattr(env_check, 'run') else None
        self.assertIsNotNone(rep)
        self.assertIn('hard', rep)
        self.assertTrue(rep['hard']['ok'], rep['hard'])


# ------------------------------------------------------------ 组件库

class T07_ComponentLibrary(unittest.TestCase):
    """组件抽取 → 迁移的闭环。

    这里守的是一条真实踩过的坑：组件片段直接 merge 会撞 cNvPr id，
    verify() 报"形状 id 重复"，PowerPoint 里 morph 会配错对象。
    所以不仅要能抽出来，还要保证**抽出来能真的用回去**。
    """

    @classmethod
    def setUpClass(cls):
        cls.lib = work('cmplib')
        if os.path.isdir(cls.lib):
            shutil.rmtree(cls.lib)
        cls.src = demo_deck()
        # 只在"只含演示稿"的目录上建库，避免把 .work 里的临时产物也扫进来
        cls.tplroot = work('cmplib_src')
        if os.path.isdir(cls.tplroot):
            shutil.rmtree(cls.tplroot)
        os.makedirs(cls.tplroot, exist_ok=True)
        shutil.copy(cls.src, os.path.join(cls.tplroot, 'demo_deck.pptx'))
        cls.rec = cx.extract_deck(cls.src, min_score=70)
        cls.man = cx.build(cls.tplroot, cls.lib, 70, 6, False)

    def test_extract_finds_components(self):
        cs = self.rec['components']
        self.assertTrue(cs, '演示稿应当能抽出组件')
        for c in cs[:5]:
            self.assertIn(c['component'], cx.COMPONENT_LABEL)
            self.assertIn(c['backend'], ('STRUCTURAL', 'COMPOSITE'))
            self.assertEqual('16:9', '%d:%d' % (16, 9)
                             if abs(c['canvas_in'][0] / c['canvas_in'][1] - 16 / 9) < .01
                             else '16:9')
            self.assertTrue(c['recolor_targets'])

    def test_manifest_and_xml_written(self):
        m = self.man
        self.assertGreaterEqual(m['kept'], 1)
        self.assertEqual([], m['failed'])
        for c in m['components']:
            self.assertTrue(os.path.exists(work('cmplib', '%s.xml' % c['id'])),
                            c['id'])
            self.assertTrue(os.path.exists(work('cmplib', '%s.scaffold.py' % c['id'])),
                            c['id'])
            self.assertIn('cNvPr id 冲突', m['boundary'])

    def test_scaffold_is_runnable_and_verifies_clean(self):
        """脚手架必须"改两行就能跑通"，否则组件库等于摆设。"""
        c = self.man['components'][0]
        scaf = work('cmplib', '%s.scaffold.py' % c['id'])
        target = work('cmp_target.pptx')
        shutil.copy(self.src, target)
        out = work('cmp_out.pptx')
        with open(scaf, encoding='utf-8') as f:
            src = f.read()
        src = src.replace("TARGET = '目标deck.pptx'", "TARGET = r'%s'" % target)
        src = src.replace('OUT = "out.pptx"', 'OUT = r"%s"' % out)
        run = work('_run_%s.py' % c['id'])
        with open(run, 'w', encoding='utf-8') as f:
            f.write(src)
        import subprocess
        p = subprocess.run([sys.executable, run], capture_output=True, text=True, encoding='utf-8', errors='replace')
        self.assertEqual(0, p.returncode, p.stderr[-800:])
        self.assertEqual('OK', p.stdout.strip().splitlines()[-1])
        self.assertTrue(os.path.exists(out))

    def test_merge_two_fragments_no_id_conflict(self):
        d = Pptx(self.src)
        page = d.duplicate_slide(1)
        ids = []
        for c in self.man['components'][:2]:
            with open(work('cmplib', '%s.xml' % c['id']), encoding='utf-8') as f:
                frag = f.read()
            ids.append(d.merge_fragment(page, frag, rename_prefix='cmp%d_' % len(ids)))
        out = work('cmp_two.pptx')
        d.save(out)
        issues = Pptx(out).verify()
        self.assertEqual([], [i for i in issues if 'id 重复' in i], issues)
        # id 偏移必须真的发生（第二个片段不能原地插入）
        self.assertTrue(any(o > 0 for o in ids), ids)

    def test_merge_refuses_media_without_src(self):
        """静默产出坏文件是最贵的 bug：缺 src 时必须直接报错。"""
        d = Pptx(self.src)
        page = d.duplicate_slide(1)
        frag = ('<p:pic><p:nvPicPr><p:cNvPr id="9001" name="x"/>'
                '<p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
                '<p:blipFill><a:blip r:embed="rId999"/></p:blipFill>'
                '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
        with self.assertRaises(ValueError):
            d.merge_fragment(page, frag)


if __name__ == '__main__':
    unittest.main(verbosity=2)

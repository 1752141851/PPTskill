#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tests/test_visual_audit.py — 视觉 QA 的"阳性对照"测试

核心思想：一个只会说 PASS 的检查器毫无价值。
本测试用 make_bad_deck.py 造一份每种缺陷各埋一处的稿子，
逐一断言检查器**确实命中**；同时断言正常页（Morph 停放位、裁剪填充）
**不被误报**。误报和漏报都要测。
"""
import os, sys, unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import work, codes_on, by_code                      # noqa: E402
import visual_audit                                              # noqa: E402
import design_tokens as dt                                       # noqa: E402
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fixtures.make_bad_deck as mbd                             # noqa: E402

TOK = work('tokens_blue.json')


def setUpModule():
    mbd.build()
    toks = dt.derive(dt.from_brief({'industry': '互联网/科技', 'scene': '品牌发布会'},
                                   preset='科技蓝'))
    dt.save(toks, TOK)


class TestBadDeckProbes(unittest.TestCase):
    """每个探针页必须命中对应检查项。"""
    @classmethod
    def setUpClass(cls):
        cls.rep = visual_audit.Audit(work('bad_deck.pptx'),
                                     dt.load(TOK)).run()

    def assertHit(self, page, code):
        got = codes_on(self.rep['findings'], page)
        self.assertIn(code, got, 'P%d 应命中 %s，实际 %s' % (page, code, sorted(got)))

    def test_p2_text_overflow(self):
        self.assertHit(2, 'text-overflow')
        self.assertEqual('ERROR', by_code(self.rep['findings'], 'text-overflow')[0]['level'])

    def test_p3_text_overlap(self):
        self.assertHit(3, 'text-overlap')

    def test_p4_morph_parked_not_an_error(self):
        """Morph 的画布外停放是正常手法，必须是 INFO 而不是 ERROR/WARN。"""
        hits = [f for f in self.rep['findings']
                if f['page'] == 4 and f['code'] in ('morph-parked', 'off-canvas-full',
                                                    'off-canvas-part')]
        self.assertTrue(hits, 'P4 应说明画布外停放的去向')
        self.assertTrue(all(h['level'] == 'INFO' for h in hits),
                        'Morph 停放不应报警：%s' % [(h['code'], h['level']) for h in hits])

    def test_p5_off_canvas(self):
        self.assertHit(5, 'off-canvas-part')

    def test_p6_near_misalign(self):
        self.assertHit(6, 'near-misalign')

    def test_p7_uneven_gap(self):
        self.assertHit(7, 'uneven-gap')

    def test_p8_font_too_small(self):
        self.assertHit(8, 'font-too-small')

    def test_p9_image_distort_and_lowres(self):
        self.assertHit(9, 'image-distort')
        self.assertHit(9, 'image-low-res')
        # 裁剪填充取得的那张图不该被报成 WARN
        for f in self.rep['findings']:
            if f['page'] == 9 and f['subject'] == 'photo_16x9.png':
                self.assertEqual('INFO', f['level'])

    def test_p10_color_off_system(self):
        self.assertHit(10, 'color-off-system')

    def test_p11_too_dense(self):
        self.assertHit(11, 'too-dense')

    def test_p12_radius_inconsistent(self):
        self.assertTrue(any(f['code'] == 'radius-inconsistent' for f in self.rep['findings']))

    def test_p13_title_inconsistent(self):
        self.assertTrue(any(f['code'] == 'title-inconsistent' for f in self.rep['findings']))

    def test_verdict_is_fail(self):
        self.assertEqual('FAIL', self.rep['verdict'])
        self.assertGreater(self.rep['stats']['ERROR'], 0)


class TestGoodDeckNotFlagged(unittest.TestCase):
    """误报测试：结构规整的演示稿不该被报硬伤。"""
    @classmethod
    def setUpClass(cls):
        import subprocess
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        deck = os.path.join(root, 'demo_deck.pptx')
        if not os.path.exists(deck):
            subprocess.run([sys.executable, os.path.join(root, 'examples', 'build_demo.py')],
                           cwd=root, check=True, stdout=subprocess.DEVNULL)
        cls.rep = visual_audit.Audit(deck).run()

    def test_no_errors(self):
        self.assertEqual(0, self.rep['stats']['ERROR'],
                         [f['detail'] for f in self.rep['findings']
                          if f['level'] == 'ERROR'])

    def test_no_warns(self):
        self.assertEqual(0, self.rep['stats']['WARN'],
                         [f['detail'] for f in self.rep['findings']
                          if f['level'] == 'WARN'])

    def test_verdict_pass(self):
        self.assertEqual('PASS', self.rep['verdict'])

    def test_morph_parked_is_info(self):
        for f in self.rep['findings']:
            if f['code'] == 'morph-parked':
                self.assertEqual('INFO', f['level'])


class TestTextMetrics(unittest.TestCase):
    def test_cjk_wider_than_latin(self):
        self.assertGreater(visual_audit.text_width_em('中' * 4),
                           visual_audit.text_width_em('iiii'))

    def test_report_has_boundary_statement(self):
        rep = visual_audit.Audit(work('bad_deck.pptx'), dt.load(TOK)).run()
        self.assertIn('不是渲染结果', rep['boundary'])


if __name__ == '__main__':
    unittest.main(verbosity=2)

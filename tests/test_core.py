#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tests/test_core.py — 生成库核心行为回归（v3.0）

覆盖：底稿 / 复制页 / Morph / 时序 / 触发器 / 媒体 / 备注 / 3D / 自绘路径 /
      图片 / 保存重开 / 静态自检
这些断言全部是**结构级**的（直接查 XML），不依赖 PowerPoint 是否安装。
实机验证（真 PowerPoint 打开、导出、看动画）由 com_probe.py 单独负责。
"""
import os, re, sys, json, unittest, zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import blank_deck, work, demo_deck, make_png_suite   # noqa: E402
from pptx_effects import Pptx, inch, image_px                      # noqa: E402


class T01_BlankDeck(unittest.TestCase):
    def test_blank_is_16_9_and_openable(self):
        d = blank_deck()
        self.assertEqual([1], d.slide_indices())
        self.assertEqual((12192000, 6858000), (d.cw, d.ch))
        p = work('t_blank.pptx')
        d.save(p)
        with zipfile.ZipFile(p) as z:
            self.assertIn('[Content_Types].xml', z.namelist())
            self.assertIn('ppt/slides/slide1.xml', z.namelist())
        self.assertEqual([], Pptx(p).verify())

    def test_inch_helper(self):
        self.assertEqual((914400, 4572000), inch(1, 5))


class T02_DuplicateSlide(unittest.TestCase):
    def test_duplicate_and_order(self):
        d = blank_deck()
        d.add_textbox(1, 'a', *inch(1, 1, 2, 1), 'A')
        d.duplicate_slide(1)
        d.duplicate_slide(2)
        self.assertEqual([1, 2, 3], d.slide_indices())
        # 复制后放映顺序应同步
        self.assertEqual([1, 2, 3], d.order())
        self.assertEqual([], d.verify())

    def test_duplicate_range_and_delete(self):
        d = blank_deck()
        d.duplicate_range(1, 4)              # 共 5 页
        self.assertEqual(5, len(d.slide_indices()))
        d.delete_slide(3)
        self.assertNotIn(3, d.slide_indices())
        self.assertEqual([], d.verify())

    def test_duplicate_isolates_shapes(self):
        """复制页后再改新页，不应影响原页。"""
        d = blank_deck()
        d.add_shape(1, 'box', *inch(1, 1, 2, 2), fill='FF0000')
        d.duplicate_slide(1)
        d.set_position(2, 'box', x=inch(5)[0])
        self.assertEqual(int(1 * 914400), d.shapes(1)[0]['x'])
        self.assertEqual(int(5 * 914400), d.shapes(2)[0]['x'])


class T03_Morph(unittest.TestCase):
    def test_morph_structure(self):
        d = blank_deck()
        d.duplicate_slide(1)
        d.add_shape(2, 'k', *inch(1, 1, 2, 2), fill='2E6BE6')
        d.set_morph(2, 1500)
        x = d.slide(2)
        self.assertIn('<mc:AlternateContent', x)
        self.assertIn('p159:morph', x)                     # Choice 分支
        self.assertIn('p:fade', x)                         # Fallback 分支
        self.assertIn('option="byObject"', x)

    def test_morph_element_order(self):
        """<p:sld> 子元素顺序必须是 cSld → clrMapOvr → transition → timing。"""
        d = blank_deck()
        d.duplicate_slide(1)
        d.add_shape(2, 'k', *inch(1, 1, 2, 2))
        d.set_timing(2, [dict(shape='k', kind='entrance', effect='fade', start='onClick')])
        d.set_morph(2, 800)
        x = d.slide(2)
        i_clr = x.find('clrMapOvr')
        i_tr = x.find('<p:transition')
        i_tm = x.find('<p:timing>')
        self.assertGreater(i_tr, i_clr)
        self.assertGreater(i_tm, i_tr)

    def test_morph_then_transition_replace(self):
        d = blank_deck()
        d.duplicate_slide(1)
        d.set_morph(2, 800)
        d.set_transition(2, 'fade', 400)
        x = d.slide(2)
        self.assertIn('<p:fade', x)
        self.assertNotIn('p159:morph', x)      # 不能同时存在两个转场


class T04_Timing(unittest.TestCase):
    def _deck(self):
        d = blank_deck()
        d.duplicate_slide(1)
        for n in ('a', 'b', 'c'):
            d.add_shape(2, n, *inch(1, 1, 2, 1), fill='2E6BE6')
        return d

    def test_preset_class_short_codes(self):
        d = self._deck()
        d.set_timing(2, [dict(shape='a', kind='entrance', effect='fade', start='onClick')])
        x = d.slide(2)
        self.assertIn('presetClass="entr"', x)
        self.assertNotIn('presetClass="entrance"', x)

    def test_single_timing_block(self):
        """多次写入不能产生第二个 <p:timing>。"""
        d = self._deck()
        d.set_timing(2, [dict(shape='a', kind='entrance', effect='fade', start='onClick')])
        d.set_timing(2, [dict(shape='b', kind='entrance', effect='fade', start='after')],
                     replace=False)
        x = d.slide(2)
        self.assertEqual(1, x.count('<p:timing>'))

    def test_timing_roundtrip_parse(self):
        d = self._deck()
        d.set_timing(2, [dict(shape='a', kind='entrance', effect='fade', start='onClick'),
                         dict(shape='b', kind='exit', effect='flyOut', start='after')])
        parsed = d.parse_timing(2)
        self.assertTrue(parsed)

    def test_main_seq_one_group_per_click(self):
        """核心语义：一个 onClick = 一个顶层组 = 一次点击。

        语料实测（SS19：8 个 clickEffect 对应 8 个顶层 par）证明结构如此。
        v2 曾把多个 onClick 塞进同一组 → 点一次全部一起出现。
        """
        d = self._deck()
        d.set_timing(2, [dict(shape='a', kind='entrance', effect='fade', start='onClick'),
                         dict(shape='b', kind='entrance', effect='fade', start='onClick'),
                         dict(shape='c', kind='entrance', effect='fade', start='onClick')])
        x = d.slide(2)
        groups = re.findall(
            r'<p:par><p:cTn id="\d+" fill="hold">\s*<p:stCondLst>\s*'
            r'<p:cond delay="indefinite"', x)
        self.assertEqual(3, len(groups), '三个 onClick 应该产生三个点击步')
        self.assertEqual(3, x.count('nodeType="clickEffect"'))
        self.assertEqual(1, x.count('evt="onBegin"'), '只有第一组带 onBegin')

    def test_with_after_join_same_group(self):
        """with/after 必须并进同一步，否则"点一次，三张卡片同时进场"会变成点三次。"""
        d = self._deck()
        d.set_timing(2, [dict(shape='a', kind='entrance', effect='fade', start='onClick'),
                         dict(shape='b', kind='entrance', effect='fade', start='with'),
                         dict(shape='c', kind='entrance', effect='fade', start='after')])
        x = d.slide(2)
        self.assertEqual(1, len(re.findall(
            r'<p:par><p:cTn id="\d+" fill="hold">\s*<p:stCondLst>\s*'
            r'<p:cond delay="indefinite"', x)))
        self.assertEqual(1, x.count('nodeType="clickEffect"'))
        self.assertEqual(1, x.count('nodeType="withEffect"'))
        self.assertEqual(1, x.count('nodeType="afterEffect"'))


class T05_Trigger(unittest.TestCase):
    def _deck(self):
        d = blank_deck()
        d.duplicate_slide(1)
        d.add_shape(2, 'btn', *inch(1, 3, 2, 1), fill='2E6BE6')
        d.add_shape(2, 'face', *inch(5, 2, 4, 3), fill='00C2A8')
        return d

    def test_trigger_uses_interactive_seq(self):
        d = self._deck()
        d.add_trigger(2, 'btn', 'face', effect='fade')
        x = d.slide(2)
        self.assertIn('nodeType="interactiveSeq"', x)

    def test_trigger_click_condition_not_duplicated(self):
        """onClick 只能出现在 interactiveSeq 根 cTn 上，写两层会变成"要按两次"。"""
        d = self._deck()
        d.add_trigger(2, 'btn', 'face', effect='fade')
        x = d.slide(2)
        for blk in re.findall(r'<p:seq\b[^>]*nodeType="interactiveSeq"[\s\S]*?</p:seq>', x):
            self.assertEqual(1, len(re.findall(r'<p:cond\s+evt="onClick"', blk)),
                             'interactiveSeq 内 onClick 数量应为 1')

    def test_two_triggers_two_targets_one_click(self):
        """同一按钮点击后带出两个效果：应合并进同一个 interactiveSeq（一次点击全出）。"""
        d = self._deck()
        d.add_shape(2, 'face2', *inch(5, 5, 3, 1.5), fill='F2A33C')
        d.add_trigger(2, 'btn', 'face', effect='fade')
        d.add_trigger(2, 'btn', 'face2', effect='wipe')
        x = d.slide(2)
        self.assertEqual(1, len(re.findall(r'nodeType="interactiveSeq"', x)))
        seq = [b for b in re.findall(r'<p:seq\b[^>]*>[\s\S]*?</p:seq>', x)
               if 'interactiveSeq' in b][0]
        self.assertEqual(2, seq.count('<p:animEffect'))

    def test_two_buttons_two_sequences(self):
        """两个不同按钮 → 两个独立 interactiveSeq。"""
        d = self._deck()
        d.add_shape(2, 'btn2', *inch(1, 5, 2, 1), fill='F2A33C')
        d.add_trigger(2, 'btn', 'face', effect='fade')
        d.add_trigger(2, 'btn2', 'face', effect='wipe')
        x = d.slide(2)
        self.assertEqual(2, len(re.findall(r'nodeType="interactiveSeq"', x)))


class T06_MediaAndNotes(unittest.TestCase):
    VIDEO_PIC = (
        '<p:pic><p:nvPicPr><p:cNvPr id="{id}" name="{name}"/>'
        '<p:cNvPicPr/><p:nvPr><a:videoFile r:link="rIdV"/></p:nvPr></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        '<p:spPr>{xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:video><p:cMediaNode vol="80000"><p:cTn id="7" dur="8000" fill="hold">'
        '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
        '<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/>'
        '</p:tgtEl></p:cond></p:endCondLst></p:cTn>'
        '<p:tgtEl><p:spTgt spid="{id}"/></p:tgtEl></p:cMediaNode></p:video></p:pic>')

    def _deck_with_video(self):
        d = blank_deck()
        d.duplicate_slide(1)
        sid = d._next_sp_id(2)
        d._into_sptree(2, self.VIDEO_PIC.format(
            id=sid, name='片子', xfrm=d._xfrm(*inch(1, 1, 4, 3))))
        return d

    def test_set_video_autoplay(self):
        d = self._deck_with_video()
        d.set_video(2, '片子', autoplay=True, loop=True)
        x = d.slide(2)
        self.assertIn('repeatCount="indefinite"', x)
        self.assertRegex(x, r'<p:video>\s*<p:cMediaNode[^>]*>\s*<p:cTn[^>]*>\s*'
                            r'<p:stCondLst>\s*<p:cond delay="0"/>')

    def test_set_audio_stop_on_slide_change(self):
        d = self._deck_with_video()
        blk = d.slide(2).replace('<p:video>', '<p:audio>').replace('</p:video>', '</p:audio>')
        d.put_slide(2, blk)
        d.set_audio(2, '片子', autoplay=False, stop_on_slide_change=True)
        x = d.slide(2)
        self.assertIn('onStopAudio', x)
        self.assertIn('delay="indefinite"', x)

    def test_set_notes_creates_part(self):
        d = blank_deck()
        d.set_notes(1, '这是演讲者备注')
        names = d.names()
        self.assertTrue(any(re.match(r'ppt/notesSlides/notesSlide\d+\.xml$', n) for n in names))
        p = work('t_notes.pptx')
        d.save(p)
        self.assertEqual([], Pptx(p).verify())
        with zipfile.ZipFile(p) as z:
            body = ''.join(z.read(n).decode('utf-8', 'ignore')
                           for n in z.namelist() if 'notesSlide' in n)
        self.assertIn('这是演讲者备注', body)


class T07_Geometry(unittest.TestCase):
    def test_diverging_and_3d_order(self):
        d = blank_deck()
        d.add_shape(1, 'bar', *inch(2, 2, 3, 1), fill='4472C4')
        d.set_3d(1, 'bar', lon=25, lat=12, bevel=63500)
        blk = [s for s in re.findall(r'<p:sp>[\s\S]*?</p:sp>', d.slide(1))
               if 'bar' in s][0]
        sp_pr = re.search(r'<p:spPr>([\s\S]*?)</p:spPr>', blk).group(1)
        self.assertIn('<a:scene3d>', sp_pr)
        self.assertLess(sp_pr.find('<a:solidFill'), sp_pr.find('<a:scene3d'))

    def test_set_custgeom(self):
        d = blank_deck()
        d.add_shape(1, 'ring', *inch(4, 2, 3, 3), fill='00C2A8')
        d.set_custgeom(1, 'ring', [(0, 0), (100000, 0), (100000, 100000), (0, 100000)])
        blk = [s for s in re.findall(r'<p:sp>[\s\S]*?</p:sp>', d.slide(1))
               if 'ring' in s][0]
        self.assertIn('<a:custGeom>', blk)
        self.assertIn('<a:pathLst>', blk)

    def test_pseudo_rotation_accumulates(self):
        d = blank_deck()
        d.duplicate_range(1, 3)
        d.add_shape(1, 'disc', *inch(4, 2, 3, 3), fill='2E6BE6')
        d.pseudo_rotation(1, 'disc', total_deg=360, steps=4, dur_ms=1000)
        rots = []
        for i in d.slide_indices():
            for s in d.shapes(i):
                if s['name'] == 'disc':
                    rots.append(round(s['rot']))
        self.assertEqual(4, len(rots))
        self.assertNotEqual(rots[0], rots[1])
        self.assertEqual([], d.verify())


class T08_Images(unittest.TestCase):
    def test_add_picture_parts(self):
        d = blank_deck()
        img = make_png_suite()['photo']
        d.add_picture(1, img, *inch(1, 1, 4, 2.25), name='封面图')
        names = d.names()
        self.assertTrue(any(n.startswith('ppt/media/image') for n in names))
        ct = d._read('[Content_Types].xml')
        self.assertIn('Extension="png"', ct)
        rels = d._read('ppt/slides/_rels/slide1.xml.rels')
        self.assertIn('relationships/image', rels)
        p = work('t_img.pptx')
        d.save(p)
        self.assertEqual([], Pptx(p).verify())

    def test_add_picture_keeps_ratio(self):
        d = blank_deck()
        img = make_png_suite()['wide']            # 400×100 = 4:1
        d.add_picture(1, img, *inch(1, 1, 4, 4))  # 给 4×4，应被修正为 4×1
        s = [x for x in d.shapes(1) if x['kind'] == 'pic'][0]
        self.assertAlmostEqual(4.0, s['cx'] / 914400.0, places=2)
        self.assertAlmostEqual(1.0, s['cy'] / 914400.0, places=2)

    def test_add_rect_picture_uses_crop(self):
        d = blank_deck()
        img = make_png_suite()['photo']            # 16:9
        d.add_rect_picture(1, img, *inch(1, 1, 4, 4))
        blk = re.findall(r'<p:pic>[\s\S]*?</p:pic>', d.slide(1))[0]
        self.assertIn('srcRect', blk)              # 走裁剪而不是拉伸

    def test_image_px_reads_png(self):
        img = make_png_suite()['square']
        self.assertEqual((300, 300), image_px(img))


class T09_SaveReopenVerify(unittest.TestCase):
    def test_roundtrip_preserves_parts(self):
        d = blank_deck()
        d.duplicate_slide(1)
        d.add_shape(2, 'k', *inch(1, 1, 2, 2), fill='2E6BE6')
        d.set_morph(2, 700)
        d.set_timing(2, [dict(shape='k', kind='entrance', effect='fade', start='onClick')])
        p = work('t_rt.pptx')
        d.save(p)
        e = Pptx(p)
        self.assertEqual(d.slide_indices(), e.slide_indices())
        self.assertIn('p159:morph', e.slide(2))
        self.assertIn('presetClass="entr"', e.slide(2))

    def test_verify_catches_broken_xml(self):
        d = blank_deck()
        d.put_slide(1, d.slide(1).replace('</p:sld>', ''))     # 制造不良构
        issues = d.verify()
        self.assertTrue(any('不良构' in i for i in issues))

    def test_verify_catches_missing_bodypr(self):
        d = blank_deck()
        d.add_textbox(1, 'x', *inch(1, 1, 2, 1), 'hi')
        # 整段摘掉 bodyPr（不是改成非法标签，那样会先被良构性检查抓走）
        d.put_slide(1, re.sub(r'<a:bodyPr\b[^>]*/>|<a:bodyPr\b[^>]*>.*?</a:bodyPr>', '',
                              d.slide(1), flags=re.S))
        self.assertTrue(any('bodyPr' in i for i in d.verify()))

    def test_verify_catches_duplicate_ids(self):
        d = blank_deck()
        d.add_shape(1, 'a', *inch(1, 1, 2, 2))
        d.add_shape(1, 'b', *inch(4, 1, 2, 2))
        x = d.slide(1)
        ids = re.findall(r'<p:cNvPr\b[^>]*\bid="(\d+)"[^>]*\bname="(a|b)"', x)
        self.assertEqual(2, len(ids))
        x = x.replace('id="%s" name="b"' % ids[1][0], 'id="%s" name="b"' % ids[0][0])
        d.put_slide(1, x)
        self.assertTrue(any('重复' in i for i in d.verify()))

    def test_verify_catches_uncovered_part(self):
        d = blank_deck()
        # 用一个 [Content_Types].xml 里没有 Default 的扩展名
        d.parts['ppt/media/blob.zzz'] = b'\x00\x01'
        self.assertTrue(any('Content_Types' in i for i in d.verify()))

    def test_verify_ignores_zip_directory_entries(self):
        """zip 目录条目（'ppt/'、'ppt/slides/_rels/' 等）不是 OPC part。

        PowerPoint 自己导出的文件普遍带目录条目。若把它们也拿去查
        Content_Types 覆盖，会对完全正常的文件刷出一屏假告警——
        校验器一开始误报，用户就会开始忽略它。这是最坏的失效方式。
        """
        d = blank_deck()
        for n in ('ppt/', 'ppt/slides/', 'ppt/slides/_rels/', 'docProps/',
                  '_rels/', 'ppt/theme/'):
            d.parts[n] = b''
        issues = d.verify()
        self.assertEqual([], [i for i in issues if 'Content_Types' in i], issues)

    def test_verify_still_catches_real_uncovered_part_with_dirs_present(self):
        """跳过目录条目不能把真问题一起放过。"""
        d = blank_deck()
        d.parts['ppt/'] = b''
        d.parts['ppt/media/blob.zzz'] = b'\x00\x01'
        self.assertTrue(any('blob.zzz' in i for i in d.verify()))


class T10_DemoDeckIntegration(unittest.TestCase):
    def test_demo_builds_and_verifies(self):
        p = demo_deck()
        d = Pptx(p)
        self.assertGreaterEqual(len(d.slide_indices()), 8)
        self.assertEqual([], d.verify())
        morph_pages = [i for i in d.slide_indices() if 'p159:morph' in d.slide(i)]
        self.assertGreaterEqual(len(morph_pages), 6)
        trig_pages = [i for i in d.slide_indices()
                      if 'nodeType="interactiveSeq"' in d.slide(i)]
        self.assertGreaterEqual(len(trig_pages), 2)


if __name__ == '__main__':
    unittest.main(verbosity=2)

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tests/test_rework.py — REWORK（改造已有 deck）能力测试（v3.0 新增）

守的是三件事，都是"改造别人的 PPT"时真正会翻车的地方：

1. **就地换图不能破坏 morph**
   morph 靠对象身份配对。删掉旧图再插新图，形状 id 变了，平滑切换就配不上。
   replace_media 只换媒体字节、不动形状，这里验证身份确实没变。

2. **换图不能把格式搞混**
   "后缀是 png、内容是 jpeg"的文件 PowerPoint 打不开。这类错误不能靠猜，
   必须直接报错。

3. **ZIP 目录项不能被当成文件**
   这是本项目踩过三次的同一个坑：'ppt/media/' 是目录项不是文件，
   放进统计就会得到"孤儿媒体 1 个 / 0.0 MB（文件名为空）""版式 28 个"（实际 14）
   这类每次都会出现的假警报。PowerPoint 存盘的文件几乎都带目录项，
   所以必须在每个消费者里显式排除。
"""
import os
import shutil
import sys
import unittest
import zipfile

from _common import blank_deck, work, write_png                 # noqa: E402
from pptx_effects import Pptx, inch, image_px, image_px_bytes   # noqa: E402
import deck_audit                                               # noqa: E402
import pptx_forensics                                          # noqa: E402


def _png(path, w, h, rgb=(46, 107, 230)):
    return write_png(work(path), w, h, rgb)


def rework_deck(path, heroes=3):
    """造一份"有图 + 有 morph + 有动效"的小 deck，作为改造对象。"""
    d = blank_deck()
    d.duplicate_range(1, heroes - 1)
    img = _png('rw_hero_200.png', 200, 200, (46, 107, 230))
    for i in d.slide_indices():
        d.add_picture(i, img, *inch(1, 1, 3, 3), name='hero')
        d.add_shape(i, 'victim%d' % i, *inch(6, 1, 2, 1), fill='00C2A8')
    for i in d.slide_indices()[1:]:
        d.set_morph(i, 800)
    # 第 1 页给 victim1 挂一个入场动画（后面用来做"误删"正面控制）
    d.set_timing(1, [dict(shape='victim1', kind='entrance', effect='fade',
                          start='onClick')])
    d.save(path)
    return path


def add_zip_dir_entry(src, dst):
    """把 src 复制成 dst，并额外写入 'ppt/media/' 目录项。

    PowerPoint 存盘时普遍会写目录项，各工具必须容忍它。
    """
    with zipfile.ZipFile(src) as z:
        items = [(n, z.read(n)) for n in z.namelist()]
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('ppt/media/', b'')          # 目录项：名字以 / 结尾，内容为空
        for n, b in items:
            z.writestr(n, b)
    return dst


# ------------------------------------------------------------ 图片尺寸读取

class T01_ImagePxBytes(unittest.TestCase):
    def test_bytes_and_path_agree(self):
        """image_px_bytes 与 image_px 必须给出同一结果（同一套判定逻辑）。"""
        suite = {'sq': _png('rw_ipx_sq.png', 300, 300),
                 'wide': _png('rw_ipx_wide.png', 400, 100),
                 'tall': _png('rw_ipx_tall.png', 120, 480)}
        for name, p in suite.items():
            with open(p, 'rb') as f:
                data = f.read()
            self.assertEqual(image_px(p), image_px_bytes(data), name)

    def test_garbage_returns_none_not_a_guess(self):
        """读不出来就必须返回 (None, None)——宁可说不知道，也不能编一个尺寸。"""
        self.assertEqual((None, None), image_px_bytes(b''))
        self.assertEqual((None, None), image_px_bytes(b'not an image at all'))
        self.assertEqual((None, None), image_px_bytes(b'\x89PNG\r\n\x1a\nshort'))


# ------------------------------------------------------------ 就地换图

class T02_ReplaceMedia(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.src = rework_deck(work('rw_base.pptx'))
        cls.sq = _png('rw_new_300.png', 300, 300, (12, 160, 120))

    def _fresh(self):
        p = work('rw_swap.pptx')
        shutil.copy2(self.src, p)
        return Pptx(p)

    def test_swap_keeps_shape_identity_and_morph(self):
        """核心断言：换图后形状身份与 morph 一个字都不能动。"""
        d = self._fresh()
        before = [(s['name'], s['id'], s['x'], s['y'], s['cx'], s['cy'])
                  for s in d.shapes(2)]
        morph_before = d.slide(2).count('p159:morph')
        ctn_before = d.slide(2).count('<p:cTn')

        with open(self.sq, 'rb') as f:
            info = d.replace_media(2, 'hero', f.read())

        self.assertTrue(info['ok'])
        self.assertEqual('png', info['ext'])
        self.assertEqual((200, 200), info['old_px'])
        self.assertEqual((300, 300), info['new_px'])
        self.assertEqual('', info['warn'])
        self.assertEqual(1, info['shared'], '本小 deck 里该图只被 1 页引用')

        after = [(s['name'], s['id'], s['x'], s['y'], s['cx'], s['cy'])
                 for s in d.shapes(2)]
        self.assertEqual(before, after, '形状 id/名称/位置必须完全不变')
        self.assertEqual(morph_before, d.slide(2).count('p159:morph'))
        self.assertEqual(ctn_before, d.slide(2).count('<p:cTn'))

    def test_only_media_part_changed_on_disk(self):
        """落盘后：除媒体部件外，其他 part 的字节必须一个都没变。"""
        d = self._fresh()
        before = {n: b for n, b in d.parts.items()}
        with open(self.sq, 'rb') as f:
            info = d.replace_media(2, 'hero', f.read())
        out = work('rw_swap_out.pptx')
        d.save(out)
        after = Pptx(out).parts
        changed = {n for n in set(before) | set(after)
                   if before.get(n) != after.get(n)}
        self.assertEqual({info['media_part']}, changed, changed)

    def test_rejects_format_mismatch(self):
        """png 部件里塞 jpeg 字节 → 必须报错，不能产出打不开的文件。"""
        d = self._fresh()
        jpeg = b'\xff\xd8\xff\xe0' + b'\x00' * 64
        with self.assertRaises(ValueError) as cm:
            d.replace_media(2, 'hero', jpeg)
        self.assertIn('格式不符', str(cm.exception))

    def test_rejects_wrong_extension_bytes(self):
        d = self._fresh()
        with self.assertRaises(ValueError):
            d.replace_media(2, 'hero', b'GIF89a' + b'\x00' * 32)

    def test_rejects_non_bitmap_media(self):
        """音频/视频/wdp 不能"就地换图"，必须明确拒绝并给出替代方案。

        注意：add_picture 每页各写一份媒体部件，所以必须把**所有**位图连同
        rels 一起改名——只改第一个会改到别的页的图，测试就变成了空转。
        """
        d = self._fresh()
        ren = {}
        for n in list(d.parts):
            if n.startswith('ppt/media/') and not n.endswith('/'):
                newp = n.rsplit('.', 1)[0] + '.wdp'
                ren[os.path.basename(n)] = os.path.basename(newp)
                d.parts[newp] = d.parts.pop(n)
        self.assertTrue(ren, '应有媒体部件可改名')
        for rp in [x for x in list(d.parts) if x.endswith('.rels')]:
            txt = d.parts[rp]
            for a, b in ren.items():
                txt = txt.replace(a.encode(), b.encode())
            d.parts[rp] = txt
        with self.assertRaises(ValueError) as cm:
            d.replace_media(2, 'hero', b'\x89PNG\r\n\x1a\n' + b'\x00' * 40)
        self.assertIn('不支持', str(cm.exception))

    def test_aspect_change_warns_then_raises_with_keep_size(self):
        """比例变了 morph 会拉伸：默认告警，keep_size=True 时直接拒绝。"""
        d = self._fresh()
        flat = _png('rw_flat_400x100.png', 400, 100, (200, 60, 60))
        with open(flat, 'rb') as f:
            data = f.read()
        info = d.replace_media(2, 'hero', data)
        self.assertTrue(info['warn'], '长宽比变化必须先告警')
        d2 = self._fresh()
        with self.assertRaises(ValueError):
            d2.replace_media(2, 'hero', data, keep_size=True)

    def test_missing_shape_raises(self):
        d = self._fresh()
        with open(self.sq, 'rb') as f:
            data = f.read()
        with self.assertRaises(KeyError):
            d.replace_media(2, '不存在的形状', data)
        with self.assertRaises(KeyError):
            d.replace_media(2, 'hero', data, nth=7)


# ------------------------------------------------- 误删动效必须被拦（正面控制）

class T03_OrphanAnimationGuard(unittest.TestCase):
    def test_deleting_animated_shape_is_caught(self):
        """删掉带动效的形状却不清理 timing → verify() 必须报出来。

        这是 REWORK 最容易出的事故：页面看着完全正常，但 PowerPoint
        要么提示"内容有问题"，要么静默跳过整页动画。
        """
        d = Pptx(rework_deck(work('rw_orphan.pptx')))
        d.delete_shape(1, 'victim1')
        out = work('rw_orphan_bad.pptx')
        d.save(out)
        issues = Pptx(out).verify()
        self.assertTrue(any('不存在的形状' in i for i in issues), issues)

    def test_resync_timing_clears_the_orphan(self):
        """正确做法（先删形状、再 resync）必须干净通过。"""
        d = Pptx(rework_deck(work('rw_orphan2.pptx')))
        d.delete_shape(1, 'victim1')
        d.resync_timing(1)
        out = work('rw_orphan_ok.pptx')
        d.save(out)
        self.assertEqual([], Pptx(out).verify())

    def test_orphan_check_does_not_fire_on_healthy_deck(self):
        """反向断言：正常的 deck 不能被误报（否则这条检查会被忽略）。"""
        self.assertEqual([], Pptx(work('rw_base.pptx')).verify())


# ------------------------------------------------- ZIP 目录项不能被当成文件

class T04_ZipDirectoryEntries(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.plain = rework_deck(work('rw_plain.pptx'))
        cls.withdir = add_zip_dir_entry(cls.plain, work('rw_withdir.pptx'))

    def test_deck_audit_reports_no_phantom_orphan_media(self):
        """带目录项的文件不能报"孤儿媒体 1 个（文件名为空）"。"""
        rep = deck_audit.audit(self.withdir, verbose=False)
        om = rep['findings']['orphan_media']
        self.assertEqual(0, om['count'], om)
        self.assertEqual([], om['files'])
        self.assertNotIn('', om['files'])

    def test_deck_audit_same_result_with_and_without_dir_entry(self):
        a = deck_audit.audit(self.plain, verbose=False)['findings']
        b = deck_audit.audit(self.withdir, verbose=False)['findings']
        self.assertEqual(a['orphan_media']['count'], b['orphan_media']['count'])

    def test_forensics_counts_real_masters_and_layouts(self):
        """母版/版式数不能被 _rels 与目录项翻倍。"""
        rep = pptx_forensics.PptxForensics(self.withdir).report()
        with zipfile.ZipFile(self.withdir) as z:
            names = z.namelist()
        want_m = len([n for n in names
                      if n.startswith('ppt/slideMasters/') and n.endswith('.xml')
                      and '/_rels/' not in n])
        want_l = len([n for n in names
                      if n.startswith('ppt/slideLayouts/') and n.endswith('.xml')
                      and '/_rels/' not in n])
        self.assertEqual(want_m, rep['masters'])
        self.assertEqual(want_l, rep['layouts'])
        self.assertEqual(1, rep['masters'])
        self.assertNotIn('ppt/media/', rep['media']['counts'])
        self.assertGreater(rep['media']['counts'].get('png', 0), 0)

    def test_forensics_media_counts_real_files_only(self):
        rep = pptx_forensics.PptxForensics(self.withdir).report()
        total = sum(rep['media']['counts'].values())
        with zipfile.ZipFile(self.withdir) as z:
            real = [n for n in z.namelist()
                    if n.startswith('ppt/media/') and not n.endswith('/')]
        self.assertEqual(len(real), total)

    def test_verify_ignores_dir_entries_here_too(self):
        self.assertEqual([], Pptx(self.withdir).verify())


if __name__ == '__main__':
    unittest.main(verbosity=2)

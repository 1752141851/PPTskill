#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tests/test_render_compare.py — 渲染对比回归（v3.0）

为什么这部分要单独、认真地测
    render_compare.py 里最危险的不是"网页好不好看"，而是**PNG 解码器**。
    它要反过滤（Sub/Up/Average/Paeth）——这四种过滤只要有一点错，
    解出来的画面就是花的，而"花掉的画面"看起来仍然像一张图：
    对比结果会安静地给出错误结论，没有任何异常。这是最坏的一类 bug。

    所以这里用**正向过滤器**（按 PNG 规范独立实现一份编码器）造出
    已知像素的 PNG，再解码回来逐字节比对——ground truth 来自原始像素，
    不是来自解码器自己。
    另加真实素材（Windows 图标 / 真实封面 PNG）的解码合理性检查，
    以及一条"故意把 Paeth 写错，确认检查指标会爆"的反向验证。
"""
import os
import re
import sys
import zlib
import shutil
import struct
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import work, blank_deck, demo_deck, write_png   # noqa: E402
from pptx_effects import Pptx, inch                          # noqa: E402
import render_compare as rc                                  # noqa: E402

REF = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'fixtures', 'ref')


# ============================================================
#  独立实现的正向过滤器 + PNG 打包（只用于测试，与被测代码无关）
# ============================================================

def _paeth(a, b, c):
    p = a + b - c
    pa = abs(p - a)
    pb = abs(p - b)
    pc = abs(p - c)
    if pa <= pb and pa <= pc:
        return a
    return b if pb <= pc else c


_FILTERS = {'none': 0, 'sub': 1, 'up': 2, 'avg': 3, 'paeth': 4}


def png_encode(path, w, h, samples, ct=2, bd=8, plte=None, trns=None, filt='auto'):
    """按 PNG 规范正向过滤并打包（测试专用，独立于被测解码器）。"""
    ch = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}[ct]
    sb = bd // 8                          # 每样本字节数
    stride = w * ch * sb
    bpp = ch * sb
    assert len(samples) == h * stride, (len(samples), h * stride, w, h, ct, bd)

    scan = bytearray()
    prev = bytes(stride)
    for y in range(h):
        line = bytes(samples[y * stride:(y + 1) * stride])
        if filt == 'auto':
            ft = y % 5
        elif isinstance(filt, int):
            ft = filt
        else:
            ft = _FILTERS[filt]
        f = bytearray(stride)
        for i in range(stride):
            a = line[i - bpp] if i >= bpp else 0
            b = prev[i]
            c = prev[i - bpp] if i >= bpp else 0
            x = line[i]
            if ft == 0:
                v = x
            elif ft == 1:
                v = x - a
            elif ft == 2:
                v = x - b
            elif ft == 3:
                v = x - ((a + b) >> 1)
            else:
                v = x - _paeth(a, b, c)
            f[i] = v & 255
        scan.append(ft)
        scan += f
        prev = line

    def chunk(tag, data):
        body = tag + data
        return (struct.pack('>I', len(data)) + body +
                struct.pack('>I', zlib.crc32(body) & 0xffffffff))

    blob = rc.PNG_SIG + chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, bd, ct, 0, 0, 0))
    if plte:
        blob += chunk(b'PLTE', plte)
    if trns:
        blob += chunk(b'tRNS', trns)
    blob += chunk(b'IDAT', zlib.compress(bytes(scan), 6)) + chunk(b'IEND', b'')
    with open(path, 'wb') as fo:
        fo.write(blob)
    return path


def _pattern_rgb(w, h):
    """确定性的多样性图案（含陡变与平坦区，能压出各种过滤器）。"""
    buf = bytearray()
    for y in range(h):
        for x in range(w):
            if (x // 9 + y // 7) % 3 == 0:
                buf += bytes(((x * 7) % 256, (y * 11) % 256, (x * y) % 256))
            elif (x + y) % 5 == 0:
                buf += bytes((255, 0, 0))
            else:
                buf += bytes((18, 24, 40))
    return buf


# ============================================================
#  T01 PNG 编解码
# ============================================================

class T01_PngCodec(unittest.TestCase):
    def test_roundtrip_every_filter(self):
        """五种过滤器逐个测：解码结果必须与原像素逐字节一致。"""
        w, h = 97, 43                      # 奇数宽高，专治 stride/行对齐的错
        src = _pattern_rgb(w, h)
        for name in ('none', 'sub', 'up', 'avg', 'paeth', 'auto'):
            p = png_encode(work('png_%s.png' % name), w, h, src, filt=name)
            gw, gh, got = rc.png_read_rgb(p)
            self.assertEqual((w, h), (gw, gh))
            self.assertEqual(bytes(src), bytes(got), '过滤器 %s 解码不一致' % name)

    def test_roundtrip_rgba(self):
        w, h = 31, 17
        samples = bytearray()
        for y in range(h):
            for x in range(w):
                samples += bytes(((x * 9) % 256, (y * 5) % 256, 128, (x * y) % 256))
        p = png_encode(work('png_rgba.png'), w, h, samples, ct=6, filt='paeth')
        gw, gh, got = rc.png_read_rgb(p)
        self.assertEqual((w, h), (gw, gh))
        # 期望值：alpha 合成到白底（必须和被测实现的口径一致）
        exp = bytearray()
        for i in range(w * h):
            r, g, b, a = samples[i * 4:i * 4 + 4]
            f = a / 255.0
            exp += bytes((int(r * f + 255 * (1 - f)), int(g * f + 255 * (1 - f)),
                          int(b * f + 255 * (1 - f))))
        self.assertEqual(bytes(exp), bytes(got))

    def test_roundtrip_grayscale_8_and_16(self):
        w, h = 41, 23
        g8 = bytearray()
        for y in range(h):
            for x in range(w):
                g8.append((x * 6 + y * 3) % 256)
        p = png_encode(work('png_g8.png'), w, h, g8, ct=0, filt='avg')
        gw, gh, got = rc.png_read_rgb(p)
        exp = bytearray()
        for v in g8:
            exp += bytes((v, v, v))
        self.assertEqual(bytes(exp), bytes(got))

        g16 = bytearray()
        for y in range(h):
            for x in range(w):
                v = (x * 300 + y * 700) % 65536
                g16 += struct.pack('>H', v)
        p = png_encode(work('png_g16.png'), w, h, g16, ct=0, bd=16, filt='sub')
        gw, gh, got = rc.png_read_rgb(p)
        exp = bytearray()
        for i in range(w * h):
            v = g16[i * 2]                     # 取高位字节
            exp += bytes((v, v, v))
        self.assertEqual(bytes(exp), bytes(got))

    def test_roundtrip_palette_with_trns(self):
        """调色板透明是按索引给 alpha，漏掉会把半透明图标变成色块。"""
        plte = bytes((255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 255))
        trns = bytes((255, 128, 0, 255))       # 索引1半透明，索引2全透明
        w, h = 20, 10
        idx = bytearray(((x + y) % 4 for y in range(h) for x in range(w)))
        p = png_encode(work('png_pal.png'), w, h, idx, ct=3, plte=plte, trns=trns,
                       filt='up')
        gw, gh, got = rc.png_read_rgb(p)
        self.assertEqual((w, h), (gw, gh))
        exp = bytearray()
        for k in idx:
            r, g, b = plte[k * 3:k * 3 + 3]
            a = trns[k]
            f = a / 255.0
            exp += bytes((int(r * f + 255 * (1 - f)), int(g * f + 255 * (1 - f)),
                          int(b * f + 255 * (1 - f))))
        self.assertEqual(bytes(exp), bytes(got))

    def test_16bit_rgb(self):
        w, h = 13, 9
        s = bytearray()
        for y in range(h):
            for x in range(w):
                s += struct.pack('>HHH', (x * 5000) % 65536, (y * 8000) % 65536,
                                 (x * y * 700) % 65536)
        p = png_encode(work('png_rgb16.png'), w, h, s, ct=2, bd=16, filt='auto')
        gw, gh, got = rc.png_read_rgb(p)
        exp = bytearray()
        for i in range(w * h):
            exp += bytes((s[i * 6], s[i * 6 + 2], s[i * 6 + 4]))
        self.assertEqual(bytes(exp), bytes(got))

    def test_write_read_roundtrip(self):
        w, h = 64, 48
        src = _pattern_rgb(w, h)
        p = rc.png_write_rgb(work('png_w.png'), w, h, src)
        gw, gh, got = rc.png_read_rgb(p)
        self.assertEqual((w, h), (gw, gh))
        self.assertEqual(bytes(src), bytes(got))

    def test_resize_downscales(self):
        w, h = 80, 40
        src = _pattern_rgb(w, h)
        nw, nh, small = rc.png_resize_rgb(w, h, src, 20, 10)
        self.assertEqual((20, 10), (nw, nh))
        self.assertEqual(20 * 10 * 3, len(small))
        # 纯色块缩小时应保持原色
        flat = bytes((46, 107, 230)) * (w * h)
        nw, nh, small = rc.png_resize_rgb(w, h, flat, 10, 10)
        self.assertEqual(bytes((46, 107, 230)) * 100, bytes(small))

    def test_rejects_low_bitdepth(self):
        p = os.path.join(REF, 'pal1bit_icon.png')
        if not os.path.exists(p):
            self.skipTest('缺少 1-bit 参考图')
        with self.assertRaises(rc.UnsupportedPNG):
            rc.png_read_rgb(p)
        self.assertEqual(1, rc.png_info(p)['bit_depth'])   # 头部仍能读

    def test_rejects_non_png(self):
        """真实世界里 .png 里装的可能是 WebP —— 必须报错，不能猜。"""
        p = os.path.join(REF, 'webp_misnamed.png')
        if not os.path.exists(p):
            self.skipTest('缺少误名参考图')
        with self.assertRaises(rc.UnsupportedPNG):
            rc.png_info(p)

    def test_real_pngs_decode_sane(self):
        """真实素材：尺寸对得上、相邻像素连续、不是花屏。

        `rgba_tile.png` 是**关键样本**：它真实使用了 Sub/Up/Paeth 三种过滤器，
        所以它同时验证了反过滤在真实数据上的表现。另两张调色板图整图是
        None 过滤，只能验证调色板查表路径。
        """
        saw_filter = set()
        for name in ('rgba_tile.png', 'palette_icon.png', 'photo24.png'):
            p = os.path.join(REF, name)
            if not os.path.exists(p):
                continue
            info = rc.png_info(p)
            info_full, raw = rc.png_raw_stream(p)
            saw_filter |= {raw[y * (info_full['stride'] + 1)]
                           for y in range(info_full['h'])}
            w, h, rgb = rc.png_read_rgb(p)
            rgb = bytes(rgb) if not isinstance(rgb, bytes) else rgb
            self.assertEqual([w, h], [info['w'], info['h']], name)
            self.assertEqual(w * h * 3, len(rgb), name)
            self.assertLess(self._neighbor_delta(w, h, rgb), 24.0,
                            '%s 相邻像素跳变过大，反过滤很可能算错了' % name)
        self.assertTrue(saw_filter & {1, 2, 3, 4},
                        '真实样本里应当有非 None 过滤器，否则反过滤没被真数据检验过')
        # rgba_tile 必须真的用到 Paeth（最难写对的那个分支）
        self.assertIn(4, saw_filter, '真实样本里应包含 Paeth 过滤的行')

    def test_palette_icon_is_white_on_transparent(self):
        """调色板 tRNS 的真实案例：17 个调色板项**全是白色**，靠 alpha 分级。

        所以合成到白底后必然整图纯白。这不是解码 bug——恰恰相反，
        它说明"颜色相同、透明度不同"的图标必须靠 tRNS 才能正确渲染。
        注：tRNS 只给了 16 个 alpha，第 17 个索引按规范默认 255。
        """
        p = os.path.join(REF, 'palette_icon.png')
        if not os.path.exists(p):
            self.skipTest('缺少参考图')
        info, raw = rc.png_raw_stream(p)
        plte, trns = info['plte'], info['trns']
        self.assertEqual(17, len(plte) // 3)
        self.assertEqual({b'\xff\xff\xff'}, {plte[i * 3:i * 3 + 3] for i in range(17)})
        self.assertTrue(trns, '应有 tRNS')
        self.assertLessEqual(len(trns), 17, 'tRNS 不能超过调色板项数')
        self.assertGreater(len(set(trns)), 1, 'tRNS 必须是分级的，否则测不出什么')
        w, h, rgb = rc.png_read_rgb(p)
        rgb = bytes(rgb) if not isinstance(rgb, bytes) else rgb
        self.assertEqual({255}, set(rgb), '白 + 透明合成到白底 → 整图纯白')

    @staticmethod
    def _neighbor_delta(w, h, rgb):
        stride = w * 3
        tot = n = 0
        for y in range(0, h, 2):
            base = y * stride
            for x in range(0, (w - 1) * 3, 3):
                tot += abs(rgb[base + x] - rgb[base + x + 3])
                n += 1
        return tot / max(n, 1)

    def test_roundtrip_would_catch_a_broken_paeth(self):
        """反向验证：把 Paeth 写错，正向过滤的往返测试必须失败。

        这条测试是为了证明上面对过滤器的那组往返测试**有鉴别力**——
        否则"往返通过"只说明编码器和解码器犯了同一个错。
        这里用两件最常见的历史事故：
          (a) Paeth 预测器用成了 Average；
          (b) 忘了处理 Paeth 分支（残差原样当像素）。
        """
        w, h = 120, 90
        src = bytearray()
        for y in range(h):                        # 平滑渐变：正确解码时相邻差≈1
            for x in range(w):
                src += bytes((x, y, (x + y) // 2))
        p = png_encode(work('png_probe.png'), w, h, src, filt='paeth')
        gw, gh, ok = rc.png_read_rgb(p)
        okb = bytes(ok) if not isinstance(ok, bytes) else ok
        self.assertEqual(bytes(src), okb, '正常路径都没通过，后面的验证无意义')

        def broken(kind):
            def f(raw2, w2, h2, bpp, stride):
                out = bytearray(h2 * stride)
                q = 0
                for y2 in range(h2):
                    ft = raw2[q]
                    q += 1
                    line = bytearray(raw2[q:q + stride])
                    q += stride
                    prev = out[(y2 - 1) * stride:y2 * stride] if y2 else bytes(stride)
                    if ft == 4:
                        for i in range(stride):
                            a = line[i - bpp] if i >= bpp else 0
                            b = prev[i]
                            c = prev[i - bpp] if i >= bpp else 0
                            pr = ((a + b) >> 1) if kind == 'avg' else 0
                            line[i] = (line[i] + pr) & 255
                    out[y2 * stride:(y2 + 1) * stride] = line
                return out
            return f

        saved = rc._unfilter
        try:
            for kind in ('avg', 'omit'):
                rc._unfilter = broken(kind)
                gw, gh, bad = rc.png_read_rgb(p)
                badb = bytes(bad) if not isinstance(bad, bytes) else bad
                ndiff = sum(1 for i in range(len(okb)) if okb[i] != badb[i])
                self.assertGreater(
                    ndiff, len(okb) * 0.2,
                    'Paeth 写成 %s 之后往返仍然"通过"，说明往返测试抓不到这种错'
                    % kind)
        finally:
            rc._unfilter = saved


# ============================================================
#  T02 差异计算
# ============================================================

def _mk_png(path, w, h, rgb):
    return rc.png_write_rgb(path, w, h, rgb)


def _solid(w, h, rgb):
    return bytearray(bytes(rgb) * (w * h))


def _rect(buf, w, x0, y0, rw, rh, rgb):
    for y in range(y0, y0 + rh):
        s = (y * w + x0) * 3
        buf[s:s + rw * 3] = bytes(rgb) * rw
    return buf


class T02_Diff(unittest.TestCase):
    def setUp(self):
        self.w, self.h = 200, 120
        self.a = work('rc_pa.png')
        self.b = work('rc_pb.png')

    def test_identical_images(self):
        _mk_png(self.a, self.w, self.h, _solid(self.w, self.h, (30, 40, 70)))
        shutil.copy(self.a, self.b)
        q = rc.quick_diff(self.a, self.b)
        self.assertTrue(q['identical'])
        px = rc.pixel_diff(self.a, self.b)
        self.assertEqual(0, px['changed_px'])
        self.assertIsNone(px['bbox'])

    def test_quick_diff_locates_changed_rows(self):
        _mk_png(self.a, self.w, self.h, _solid(self.w, self.h, (30, 40, 70)))
        b = _rect(_solid(self.w, self.h, (30, 40, 70)), self.w, 10, 80, 40, 20,
                  (240, 240, 240))
        _mk_png(self.b, self.w, self.h, b)
        q = rc.quick_diff(self.a, self.b)
        self.assertFalse(q['identical'])
        self.assertEqual(80, q['first_diff_row'])
        self.assertEqual(99, q['last_diff_row'])

    def test_pixel_diff_bbox_and_ratio(self):
        _mk_png(self.a, self.w, self.h, _solid(self.w, self.h, (30, 40, 70)))
        b = _rect(_solid(self.w, self.h, (30, 40, 70)), self.w, 10, 80, 40, 20,
                  (240, 240, 240))
        _mk_png(self.b, self.w, self.h, b)
        px = rc.pixel_diff(self.a, self.b)
        self.assertEqual(40 * 20, px['changed_px'])
        self.assertEqual([10, 80, 49, 99], px['bbox'])
        self.assertAlmostEqual(800 / (200 * 120), px['changed_ratio'], places=6)

    def test_heatmap_written_and_marks_change(self):
        _mk_png(self.a, self.w, self.h, _solid(self.w, self.h, (30, 40, 70)))
        b = _rect(_solid(self.w, self.h, (30, 40, 70)), self.w, 10, 80, 40, 20,
                  (240, 240, 240))
        _mk_png(self.b, self.w, self.h, b)
        heat = work('rc_heat.png')
        px = rc.pixel_diff(self.a, self.b, heat_out=heat)
        rc.png_write_rgb(heat, px['w'], px['h'],
                         px['heat'].tobytes() if hasattr(px['heat'], 'tobytes')
                         else bytes(px['heat']))
        w, h, rgb = rc.png_read_rgb(heat)
        rgb = bytes(rgb) if not isinstance(rgb, bytes) else rgb
        self.assertEqual((self.w, self.h), (w, h))
        # 变化块内应偏红（R 明显大于 G）
        s = ((80 + 10) * self.w + 10 + 5) * 3
        self.assertGreater(rgb[s], rgb[s + 1] + 60, '变化处没染红')
        # 未变化处应接近灰
        s2 = (10 * self.w + 10) * 3
        self.assertLess(abs(rgb[s2] - rgb[s2 + 1]), 12, '未变化处被染色了')

    def test_size_mismatch_is_not_comparable(self):
        _mk_png(self.a, 100, 100, _solid(100, 100, (0, 0, 0)))
        _mk_png(self.b, 120, 100, _solid(120, 100, (0, 0, 0)))
        q = rc.quick_diff(self.a, self.b)
        self.assertFalse(q['comparable'])
        self.assertFalse(rc.pixel_diff(self.a, self.b)['comparable'])

    def test_region_names(self):
        self.assertEqual(['无变化'], rc.region_names(None, None, 100))
        self.assertIn('页眉/标题带', rc.region_names(0, 3, 100))
        self.assertIn('页脚/落款带', rc.region_names(95, 99, 100))


# ============================================================
#  T03 目录对比
# ============================================================

class T03_CompareDirs(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.da, cls.db = work('rcd_a'), work('rcd_b')
        for d in (cls.da, cls.db):
            if os.path.isdir(d):
                shutil.rmtree(d)
            os.makedirs(d)
        W, H = 160, 90
        base = _solid(W, H, (20, 30, 60))
        # P1 相同
        _mk_png(os.path.join(cls.da, 'slide001.png'), W, H, base)
        _mk_png(os.path.join(cls.db, 'slide001.png'), W, H, base)
        # P2 局部改动
        _mk_png(os.path.join(cls.da, 'slide002.png'), W, H, base)
        b2 = _rect(bytearray(base), W, 20, 40, 60, 20, (255, 200, 0))
        _mk_png(os.path.join(cls.db, 'slide002.png'), W, H, b2)
        # P3 整页不同
        _mk_png(os.path.join(cls.da, 'slide003.png'), W, H, base)
        _mk_png(os.path.join(cls.db, 'slide003.png'), W, H,
                _solid(W, H, (250, 250, 250)))
        # P4 只有一边有
        _mk_png(os.path.join(cls.db, 'slide004.png'), W, H, base)

    def test_verdicts(self):
        res = rc.compare_dirs(self.da, self.db, pixel=True, max_pixel=9,
                              heat_dir=work('rcd_heat'))
        by = {r['page']: r for r in res}
        self.assertEqual('SAME', by[1]['verdict'])
        self.assertEqual('CHANGED', by[2]['verdict'])
        self.assertEqual('REWRITTEN', by[3]['verdict'])
        self.assertEqual('MISSING', by[4]['verdict'])
        self.assertEqual([20, 40, 79, 59], by[2]['pixel']['bbox'])
        self.assertTrue(os.path.exists(work('rcd_heat', 'diff_P002.png')))

    def test_pixel_budget(self):
        res = rc.compare_dirs(self.da, self.db, pixel=True, max_pixel=1)
        done = [r for r in res if r.get('pixel')]
        self.assertEqual(1, len(done), '逐像素预算没生效')

    def test_no_pixel_mode_still_detects(self):
        res = rc.compare_dirs(self.da, self.db, pixel=False)
        by = {r['page']: r for r in res}
        self.assertEqual('CHANGED', by[2]['verdict'])
        self.assertIn('未做像素级', by[2]['note'])

    def test_find_pngs_handles_1based_and_zero_based(self):
        d = work('rc_find')
        if os.path.isdir(d):
            shutil.rmtree(d)
        os.makedirs(d)
        for n in ('slide001.png', 'slide002.png'):
            _mk_png(os.path.join(d, n), 8, 8, _solid(8, 8, (1, 2, 3)))
        self.assertEqual([1, 2], sorted(rc._find_pngs(d)))
        d2 = work('rc_find0')
        if os.path.isdir(d2):
            shutil.rmtree(d2)
        os.makedirs(d2)
        for n in ('slide000.png', 'slide001.png'):
            _mk_png(os.path.join(d2, n), 8, 8, _solid(8, 8, (1, 2, 3)))
        self.assertEqual([1, 2], sorted(rc._find_pngs(d2)), '0 基编号应整体 +1')

    def test_unsupported_png_is_skipped_not_crashed(self):
        d = work('rc_bad')
        if os.path.isdir(d):
            shutil.rmtree(d)
        os.makedirs(d)
        shutil.copy(os.path.join(REF, 'webp_misnamed.png'),
                    os.path.join(d, 'slide001.png'))
        _mk_png(os.path.join(d, 'slide002.png'), 8, 8, _solid(8, 8, (1, 2, 3)))
        res = rc.compare_dirs(d, d, pixel=True)
        by = {r['page']: r for r in res}
        self.assertEqual('SKIP', by[1]['verdict'])
        self.assertEqual('SAME', by[2]['verdict'])


# ============================================================
#  T04 结构线框
# ============================================================

class T04_Wireframe(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.src = demo_deck()
        cls.before = work('rcw_a.pptx')
        cls.after = work('rcw_b.pptx')
        shutil.copy(cls.src, cls.before)
        d = Pptx(cls.src)
        d.add_shape(2, '新增色块', *inch(1.0, 5.2, 4.0, 1.0), fill='C9A227')
        d.add_textbox(3, '改过的标题', *inch(1.2, 0.6, 6.0, 0.9), '改造后的标题')
        d.duplicate_slide(d.order()[-1])
        d.save(cls.after)

    def test_wireframe_shapes_have_geometry(self):
        wf = rc.wireframe(self.before)
        self.assertGreater(wf['w_in'], 10)
        self.assertGreater(wf['h_in'], 5)
        first = wf['pages'][0]
        self.assertTrue(first['shapes'])
        s = first['shapes'][0]
        for k in ('kind', 'name', 'x', 'y', 'cx', 'cy', 'rot', 'text',
                  'size_pt', 'pic', 'hidden'):
            self.assertIn(k, s)
        self.assertGreater(s['cx'], 0)

    def test_structure_pages_detects_change_and_addition(self):
        res = rc.structure_pages(rc.wireframe(self.before), rc.wireframe(self.after))
        by = {r['page']: r for r in res}
        self.assertEqual('STRUCT-CHANGED', by[2]['verdict'])
        self.assertGreaterEqual(by[2]['delta'], 1)
        self.assertEqual('ADDED', by[max(by)]['verdict'])
        self.assertEqual('SAME', by[4]['verdict'])

    def test_svg_renders_and_escapes(self):
        wf = rc.wireframe(self.before)
        svg = rc._wireframe_svg(wf['pages'][0], wf)
        self.assertTrue(svg.startswith('<svg'))
        self.assertIn('</svg>', svg)
        self.assertNotIn('<script', svg.lower())
        # 文本里的 & < > 必须转义，否则 HTML 会被注入撑破
        pg = dict(wf['pages'][0])
        pg['shapes'] = [dict(pg['shapes'][0], text='A<B&C>D' * 3)]
        svg2 = rc._wireframe_svg(pg, wf)
        self.assertNotIn('A<B', svg2)

    def test_pages_filter(self):
        res = rc.structure_pages(rc.wireframe(self.before), rc.wireframe(self.after),
                                 pages={2})
        self.assertEqual([2], [r['page'] for r in res])


# ============================================================
#  T05 报告与主流程
# ============================================================

class T05_Report(unittest.TestCase):
    def test_wireframe_run_end_to_end(self):
        before = work('rcs_a.pptx')
        after = work('rcs_b.pptx')
        shutil.copy(demo_deck(), before)
        d = Pptx(demo_deck())
        d.add_shape(1, 'X', *inch(1, 5, 3, 1), fill='C9A227')
        d.save(after)
        out = work('rcs_out')
        r = rc.run(before, after, out, force_wireframe=True)
        self.assertEqual('wireframe', r['meta']['mode'])
        self.assertTrue(os.path.exists(r['html']))
        self.assertTrue(os.path.exists(r['json']))
        with open(r['html'], encoding='utf-8') as f:
            html = f.read()
        for tok in re.findall(r'__[A-Z]{2,}__', html):
            self.fail('报告里有没替换掉的模板标记: %s' % tok)
        self.assertIn('结构线框', html)
        self.assertIn('未渲染', html)          # 必须诚实说明没渲染

    def test_pixel_run_end_to_end(self):
        before = work('rcp_a.pptx')
        after = work('rcp_b.pptx')
        shutil.copy(demo_deck(), before)
        shutil.copy(demo_deck(), after)
        out = work('rcp_out')
        r = rc.run(before, after, out, png_a=work('rcd_a'), png_b=work('rcd_b'),
                   pixel=True, max_pixel=4)
        self.assertEqual('pixel', r['meta']['mode'])
        with open(r['html'], encoding='utf-8') as f:
            html = f.read()
        self.assertIn('data:image/png;base64,', html)
        for tok in re.findall(r'__[A-Z]{2,}__', html):
            self.fail('报告里有没替换掉的模板标记: %s' % tok)

    def test_report_survives_empty_input(self):
        """零页对比（比如两个空目录）不能把报告生成搞崩。"""
        d = work('rc_empty')
        os.makedirs(d, exist_ok=True)
        html = rc.html_report([], {'mode': 'wireframe', 'before_file': 'a',
                                   'after_file': 'b'}, os.path.join(d, 'r.html'))
        self.assertTrue(os.path.exists(html))

    def test_parse_pages(self):
        self.assertIsNone(rc.parse_pages(None))
        self.assertEqual({1, 3, 7, 8, 9}, rc.parse_pages('1,3,7-9'))
        self.assertEqual({2}, rc.parse_pages(' 2 '))


# ============================================================
#  T06 numpy / 纯标准库 双路径一致性
# ============================================================

@unittest.skipIf(rc._np is None, '本机没有 numpy，双路径一致性无从比较')
class T06_PathParity(unittest.TestCase):
    """装了 numpy 和没装 numpy 的机器，必须给出同样的结论。

    历史上最容易出的问题是"两条路径的公式不一样"——同一份稿子，
    在开发机（有 numpy）判 CHANGED，在客户机（无 numpy）判 SAME。
    """

    def _both(self, fn):
        saved = rc._np
        try:
            rc._np = None
            pure = fn()
        finally:
            rc._np = saved
        fast = fn()
        return fast, pure

    def test_decode_parity(self):
        for name in ('rgba_tile.png', 'palette_icon.png', 'photo24.png'):
            p = os.path.join(REF, name)
            if not os.path.exists(p):
                continue
            fast, pure = self._both(lambda p=p: rc.png_read_rgb(p))
            f = fast[2].tobytes() if hasattr(fast[2], 'tobytes') else bytes(fast[2])
            s = pure[2].tobytes() if hasattr(pure[2], 'tobytes') else bytes(pure[2])
            self.assertEqual(fast[:2], pure[:2], name)
            self.assertEqual(f, s, '%s 两条解码路径结果不同' % name)

    def test_metrics_and_heatmap_parity(self):
        res = self._both(lambda: rc.compare_dirs(work('rcd_a'), work('rcd_b'),
                                                 pixel=True, max_pixel=9,
                                                 heat_dir=work('parity_heat')))
        fast, pure = res
        self.assertEqual(len(fast), len(pure))
        for a, b in zip(fast, pure):
            self.assertEqual(a['verdict'], b['verdict'], a['page'])
            self.assertEqual(a.get('pixel'), b.get('pixel'), a['page'])
            self.assertEqual(a.get('quick'), b.get('quick'), a['page'])


if __name__ == '__main__':
    unittest.main(verbosity=2)

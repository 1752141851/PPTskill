#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
render_compare.py — 改造前后"看图"对比器（v3.0 新增）

为什么必须有这个
    改 PPT 最怕的不是"改错了"，而是"改完没人看得出改了什么、也看不出改坏了什么"。
    纯结构 Diff（pptx_diff.py）能告诉你"slide3.xml 变了 412 字节"，
    但它说不出"标题被挤出了版心""卡片间距全乱了""配图被拉扁了"。
    视觉判断必须回到**画面**上。

三层能力（按可靠性从高到低，能到哪层就到哪层，绝不假装）
    L1 真机渲染：调 PowerPoint COM（scripts/com_probe.py --export-png）逐页出 PNG。
       这是唯一能看见 morph 中间态、字体替换、SmartArt/图表真实外观的方式。
       需要 Windows + 桌面版 PowerPoint（+pywin32）。**看不到就明确说没渲染。**
    L2 像素对比：拿到 PNG 后，纯标准库解码 PNG，逐像素算差异热力图、变化区域。
       不需要任何第三方库（numpy 存在时自动加速，不存在也不报错）。
    L3 结构线框：完全没有 PNG 时，把每页形状的**几何框**画成 SVG（前后并排）。
       它能看出"版面结构有没有动、哪里多了一块/少了一块"，但**看不出配色和字体**。
       这是诚实的降级，不是等价替代。

用法
    # 全自动：能渲染就渲染，渲染不了自动降级到结构线框
    python render_compare.py --before V000_original.pptx --after V001_改配色.pptx \
        --out .work/render_cmp

    # 已经有 PNG 目录（比如上次导出过），跳过渲染直接比像素
    python render_compare.py --before a.pptx --after b.pptx --out out/ \
        --png-a a_png/ --png-b b_png/

    # 只要结构线框（不启动 PowerPoint，秒级出结果）
    python render_compare.py --before a.pptx --after b.pptx --out out/ --no-render

    # 指定要重点看的页
    python render_compare.py --before a.pptx --after b.pptx --out out/ --pages 1,3,7-9

产物
    out/render_compare.html   图文报告（可直接丢给客户看"改了哪几页、动在哪"）
    out/render_compare.json   机器可读结果（页级差异指标 / 模式 / 降级原因）
    out/diff_png/*.png        变化热力图（L2 才有）
"""
import os
import re
import sys
import json
import zlib
import base64
import struct
import argparse
import subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from pptx_effects import Pptx, EMU_PER_IN            # noqa: E402
from component_extractor import sp_tree_inner, split_blocks   # noqa: E402

# numpy 只是加速项，不是依赖项。没有它就走纯标准库慢路径。
try:
    import numpy as _np
except Exception:                                     # pragma: no cover
    _np = None


# ============================================================
#  一、纯标准库 PNG 编解码
#  （只做渲染对比够用的部分：非隔行、8/16 位、灰/调色板/RGB/带Alpha）
# ============================================================

PNG_SIG = b'\x89PNG\r\n\x1a\n'
_CHANNELS = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}


class UnsupportedPNG(Exception):
    """遇到不支持读的 PNG 形态（隔行/低位深）。调用方应降级而不是崩。"""


def png_info(path):
    """只读 IHDR，返回基本参数（不解压数据，微秒级）。"""
    with open(path, 'rb') as f:
        head = f.read(29)                   # 8 签名 + 4 长度 + 4 类型 + 13 数据
    if head[:8] != PNG_SIG:
        raise UnsupportedPNG('不是 PNG（渲染对比只吃 PNG）')
    if head[12:16] != b'IHDR':
        raise UnsupportedPNG('PNG 首个 chunk 不是 IHDR（损坏或非标准）')
    w, h, bd, ct, _comp, _filt, inter = struct.unpack('>IIBBBBB', head[16:29])
    if ct not in _CHANNELS:
        raise UnsupportedPNG('未知颜色类型 %d' % ct)
    if inter:
        raise UnsupportedPNG('隔行 PNG 不支持（PowerPoint 导出不会隔行）')
    return {'w': w, 'h': h, 'bit_depth': bd, 'color_type': ct,
            'channels': _CHANNELS[ct]}


def _chunks(path):
    """遍历 PNG chunk，产出 (type, data)。"""
    with open(path, 'rb') as f:
        data = f.read()
    if data[:8] != PNG_SIG:
        raise UnsupportedPNG('不是 PNG')
    pos = 8
    n = len(data)
    while pos + 8 <= n:
        ln = struct.unpack('>I', data[pos:pos + 4])[0]
        typ = data[pos + 4:pos + 8]
        yield typ, data[pos + 8:pos + 8 + ln]
        pos += 12 + ln
        if typ == b'IEND':
            break


def png_raw_stream(path):
    """L1 级快信号：只做 zlib 解压，拿到"过滤后"的字节流。

    关键洞察：同一个渲染器导出的两张图，如果像素完全相同，那么
    每个扫描行选用的过滤器也会相同，于是**解压后的字节流逐字节相同**。
    所以"是否变化"和"变化集中在哪些行"可以在不解像素的情况下免费拿到。
    行号 = 偏移 // (stride + 1)，因为每行前面有 1 字节过滤器标记。
    """
    info = png_info(path)
    w = info['w']
    bpp = info['channels'] * max(info['bit_depth'] // 8, 1)
    if info['bit_depth'] < 8:
        raise UnsupportedPNG('低位深 PNG（%d bit）不支持' % info['bit_depth'])
    stride = w * bpp
    idat = bytearray()
    plte = None
    trns = None
    for typ, body in _chunks(path):
        if typ == b'IDAT':
            idat += body
        elif typ == b'PLTE':
            plte = body
        elif typ == b'tRNS':
            trns = body
    info['stride'] = stride
    info['bpp'] = bpp
    info['plte'] = plte
    info['trns'] = trns
    return info, zlib.decompress(bytes(idat))


def _unfilter(raw, w, h, bpp, stride):
    """反过滤（PNG 规范 9.2）。返回 RGB 行的 bytearray（长度 h*stride）。"""
    out = bytearray(h * stride)
    prev = memoryview(out)[0:stride]          # 首行"上一行"全 0
    p = 0
    for y in range(h):
        ft = raw[p]
        p += 1
        line = bytearray(raw[p:p + stride])
        p += stride
        if ft == 0:
            pass
        elif ft == 1:                                        # Sub
            for i in range(bpp, stride):
                line[i] = (line[i] + line[i - bpp]) & 255
        elif ft == 2:                                        # Up
            for i in range(stride):
                line[i] = (line[i] + prev[i]) & 255
        elif ft == 3:                                        # Average
            for i in range(stride):
                a = line[i - bpp] if i >= bpp else 0
                line[i] = (line[i] + ((a + prev[i]) >> 1)) & 255
        elif ft == 4:                                        # Paeth
            for i in range(stride):
                a = line[i - bpp] if i >= bpp else 0
                b = prev[i]
                c = prev[i - bpp] if i >= bpp else 0
                pa = b - c if b > c else c - b
                pb = a - c if a > c else c - a
                pc = a + b - 2 * c
                pc = pc if pc >= 0 else -pc
                pr = a if (pa <= pb and pa <= pc) else (b if pb <= pc else c)
                line[i] = (line[i] + pr) & 255
        else:
            raise UnsupportedPNG('未知过滤器类型 %d（第 %d 行）' % (ft, y))
        out[y * stride:(y + 1) * stride] = line
        prev = memoryview(out)[y * stride:(y + 1) * stride]
    return out


def _to_rgb(raw_unfiltered, info):
    """把反过滤后的样本转成 RGB（alpha 合成到白底，调色板查表，灰度展开）。

    关于 tRNS：调色板 PNG 的透明是**按索引**给 alpha 的（tRNS 数组），
    不是按像素存 alpha 通道。漏掉它会让半透明图标变成不透明色块——
    这是第一次接真实素材（Windows 系统图标）时踩出来的。
    """
    w, h = info['w'], info['h']
    bd, ct, ch = info['bit_depth'], info['color_type'], info['channels']
    stride = info['stride']
    npx = w * h
    trns = info.get('trns') or b''

    if _np is not None:
        arr = _np.frombuffer(bytes(raw_unfiltered), dtype=_np.uint8).reshape(h, stride)
        if ct == 3:
            plte = info.get('plte') or b''
            pal = _np.frombuffer(plte, dtype=_np.uint8)
            npal = pal.size // 3
            if npal == 0:
                raise UnsupportedPNG('调色板 PNG 缺少 PLTE')
            pal = pal[:npal * 3].reshape(npal, 3).astype(_np.float64)
            idx = arr[:, :w].astype(_np.int32)
            idx = _np.where(idx >= npal, 0, idx)
            rgb = pal[idx]
            if trns:
                a = _np.full(npal, 255.0, dtype=_np.float64)
                ta = _np.frombuffer(trns, dtype=_np.uint8).astype(_np.float64)
                a[:min(npal, ta.size)] = ta[:min(npal, ta.size)]
                al = (a[idx] / 255.0)[:, :, None]
                if not bool((al == 1.0).all()):
                    rgb = rgb * al + 255.0 * (1.0 - al)
            return rgb.astype(_np.uint8)
        if ct == 0:
            if bd == 16:
                g = arr[:, 0:w * 2:2].astype(_np.float64)
            else:
                g = arr[:, :w].astype(_np.float64)
            return _np.repeat(g[:, :, None], 3, axis=2).astype(_np.uint8)
        if ct == 2:
            if bd == 16:
                return arr[:, 0:w * 6:2].reshape(h, w, 3)
            return arr[:, :w * 3].reshape(h, w, 3)
        if ct == 4:
            # 灰度+Alpha：步长 step 下，灰度在高位字节 0、2step、…；Alpha 在 step、3step、…
            step = 2 if bd == 16 else 1
            g = arr[:, 0:stride:2 * step].astype(_np.float64)
            a = arr[:, step:stride:2 * step].astype(_np.float64) / 255.0
            g = g * a + 255.0 * (1 - a)
            return _np.repeat(g[:, :, None], 3, axis=2).astype(_np.uint8)
        if ct == 6:
            if bd == 16:
                rgb = arr[:, 0:w * 8:2].reshape(h, w, 4)[:, :, :3].astype(_np.float64)
                a = arr[:, 6:stride:8].reshape(h, w, 1).astype(_np.float64) / 255.0
            else:
                rgb = arr[:, :w * 4].reshape(h, w, 4)[:, :, :3].astype(_np.float64)
                a = arr[:, 3:stride:4].reshape(h, w, 1).astype(_np.float64) / 255.0
            return (rgb * a + 255.0 * (1 - a)).astype(_np.uint8)
        raise UnsupportedPNG('颜色类型 %d' % ct)

    # ---- 纯标准库路径 ----
    out = bytearray(npx * 3)
    if ct == 3:
        plte = info.get('plte') or b''
        npal = len(plte) // 3
        if npal == 0:
            raise UnsupportedPNG('调色板 PNG 缺少 PLTE')
        for i in range(npx):
            k = raw_unfiltered[i]
            if k >= npal:
                k = 0
            r, g, b = plte[k * 3], plte[k * 3 + 1], plte[k * 3 + 2]
            a = trns[k] if k < len(trns) else 255
            if a == 255:
                out[i * 3] = r
                out[i * 3 + 1] = g
                out[i * 3 + 2] = b
            else:
                f = a / 255.0
                out[i * 3] = int(r * f + 255 * (1 - f))
                out[i * 3 + 1] = int(g * f + 255 * (1 - f))
                out[i * 3 + 2] = int(b * f + 255 * (1 - f))
    elif ct == 0:
        step = 2 if bd == 16 else 1
        for i in range(npx):
            g = raw_unfiltered[i * step]
            out[i * 3:i * 3 + 3] = bytes((g, g, g))
    elif ct == 2:
        if bd == 16:
            for i in range(npx):
                s = i * 6
                out[i * 3:i * 3 + 3] = bytes((raw_unfiltered[s], raw_unfiltered[s + 2],
                                              raw_unfiltered[s + 4]))
        else:
            out[:] = raw_unfiltered[:npx * 3]
    elif ct in (4, 6):
        step = 2 if bd == 16 else 1
        base = 2 if ct == 4 else 4
        for i in range(npx):
            s = i * base * step
            a = raw_unfiltered[s + (base - 1) * step] / 255.0
            if ct == 6:
                r0, g0, b0 = (raw_unfiltered[s], raw_unfiltered[s + step],
                              raw_unfiltered[s + 2 * step])
            else:
                r0 = g0 = b0 = raw_unfiltered[s]
            out[i * 3] = int(r0 * a + 255 * (1 - a))
            out[i * 3 + 1] = int(g0 * a + 255 * (1 - a))
            out[i * 3 + 2] = int(b0 * a + 255 * (1 - a))
    else:
        raise UnsupportedPNG('颜色类型 %d' % ct)
    return out


def png_read_rgb(path):
    """读成 (w, h, rgb) —— rgb 是 bytearray/ndarray，长度 w*h*3。"""
    info, raw = png_raw_stream(path)
    unf = _unfilter(raw, info['w'], info['h'], info['bpp'], info['stride'])
    return info['w'], info['h'], _to_rgb(unf, info)


def png_write_rgb(path, w, h, rgb):
    """写 PNG（8 位 RGB，过滤器全 0）。rgb 为 bytes/bytearray，长度 w*h*3。"""
    rows = bytearray()
    stride = w * 3
    for y in range(h):
        rows.append(0)                                  # filter = None
        rows += bytes(rgb[y * stride:(y + 1) * stride])

    def chunk(tag, data):
        body = tag + data
        return (struct.pack('>I', len(data)) + body +
                struct.pack('>I', zlib.crc32(body) & 0xffffffff))

    blob = PNG_SIG
    blob += chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0))
    blob += chunk(b'IDAT', zlib.compress(bytes(rows), 6))
    blob += chunk(b'IEND', b'')
    with open(path, 'wb') as f:
        f.write(blob)
    return path


def png_resize_rgb(w, h, rgb, nw, nh):
    """面积平均下采样（缩小时画质够用），返回 (nw, nh, bytearray)。"""
    nw = max(1, min(nw, w))
    nh = max(1, min(nh, h))
    if (nw, nh) == (w, h):
        return w, h, bytearray(rgb)
    if _np is not None:
        # 用整数求和再整除：和纯标准库路径**逐字节一致**。
        # 用浮点 mean 会因为累加精度差出 ±1，两条路径给出不同结果——
        # 这正是"装了 numpy 和没装 numpy 的机器结论不同"的典型来源。
        a = _np.frombuffer(bytes(rgb), dtype=_np.uint8).reshape(h, w, 3)
        ys = (_np.arange(nh + 1) * h // nh)
        xs = (_np.arange(nw + 1) * w // nw)
        out = _np.zeros((nh, nw, 3), dtype=_np.uint8)
        for j in range(nh):
            band = a[ys[j]:max(ys[j] + 1, ys[j + 1])]
            for i in range(nw):
                blk = band[:, xs[i]:max(xs[i] + 1, xs[i + 1])]
                flat = blk.reshape(-1, 3).astype(_np.int64)
                out[j, i] = (flat.sum(axis=0) // flat.shape[0]).astype(_np.uint8)
        # 统一返回**扁平 bytearray**：两条路径返回同一种类型，
        # 否则调用方拿到 ndarray 时 len() 是行数、拿到 bytearray 时是字节数，
        # 这种"同名不同类型"的坑迟早会咬人。
        return nw, nh, bytearray(out.tobytes())
    out = bytearray(nw * nh * 3)
    for j in range(nh):
        y0, y1 = j * h // nh, max(j * h // nh + 1, (j + 1) * h // nh)
        for i in range(nw):
            x0, x1 = i * w // nw, max(i * w // nw + 1, (i + 1) * w // nw)
            rs = gs = bs = 0
            n = 0
            for y in range(y0, y1):
                base = y * w * 3
                for x in range(x0, x1):
                    s = base + x * 3
                    rs += rgb[s]
                    gs += rgb[s + 1]
                    bs += rgb[s + 2]
                    n += 1
            d = (j * nw + i) * 3
            out[d] = rs // n
            out[d + 1] = gs // n
            out[d + 2] = bs // n
    return nw, nh, out


def png_b64_rgb(w, h, rgb, nw=None, nh=None):
    """转成 data: URI（内嵌进 HTML，报告单文件可发）。"""
    if nw:
        w, h, rgb = png_resize_rgb(w, h, rgb, nw, nh or int(nw * h / w))
    if _np is not None:
        rgb = bytes(rgb.tobytes()) if hasattr(rgb, 'tobytes') else bytes(rgb)
    else:
        rgb = bytes(rgb)

    def chunk(tag, data):
        body = tag + data
        return (struct.pack('>I', len(data)) + body +
                struct.pack('>I', zlib.crc32(body) & 0xffffffff))

    rows = bytearray()
    stride = w * 3
    for y in range(h):
        rows.append(0)
        rows += rgb[y * stride:(y + 1) * stride]
    blob = PNG_SIG + chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) \
        + chunk(b'IDAT', zlib.compress(bytes(rows), 6)) + chunk(b'IEND', b'')
    return 'data:image/png;base64,' + base64.b64encode(blob).decode('ascii')


# ============================================================
#  二、差异计算
# ============================================================

def quick_diff(pa, pb):
    """L1 级：不解像素的快速差异信号（行级定位 + 变化比例上界）。"""
    ia, ra = png_raw_stream(pa)
    ib, rb = png_raw_stream(pb)
    if (ia['w'], ia['h']) != (ib['w'], ib['h']):
        return {'comparable': False, 'reason': '尺寸不同 %dx%d vs %dx%d'
                % (ia['w'], ia['h'], ib['w'], ib['h'])}
    stride = ia['stride']
    if len(ra) != len(rb):
        return {'comparable': False, 'reason': '数据长度不同（过滤器选择差异）'}
    diff_rows = []
    ndiff = 0
    for y in range(ia['h']):
        a = ra[y * (stride + 1) + 1:(y + 1) * (stride + 1)]
        b = rb[y * (stride + 1) + 1:(y + 1) * (stride + 1)]
        if a != b:
            diff_rows.append(y)
            ndiff += sum(1 for x, yy in zip(a, b) if x != yy)
    return {'comparable': True, 'identical': not diff_rows,
            'diff_row_ratio': len(diff_rows) / max(ia['h'], 1),
            'diff_byte_ratio': ndiff / max(len(ra), 1),
            'first_diff_row': diff_rows[0] if diff_rows else None,
            'last_diff_row': diff_rows[-1] if diff_rows else None,
            'w': ia['w'], 'h': ia['h']}


def region_names(y0, y1, h):
    """把"变化的行区间"翻译成人能读的版面位置（粗略但很有用）。"""
    if y0 is None:
        return ['无变化']
    bands = [('页眉/标题带', 0.0, 0.18), ('主标题/副标题带', 0.18, 0.34),
             ('主体上半', 0.34, 0.58), ('主体下半', 0.58, 0.80),
             ('页脚/落款带', 0.80, 1.01)]
    hit = []
    for name, a, b in bands:
        if y0 / h < b and y1 / h > a:
            hit.append(name)
    return hit or ['整页']


def pixel_diff(pa, pb, heat_out=None, heat_max_w=1280):
    """L2 级：逐像素差异 + 变化热力图。

    热力图规则：底图取 before 的灰度（压低到 35%），变化处按差异强度染红。
    这样"改了什么"和"改在哪"在同一张图上。
    """
    wa, ha, ra = png_read_rgb(pa)
    wb, hb, rb = png_read_rgb(pb)
    if (wa, ha) != (wb, hb):
        return {'comparable': False, 'reason': '尺寸不同'}

    if _np is not None:
        A = _np.frombuffer(bytes(ra), dtype=_np.uint8).reshape(ha, wa, 3).astype(_np.int16)
        B = _np.frombuffer(bytes(rb), dtype=_np.uint8).reshape(hb, wb, 3).astype(_np.int16)
        d = _np.abs(A - B).max(axis=2)
        mask = d > 12
        changed = int(mask.sum())
        npx = wa * ha
        ys, xs = _np.nonzero(mask)
        bbox = None
        if changed:
            bbox = [int(xs.min()), int(ys.min()), int(xs.max()), int(ys.max())]
        heat = None
        if heat_out:
            # 与纯标准库路径保持同一套公式（底图=灰度，强度=min(255,2.2Δ)）。
            # 两条路径算出不同画面对排查是灾难，所以这里刻意不做"更好看"的版本。
            g = (A.astype(_np.int32).sum(axis=2)) // 3
            base = g.astype(_np.float64) * 0.35 + 165.0
            t = _np.where(d > 12, _np.minimum(d * 2.2, 255) / 255.0, 0.0)
            heat = _np.empty((ha, wa, 3), dtype=_np.float64)
            heat[:, :, 0] = base + (255.0 - base) * t
            heat[:, :, 1] = base * (1.0 - t * 0.85)
            heat[:, :, 2] = base * (1.0 - t * 0.85)
            heat = _np.clip(heat, 0, 255).astype(_np.uint8)
        return {'comparable': True, 'changed_px': changed, 'px': npx,
                'changed_ratio': changed / npx,
                'max_delta': int(d.max()) if changed else 0,
                'mean_delta_changed': float(d[mask].mean()) if changed else 0.0,
                'bbox': bbox, 'heat': heat, 'w': wa, 'h': ha}

    # ---- 纯标准库路径 ----
    # 注意：这里必须和 numpy 路径算出**同样的**指标，否则"装了 numpy 和没装
    # numpy 的机器给出不同结论"——这是最难查的一类不一致。统一口径：
    # 单像素差异 = 三个通道差的绝对值取最大；阈值 12；热力图强度 = min(255, 2Δ)。
    npx = wa * ha
    changed = 0
    maxd = 0
    sumd = 0
    x0 = y0i = 10 ** 9
    x1 = y1i = -1
    heat = bytearray(npx * 3) if heat_out else None
    for i in range(npx):
        s = i * 3
        d0 = ra[s] - rb[s]
        d1 = ra[s + 1] - rb[s + 1]
        d2 = ra[s + 2] - rb[s + 2]
        d0 = d0 if d0 >= 0 else -d0
        d1 = d1 if d1 >= 0 else -d1
        d2 = d2 if d2 >= 0 else -d2
        dm = d0 if d0 > d1 else d1
        if d2 > dm:
            dm = d2
        if dm > maxd:
            maxd = dm
        if dm > 12:
            changed += 1
            sumd += dm
            x, y = i % wa, i // wa
            if x < x0:
                x0 = x
            if x > x1:
                x1 = x
            if y < y0i:
                y0i = y
            if y > y1i:
                y1i = y
        if heat is not None:
            g = (ra[s] + ra[s + 1] + ra[s + 2]) // 3
            base = g * 0.35 + 165.0
            t = min(255, dm * 2.2) / 255.0 if dm > 12 else 0.0
            heat[s] = min(255, int(base + (255 - base) * t))
            heat[s + 1] = int(base * (1 - t * 0.85))
            heat[s + 2] = int(base * (1 - t * 0.85))
    bbox = [x0, y0i, x1, y1i] if changed else None
    return {'comparable': True, 'changed_px': changed, 'px': npx,
            'changed_ratio': changed / npx,
            'max_delta': maxd,
            'mean_delta_changed': (sumd / changed) if changed else 0.0,
            'bbox': bbox, 'heat': heat, 'w': wa, 'h': ha}


def compare_dirs(da, db, pixel=True, max_pixel=12, heat_dir=None, verbose=False):
    """对比两个"逐页 PNG"目录。返回页级结果列表。"""
    A = _find_pngs(da)
    B = _find_pngs(db)
    pages = sorted(set(A) | set(B))
    res = []
    budget = max_pixel
    for p in pages:
        rec = {'page': p, 'png_a': A.get(p), 'png_b': B.get(p)}
        if p not in A or p not in B:
            rec['verdict'] = 'MISSING'
            rec['note'] = '只有一边有这一页'
            res.append(rec)
            continue
        try:
            q = quick_diff(A[p], B[p])
        except UnsupportedPNG as e:
            rec['verdict'] = 'SKIP'
            rec['note'] = 'PNG 读不了：%s' % e
            res.append(rec)
            continue
        rec['quick'] = {k: q[k] for k in
                        ('comparable', 'identical', 'diff_row_ratio',
                         'diff_byte_ratio', 'first_diff_row', 'last_diff_row')
                        if k in q}
        if not q.get('comparable'):
            rec['verdict'] = 'REVIEW'
            rec['note'] = q.get('reason', '')
            res.append(rec)
            continue
        rec['regions'] = region_names(q['first_diff_row'], q['last_diff_row'],
                                      q['h'] or 1)
        if q['identical']:
            rec['verdict'] = 'SAME'
            res.append(rec)
            continue
        # 真的变了 → 需要看细节
        if pixel and budget > 0:
            budget -= 1
            ho = None
            if heat_dir:
                os.makedirs(heat_dir, exist_ok=True)
                ho = os.path.join(heat_dir, 'diff_P%03d.png' % p)
            try:
                px = pixel_diff(A[p], B[p], heat_out=ho)
            except UnsupportedPNG as e:
                rec['verdict'] = 'REVIEW'
                rec['note'] = '像素级失败：%s' % e
                res.append(rec)
                continue
            # 热力图落盘（pixel_diff 只负责算，落盘放在这里，职责单一）
            heat = px.get('heat')
            if ho and heat is not None:
                flat = heat.tobytes() if hasattr(heat, 'tobytes') else bytes(heat)
                png_write_rgb(ho, px['w'], px['h'], flat)
                rec['heat'] = ho
            rec['pixel'] = {k: px[k] for k in
                            ('comparable', 'changed_px', 'px', 'changed_ratio',
                             'max_delta', 'bbox', 'w', 'h') if k in px}
            rec['heat'] = ho
            if verbose:
                print('  P%-3d 变化 %.2f%%  区域=%s'
                      % (p, px['changed_ratio'] * 100, '、'.join(rec['regions'])))
            if px['changed_ratio'] < 0.0002 and px['max_delta'] <= 24:
                rec['verdict'] = 'SAME'
                rec['note'] = '差异低于感知阈值（可能是渲染抖动）'
            elif px['changed_ratio'] > 0.85:
                rec['verdict'] = 'REWRITTEN'
                rec['note'] = '几乎整页重画 → 确认这是有意的'
            else:
                rec['verdict'] = 'CHANGED'
        else:
            rec['verdict'] = 'CHANGED'
            rec['note'] = '未做像素级（超出预算或 --no-pixel）'
        res.append(rec)
    return res


def _find_pngs(d):
    """目录里的逐页 PNG → {页号: 路径}。

    编号从 0 开始（slide000.png）时整体 +1，统一成 1 基——PPT 的页码是 1 基，
    0 基目录几乎必然是导出工具差异。判据取 min()==0，而不是"有 0 没有 1"，
    否则 {0,1} 这种混合编号会漏判。
    """
    out = {}
    if not d or not os.path.isdir(d):
        return out
    for f in sorted(os.listdir(d)):
        m = re.match(r'.*?(\d+)\.png$', f, re.I)
        if m:
            out[int(m.group(1))] = os.path.join(d, f)
    if out and min(out) == 0:
        out = {k + 1: v for k, v in out.items()}
    return out


# ============================================================
#  三、真机渲染（L1）
# ============================================================

def export_png(pptx, out_dir, size=None, timeout=90):
    import tempfile
    from com_probe import probe
    os.makedirs(out_dir, exist_ok=True)
    dest = tempfile.mkdtemp(prefix='render-', dir=out_dir)
    rep = probe(pptx, dest, size or (1600,900), timeout)
    if rep.get('ok'):
        return dict(ok=True, dir=dest, pages=rep['pages'], report=rep)
    return dict(ok=False, reason=rep.get('reason','Rendering unavailable'), report=rep)


# ============================================================
#  四、结构线框（L3 降级，零依赖）
# ============================================================

def wireframe(pptx):
    """把每页顶层形状的几何框抽出来（英寸）。看不出配色字体，但看得出结构。"""
    d = Pptx(pptx)
    W = d.cw / EMU_PER_IN
    H = d.ch / EMU_PER_IN
    pages = []
    for page in d.page_map():
        i = page['page']
        x = d._read(page['part'])
        body = sp_tree_inner(x)
        shapes = []
        for tag, blk in split_blocks(body):
            off = re.search(r'<a:off\b[^>]*x="(-?\d+)"[^>]*y="(-?\d+)"', blk)
            ext = re.search(r'<a:ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"', blk)
            name = re.search(r'<p:cNvPr\b[^>]*name="([^"]*)"', blk)
            rot = re.search(r'<a:xfrm\b[^>]*rot="(-?\d+)"', blk)
            if not (off and ext):
                continue
            txt = ' '.join(re.findall(r'<a:t>([^<]*)</a:t>', blk))
            sizes = [int(s) / 100.0 for s in re.findall(r'sz="(\d+)"', blk)]
            pics = 1 if tag == 'pic' else 0
            shapes.append({
                'kind': tag,
                'name': (name.group(1) if name else '')[:40],
                'x': int(off.group(1)) / EMU_PER_IN,
                'y': int(off.group(2)) / EMU_PER_IN,
                'cx': int(ext.group(1)) / EMU_PER_IN,
                'cy': int(ext.group(2)) / EMU_PER_IN,
                'rot': (int(rot.group(1)) / 60000.0) if rot else 0.0,
                'text': txt[:80],
                'size_pt': max(sizes) if sizes else 0,
                'pic': pics,
                'hidden': 1 if ('hidden="1"' in blk) else 0,
            })
        pages.append({'page': i, 'part': page['part'], 'part_index': page['part_index'], 'shapes': shapes})
    return {'w_in': W, 'h_in': H, 'pages': pages, 'file': os.path.basename(pptx)}


def _wireframe_svg(pg, wf, px_w=560):
    """单页线框 → SVG。形状只描边；有文字的填浅色；图片画斜线底。"""
    k = px_w / wf['w_in']
    px_h = int(wf['h_in'] * k)
    out = ['<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 %d %d" '
           'width="100%%" style="max-width:%dpx">' % (px_w, px_h, px_w),
           '<rect x="0" y="0" width="%d" height="%d" fill="#141821" '
           'stroke="#39405a"/>' % (px_w, px_h)]
    for s in pg['shapes']:
        if s['hidden']:
            continue
        X, Y = s['x'] * k, s['y'] * k
        Wd, Hd = s['cx'] * k, s['cy'] * k
        offs = (X < -1 or Y < -1 or X + Wd > px_w + 1 or Y + Hd > px_h + 1)
        if s['pic']:
            fill, stroke = 'url(#diag)', '#e0b34a'
        elif s['text']:
            fill, stroke = '#2b3a55', '#6ea8fe'
        else:
            fill, stroke = 'none', '#7d879c'
        dash = ' stroke-dasharray="3 3"' if offs else ''
        out.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="%s" '
                   'stroke="%s" stroke-width="1"%s rx="1"/>'
                   % (X, Y, max(Wd, 1), max(Hd, 1), fill, stroke, dash))
        if s['text'] and Wd > 22 and Hd > 9:
            t = (s['text'] if len(s['text']) <= 26 else s['text'][:26] + '…')
            t = (t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))
            out.append('<text x="%.1f" y="%.1f" font-size="%.1f" fill="#dbe2ef" '
                       'font-family="system-ui,Microsoft YaHei,sans-serif">%s</text>'
                       % (X + 3, Y + min(Hd - 2, max(8, Hd * 0.55)),
                          max(6.5, min(12.0, s['size_pt'] * k * 0.85)), t))
    out.append('<defs><pattern id="diag" width="6" height="6" '
               'patternTransform="rotate(45)" patternUnits="userSpaceOnUse">'
               '<line x1="0" y1="0" x2="0" y2="6" stroke="#e0b34a" '
               'stroke-width="1.4"/></pattern></defs>')
    out.append('</svg>')
    return ''.join(out)


def structure_pages(wf_a, wf_b, pages=None):
    """前后线框并排 + 页级结构变化摘要。"""
    A = {p['page']: p for p in wf_a['pages']}
    B = {p['page']: p for p in wf_b['pages']}
    keys = sorted(set(A) | set(B))
    if pages:
        keys = [k for k in keys if k in pages]
    res = []
    for p in keys:
        a, b = A.get(p), B.get(p)
        sa = a['shapes'] if a else []
        sb = b['shapes'] if b else []
        rec = {'page': p, 'n_a': len(sa), 'n_b': len(sb),
               'delta': len(sb) - len(sa),
               'text_changed': _text_sig(sa) != _text_sig(sb),
               'geom_changed': _geom_sig(sa) != _geom_sig(sb),
               'size_changed': _size_sig(sa) != _size_sig(sb)}
        if not a:
            rec['verdict'] = 'ADDED'
        elif not b:
            rec['verdict'] = 'REMOVED'
        elif rec['delta'] == 0 and not rec['geom_changed'] \
                and not rec['text_changed'] and not rec['size_changed']:
            rec['verdict'] = 'SAME'
        elif rec['geom_changed'] or rec['delta'] != 0:
            rec['verdict'] = 'STRUCT-CHANGED'
        else:
            rec['verdict'] = 'TEXT-CHANGED'
        res.append(rec)
    return res


def _text_sig(shapes):
    return tuple(s['text'] for s in shapes if s['text'])


def _geom_sig(shapes):
    return tuple((round(s['x'], 2), round(s['y'], 2), round(s['cx'], 2),
                  round(s['cy'], 2)) for s in shapes)


def _size_sig(shapes):
    return tuple(s['size_pt'] for s in shapes)


# ============================================================
#  五、报告
# ============================================================

_VERDICT_STYLE = {
    'SAME': ('#1f7a4d', '未变化'),
    'CHANGED': ('#b8860b', '有变化'),
    'REWRITTEN': ('#a33', '整页重画'),
    'REVIEW': ('#a33', '需人工确认'),
    'MISSING': ('#a33', '缺页'),
    'SKIP': ('#666', '跳过'),
    'ADDED': ('#1f7a4d', '新增页'),
    'REMOVED': ('#a33', '删除页'),
    'STRUCT-CHANGED': ('#b8860b', '结构变化'),
    'TEXT-CHANGED': ('#3b6ea5', '文字变化'),
}


def _badge(v):
    c, t = _VERDICT_STYLE.get(v, ('#666', v))
    return ('<span style="display:inline-block;padding:1px 8px;border-radius:10px;'
            'background:%s;color:#fff;font-size:12px">%s</span>' % (c, t))


def _esc(s):
    return (str(s).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))


# 报告模板：用 __TOKEN__ 替换而不是 %-格式化。
# 原因：CSS 里 % 太多（width:100% / max-width 等），%-格式化会直接炸；
# str.format 又会和 CSS 的 {} 打架。token 替换是这里唯一不会出事的方式。
_HTML_TMPL = '''<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>改造前后对比报告</title>
<style>
 :root{color-scheme:dark}
 body{margin:0;padding:22px 26px;background:#0e1117;color:#e6ebf5;
      font:14px/1.7 system-ui,"Microsoft YaHei",sans-serif}
 h1{font-size:20px;margin:0 0 4px}
 .sub{color:#8b96ad;font-size:12.5px;margin-bottom:14px}
 .ok{background:#12301f;border-left:3px solid #1f7a4d;padding:9px 12px;
     border-radius:4px;margin:10px 0;font-size:13px}
 .warn{background:#33270c;border-left:3px solid #b8860b;padding:9px 12px;
       border-radius:4px;margin:10px 0;font-size:13px}
 .sum{margin:12px 0 18px;font-size:13px;color:#a9b4c9}
 table{width:100%;border-collapse:collapse}
 th,td{border-bottom:1px solid #232a3a;padding:9px 10px;vertical-align:top;text-align:left}
 th{position:sticky;top:0;background:#141821;font-size:12px;color:#8b96ad;z-index:2}
 td.p{font-weight:600;color:#cfe0ff;white-space:nowrap;width:44px}
 td.m{font-size:12.5px;color:#9fabbf;min-width:200px;max-width:300px}
 td.im{width:66%}
 figure{display:inline-block;margin:0 10px 8px 0;max-width:__MAXW__px}
 figcaption{font-size:11.5px;color:#8b96ad;margin-bottom:3px}
 img{width:100%;display:block;border:1px solid #232a3a;border-radius:3px;background:#fff}
 .foot{margin-top:22px;color:#6d778c;font-size:12px;border-top:1px solid #232a3a;padding-top:10px}
</style></head><body>
<h1>改造前后对比报告</h1>
<div class="sub">改前 <b>__BEFORE__</b> → 改后 <b>__AFTER__</b> ｜ 共 __NPAGES__ 页 ｜ 对比模式：<b>__MODE__</b></div>
__BANNER__
<div class="sum">__SUMMARY__</div>
<table><thead><tr><th>页</th><th>判定</th><th>摘要</th><th>画面</th></tr></thead>
<tbody>__ROWS__</tbody></table>
<div class="foot">__BOUNDARY__</div>
</body></html>'''


def html_report(res, meta, out_html, max_width=640):
    """生成单文件 HTML 报告（图片内嵌 base64，可直接发出去）。"""
    mode = meta.get('mode')
    rows = []
    summary = {}

    for r in res:
        summary[r['verdict']] = summary.get(r['verdict'], 0) + 1
        cells = ['<tr><td class="p">P%s</td><td>%s</td>' % (r['page'], _badge(r['verdict']))]

        # 摘要列
        bits = []
        if r.get('note'):
            bits.append(_esc(r['note']))
        if r.get('regions'):
            bits.append('变化区域：' + _esc('、'.join(r['regions'])))
        if r.get('pixel'):
            bits.append('变化像素 %.2f%%（阈值以上）｜最大差 %d'
                        % (r['pixel']['changed_ratio'] * 100, r['pixel']['max_delta']))
        if r.get('quick') and not r['quick'].get('identical'):
            bits.append('变化行占比 %.1f%%' % (r['quick']['diff_row_ratio'] * 100))
        if r.get('n_a') is not None:
            bits.append('形状 %d → %d（%+d）' % (r['n_a'], r['n_b'], r['delta']))
            if r.get('text_changed'):
                bits.append('文字有变动')
            if r.get('size_changed'):
                bits.append('字号有变动')
        cells.append('<td class="m">%s</td>' % '<br>'.join(bits))

        imgs = []
        if mode == 'pixel':
            for label, key in (('改前', 'img_a'), ('改后', 'img_b'), ('差异', 'img_heat')):
                if r.get(key):
                    imgs.append('<figure><figcaption>%s</figcaption>'
                                '<img src="%s" alt="%s"></figure>' % (label, r[key], label))
        else:
            if r.get('svg_a'):
                imgs.append('<figure><figcaption>改前</figcaption>%s</figure>' % r['svg_a'])
            if r.get('svg_b'):
                imgs.append('<figure><figcaption>改后</figcaption>%s</figure>' % r['svg_b'])
        cells.append('<td class="im">%s</td></tr>' % ''.join(imgs))
        rows.append(''.join(cells))

    head = []
    for k in ('CHANGED', 'REWRITTEN', 'STRUCT-CHANGED', 'TEXT-CHANGED', 'REVIEW',
              'ADDED', 'REMOVED', 'MISSING', 'SAME', 'SKIP'):
        if k in summary:
            head.append('%s × %d' % (_VERDICT_STYLE.get(k, ('', k))[1], summary[k]))

    banner = ''
    if mode == 'wireframe':
        banner = ('<div class="warn"><b>本报告未渲染真实画面。</b>'
                  '原因：%s<br>下面看的是<b>结构线框</b>——能判断"版面结构有没有动、'
                  '哪块多了少了"，<b>看不出配色与字体</b>。'
                  '要看真实效果请在装有桌面版 PowerPoint 的 Windows 上重跑。</div>'
                  % (meta.get('render_reason') or '未启用渲染'))
    elif mode == 'pixel' and meta.get('render_from'):
        banner = ('<div class="ok">画面来自 PowerPoint 真机导出：%s'
                  '（%s，%s）</div>'
                  % (meta.get('render_from'),
                     '像素级逐页对比' if meta.get('pixel_done') else '仅快速对比',
                     ('numpy 加速' if _np is not None else '纯标准库解码')))

    html = _HTML_TMPL
    subs = {
        '__MAXW__': str(max_width),
        '__BEFORE__': _esc(meta.get('before_file', '?')),
        '__AFTER__': _esc(meta.get('after_file', '?')),
        '__NPAGES__': str(len(res)),
        '__MODE__': {'pixel': 'L2 像素级（真机渲染 PNG）',
                     'wireframe': 'L3 结构线框（无渲染，零依赖降级）'}.get(mode, mode or ''),
        '__BANNER__': banner,
        '__SUMMARY__': '　'.join(head),
        '__ROWS__': ''.join(rows),
        '__BOUNDARY__': _esc(meta.get('boundary', '')),
    }
    for k, v in subs.items():
        html = html.replace(k, v)

    with open(out_html, 'w', encoding='utf-8') as f:
        f.write(html)
    return out_html


# ============================================================
#  六、主流程
# ============================================================

def parse_pages(spec):
    if not spec:
        return None
    out = set()
    for part in re.split(r'[,\s]+', spec.strip()):
        if not part:
            continue
        m = re.match(r'^(\d+)\s*-\s*(\d+)$', part)
        if m:
            out.update(range(int(m.group(1)), int(m.group(2)) + 1))
        elif part.isdigit():
            out.add(int(part))
    return out or None


def run(before, after, out_dir, png_a=None, png_b=None, no_render=False,
        size=(960, 540), pixel=True, max_pixel=12, pages=None, verbose=False,
        force_wireframe=False):
    os.makedirs(out_dir, exist_ok=True)
    d_a = os.path.abspath(before)
    d_b = os.path.abspath(after)
    sel = parse_pages(pages)
    meta = {'before_file': os.path.basename(before), 'after_file': os.path.basename(after),
            'numpy': _np is not None}

    if not force_wireframe and not no_render:
        # 先用现成 PNG；没有就渲染
        if not png_a:
            r = export_png(d_a, os.path.join(out_dir, 'png_a'), size=size)
            if r['ok']:
                png_a = r['dir']
                meta['render_from'] = 'PowerPoint COM 导出'
            else:
                meta['render_reason'] = r['reason']
                if verbose:
                    print('  [!] 改前渲染失败：%s' % r['reason'])
        if not png_b:
            r = export_png(d_b, os.path.join(out_dir, 'png_b'), size=size)
            if r['ok']:
                png_b = r['dir']
                meta['render_from'] = 'PowerPoint COM 导出'
            else:
                meta['render_reason'] = r['reason']
                if verbose:
                    print('  [!] 改后渲染失败：%s' % r['reason'])

    # ---- 分支 1：像素级 ----
    if png_a and png_b and _find_pngs(png_a) and _find_pngs(png_b):
        meta['mode'] = 'pixel'
        res = compare_dirs(png_a, png_b, pixel=pixel, max_pixel=max_pixel,
                           heat_dir=os.path.join(out_dir, 'diff_png'), verbose=verbose)
        meta['pixel_done'] = pixel and max_pixel > 0
        A, B = _find_pngs(png_a), _find_pngs(png_b)
        mode_px = 480
        for r in res:
            if sel and r['page'] not in sel:
                continue
            try:
                if r.get('png_a'):
                    w, h, px = png_read_rgb(r['png_a'])
                    r['img_a'] = png_b64_rgb(w, h, px, mode_px, int(mode_px * h / w))
                if r.get('png_b'):
                    w, h, px = png_read_rgb(r['png_b'])
                    r['img_b'] = png_b64_rgb(w, h, px, mode_px, int(mode_px * h / w))
            except UnsupportedPNG:
                pass
            if r.get('heat'):
                try:
                    w, h, px = png_read_rgb(r['heat'])
                    r['img_heat'] = png_b64_rgb(w, h, px, mode_px, int(mode_px * h / w))
                except UnsupportedPNG:
                    pass
        meta['boundary'] = ('像素对比基于 PowerPoint 导出的静态画面：'
                            '能抓住排版/配色/图片问题，但**抓不住动画与切换**——'
                            '时序读回仅检查属性；Morph 中间态和触发器仍需实际放映复核。')
    # ---- 分支 2：结构线框 ----
    else:
        if meta.get('render_reason') is None:
            meta['render_reason'] = '已指定 --no-render' if no_render else '未获得 PNG'
        meta['mode'] = 'wireframe'
        wf_a = wireframe(before)
        wf_b = wireframe(after)
        res = structure_pages(wf_a, wf_b, sel)
        A = {p['page']: p for p in wf_a['pages']}
        B = {p['page']: p for p in wf_b['pages']}
        for r in res:
            if r['page'] in A:
                r['svg_a'] = _wireframe_svg(A[r['page']], wf_a)
            if r['page'] in B:
                r['svg_b'] = _wireframe_svg(B[r['page']], wf_b)
        meta['boundary'] = ('结构线框只画几何框，不含配色/字体/图片内容；'
                            '判定为 SAME 只代表"框没动"，不代表画面没变。')

    # 页数总览（即使被 --pages 过滤也要给）
    meta['pages_compared'] = len(res)
    meta['summary'] = {}
    for r in res:
        meta['summary'][r['verdict']] = meta['summary'].get(r['verdict'], 0) + 1

    shown = [r for r in res if not sel or r['page'] in sel]
    json_out = os.path.join(out_dir, 'render_compare.json')
    with open(json_out, 'w', encoding='utf-8') as f:
        json.dump({'meta': meta,
                   'pages': [{k: v for k, v in r.items()
                              if k not in ('img_a', 'img_b', 'img_heat',
                                           'svg_a', 'svg_b', 'heat')}
                             for r in res]}, f, ensure_ascii=False, indent=1)
    html_out = os.path.join(out_dir, 'render_compare.html')
    html_report(shown, meta, html_out)
    return {'meta': meta, 'pages': res, 'json': json_out, 'html': html_out,
            'shown': len(shown)}


def main():
    ap = argparse.ArgumentParser(
        description='改造前后看图对比（真机渲染 → 像素对比 → 结构线框，逐级降级）',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__)
    ap.add_argument('--before', required=True, help='改前 pptx')
    ap.add_argument('--after', required=True, help='改后 pptx')
    ap.add_argument('--out', default='render_cmp', help='产物目录')
    ap.add_argument('--png-a', help='已有的改前 PNG 目录（跳过渲染）')
    ap.add_argument('--png-b', help='已有的改后 PNG 目录（跳过渲染）')
    ap.add_argument('--no-render', action='store_true', help='不启动 PowerPoint，直接走结构线框')
    ap.add_argument('--wireframe', action='store_true', help='强制结构线框（比 --no-render 更彻底）')
    ap.add_argument('--size', default='960x540', help='渲染尺寸 WxH，默认 960x540')
    ap.add_argument('--no-pixel', action='store_true', help='只做快速行级差异，不做逐像素')
    ap.add_argument('--pixel-pages', type=int, default=12,
                    help='最多对几页做逐像素（默认 12；纯标准库解码较慢）')
    ap.add_argument('--pages', help='只报告这些页，如 1,3,7-9')
    ap.add_argument('-v', '--verbose', action='store_true')
    a = ap.parse_args()

    m = re.match(r'^\s*(\d+)\s*[xX*×]\s*(\d+)\s*$', a.size or '')
    if not m:
        print('--size 格式应为 960x540'); return 2
    size = (int(m.group(1)), int(m.group(2)))

    print('改造前后对比：%s → %s' % (os.path.basename(a.before),
                                os.path.basename(a.after)))
    r = run(a.before, a.after, a.out, png_a=a.png_a, png_b=a.png_b,
            no_render=a.no_render, size=size, pixel=not a.no_pixel,
            max_pixel=a.pixel_pages, pages=a.pages, verbose=True,
            force_wireframe=a.wireframe)
    mt = r['meta']
    print('-' * 74)
    print('模式        : %s' % mt['mode'])
    if mt['mode'] == 'wireframe':
        print('未渲染原因  : %s' % mt.get('render_reason'))
    print('对比页数    : %d（报告展示 %d）' % (mt['pages_compared'], r['shown']))
    print('判定统计    : %s' % mt['summary'])
    print('报告        : %s' % r['html'])
    print('数据        : %s' % r['json'])
    print('边界        : %s' % mt.get('boundary', ''))
    return 0


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    sys.exit(main())

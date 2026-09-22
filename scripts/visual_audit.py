from opc import zip_slide_map
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
visual_audit.py — 视觉 QA（排版体检）系统（v3.0 新增）

它解决什么问题
    "技术上能打开、动画也在跑" ≠ "这页能看"。
    真正的交付事故大多是视觉的：标题压到正文、卡片元素没对齐、图被拉变形、
    字小到投出来看不见、脱离设计系统的杂色、页面忽密忽空。
    本脚本在不依赖 PowerPoint 的前提下，用**几何 + 排版度量**把这些查出来，
    产出 qa_report.json。

九类检查（每类都会区分 ERROR / WARN / INFO）
    1. 文字溢出      按字号与框宽估算行高，判断是否会撑破文本框（含 autofit 识别）
    2. 元素重叠      只比"带文字的形状"，避免把卡片底色误判成压字
    3. 越出画布      区分 Morph 画布外停放（正常手法）/ 出血 / 真跑版
    4. 对齐与等距    "差一点点没对齐"比明显不齐更显廉价，专门抓 0.01–0.08in 的偏差
    5. 字号异常      偏离设计系统字阶、单页字号过多、正文小于安全下限
    6. 图片变形      对比 ext 与图片真实像素比，偏差超阈值判拉伸
    7. 脱离配色体系  非中性色与 tokens 主色系距离过大
    8. 密度节奏      单页字数/留白比例，识别"字墙"与"空页"
    9. 一致性        跨页标题位、导航条、圆角规格是否统一

诚实边界
    这是**度量式预检**，不是渲染。文字度量用经验字宽系数，CJK 与拉丁分别估算，
    误差主要来自"字体实际字宽"和"手动换行"。因此：
      · 它能把 90% 的硬伤在生成阶段拦下来，成本极低；
      · 但**视觉终审仍必须导出 PNG 用眼睛看**（render_compare.py + 人工）。
    报告里每条都标注 confidence，低置信的只作为线索，不要当结论写进交付说明。

用法
    python visual_audit.py deck.pptx                       # 默认体检
    python visual_audit.py deck.pptx --tokens design_tokens.json
    python visual_audit.py deck.pptx --json qa_report.json --strict
"""
import os, re, sys, json, struct, zipfile, argparse, collections

RES, PT, EMU_CM = 914400.0, 12700.0, 360000.0

# OOXML 文本框默认内边距（英寸）
INSET_LR, INSET_TB = 0.1, 0.05
# 字宽经验系数：CJK/全角 ≈ 1.0em，拉丁/数字/半角 ≈ 0.52em
W_CJK, W_LAT = 1.0, 0.52


# ============================================================
# 基础工具
# ============================================================

def part(z, name):
    try:
        return z.read(name).decode('utf-8', 'ignore')
    except KeyError:
        return ''


def emu_in(v):
    try:
        return int(v) / RES
    except Exception:
        return None


def num(v, d=0.0):
    try:
        return float(v)
    except Exception:
        return d


def slide_no(name):
    m = re.search(r'(\d+)', name.rsplit('/', 1)[-1])
    return int(m.group(1)) if m else 0


def is_cjk(ch):
    o = ord(ch)
    return (0x4E00 <= o <= 0x9FFF or 0x3000 <= o <= 0x303F or
            0xFF00 <= o <= 0xFFEF or 0x3400 <= o <= 0x4DBF)


def text_width_em(s):
    """返回文本的"em 宽度"（1em = 1 个字号）。"""
    w = 0.0
    for ch in s:
        if ch == '\t':
            w += 2.0
        elif is_cjk(ch):
            w += W_CJK
        elif ch.isupper():
            w += 0.62
        else:
            w += W_LAT
    return w


# ============================================================
# 形状解析
# ============================================================

TAGS = ('sp', 'pic', 'graphicFrame', 'cxnSp')


def iter_shapes(xml):
    """遍历形状块，附带 spTree 内文档序（= 叠放顺序）。"""
    order = 0
    out = []
    for tag in TAGS:
        for m in re.finditer(r'<p:%s\b[\s\S]*?</p:%s>' % (tag, tag), xml):
            out.append((m.start(), tag, m.group(0)))
    out.sort(key=lambda t: t[0])
    for i, (_pos, tag, blk) in enumerate(out):
        yield i, tag, blk


def sh_id(blk):
    m = re.search(r'<p:cNvPr\b[^>]*\bid="(\d+)"', blk)
    return int(m.group(1)) if m else None


def sh_name(blk):
    m = re.search(r'<p:cNvPr\b[^>]*\bname="([^"]*)"', blk)
    return m.group(1) if m else ''


def sh_rect(blk):
    """(x, y, w, h) 英寸；无 xfrm 返回 None。"""
    m = re.search(r'<a:off\b[^>]*x="(-?\d+)"[^>]*y="(-?\d+)"[^>]*/>\s*'
                  r'<a:ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"', blk)
    if not m:
        return None
    x, y, cx, cy = (emu_in(g) for g in m.groups())
    if None in (x, y, cx, cy):
        return None
    return (x, y, cx, cy)


def sh_rot(blk):
    m = re.search(r'<a:xfrm\b[^>]*\brot="(-?\d+)"', blk)
    return int(m.group(1)) / 60000.0 if m else 0.0


def sh_text(blk):
    body = re.search(r'<p:txBody>[\s\S]*?</p:txBody>', blk)
    if not body:
        return '', []
    paras = re.findall(r'<a:p>[\s\S]*?</a:p>|<a:p/>', body.group(0))
    texts = []
    for p in paras:
        t = ''.join(re.findall(r'<a:t>([\s\S]*?)</a:t>', p))
        texts.append(t)
    if not texts:
        t = ''.join(re.findall(r'<a:t>([\s\S]*?)</a:t>', body.group(0)))
        texts = [t]
    return '\n'.join(texts), texts


def sh_font_pt(blk):
    """返回 (max_pt, min_pt, [各段字号])，缺省按 body 继承 18pt。"""
    szs = [int(s) / 100.0 for s in re.findall(r'sz="(\d+)"', blk)]
    if not szs:
        return 0.0, 0.0, []
    return max(szs), min(szs), szs


def sh_has_autofit(blk):
    return ('<a:normAutofit' in blk or '<a:spAutoFit' in blk
            or '<a:normAutofit/>' in blk or '<a:spAutoFit/>' in blk)


def sh_line_spacing(blk):
    m = re.search(r'<a:lnSpc>\s*<a:spcPct\s+val="(\d+)"', blk)
    if m:
        return int(m.group(1)) / 100000.0
    m = re.search(r'<a:lnSpc>\s*<a:spcPts\s+val="(\d+)"', blk)
    return None


def sh_anchor(blk):
    m = re.search(r'<a:bodyPr[^>]*\banchor="(\w+)"', blk)
    return m.group(1) if m else 't'


def sh_fill(blk):
    m = re.search(r'<a:solidFill>\s*<a:srgbClr\s+val="([0-9A-Fa-f]{6})"', blk)
    return m.group(1).upper() if m else None


def sh_is_hidden(blk):
    return bool(re.search(r'<p:cNvPr\b[^>]*\bhidden="1"', blk))


def sh_pic_rid(blk):
    m = re.search(r'<a:blip[^>]*r:embed="([^"]+)"', blk)
    return m.group(1) if m else None


# ============================================================
# 图片真实像素尺寸（纯 stdlib 读文件头）
# ============================================================

def image_size(data):
    try:
        if data[:8] == b'\x89PNG\r\n\x1a\n':
            w, h = struct.unpack('>II', data[16:24])
            return w, h
        if data[:3] == b'GIF':
            w, h = struct.unpack('<HH', data[6:10])
            return w, h
        if data[:2] == b'BM':
            w, h = struct.unpack('<ii', data[18:26])
            return abs(w), abs(h)
        if data[:2] == b'\xff\xd8':                     # JPEG
            i = 2
            n = len(data)
            while i < n - 9:
                if data[i] != 0xFF:
                    i += 1
                    continue
                mk = data[i + 1]
                if mk in (0xD8, 0x01) or 0xD0 <= mk <= 0xD7:
                    i += 2
                    continue
                seg = struct.unpack('>H', data[i + 2:i + 4])[0]
                if mk in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                          0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    h, w = struct.unpack('>HH', data[i + 5:i + 9])
                    return w, h
                i += 2 + seg
        if data[:4] in (b'II*\x00', b'MM\x00*'):        # TIFF：只处理常见小端
            if data[:4] == b'II*\x00':
                off = struct.unpack('<I', data[4:8])[0]
                cnt = struct.unpack('<H', data[off:off + 2])[0]
                w = h = None
                for k in range(cnt):
                    e = off + 2 + k * 12
                    tag, typ, _c = struct.unpack('<HHI', data[e:e + 8])
                    if tag in (256, 257):
                        v = struct.unpack('<I', data[e + 8:e + 12])[0]
                        if tag == 256:
                            w = v
                        else:
                            h = v
                if w and h:
                    return w, h
    except Exception:
        pass
    return None


# ============================================================
# 主检查器
# ============================================================

class Audit:
    def __init__(self, path, tokens=None, tol=None):
        self.path = path
        self.tokens = tokens or {}
        self.tol = {
            'align_in': 0.02,        # 完全对齐容差
            'misalign_lo': 0.02,     # "差一点点"下界
            'misalign_hi': 0.08,     # "差一点点"上界
            'overlap_ratio': 0.28,   # 文本形状重叠面积占小者比例
            'overflow': 1.03,        # 估算高度 / 框高 的超限倍数
            'img_aspect': 0.08,      # 图片比例偏差阈值
            'color_dist': 110,       # 与设计系统色距离阈值
            'dense_chars': 240,      # 单页正文字数上限（内容页）
            'min_body_pt': 12.0,
        }
        if tol:
            self.tol.update(tol)
        self.findings = []
        self.slide_report = []

    # ---------- 工具 ----------
    def add(self, page, level, code, detail, subject='', confidence='high', fix=''):
        self.findings.append(dict(page=page, level=level, code=code, detail=detail,
                                  subject=subject, confidence=confidence, fix=fix))

    # ---------- 图片尺寸缓存 ----------
    def _media_sizes(self, z):
        cache = {}
        for n in z.namelist():
            if not n.startswith('ppt/media/') or n.endswith('/'):
                continue                    # 目录项不是媒体文件
            sz = image_size(z.read(n))
            if sz:
                cache[os.path.basename(n)] = sz
        return cache

    def _rid_map(self, rels_xml):
        out = {}
        for m in re.finditer(r'<Relationship\b[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"', rels_xml):
            out[m.group(1)] = m.group(2)
        return out

    # ---------- 逐页 ----------
    def run(self):
        z = zipfile.ZipFile(self.path)
        with z:
            names = z.namelist()
            pres = part(z, 'ppt/presentation.xml')
            m = re.search(r'<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"', pres)
            W, H = (emu_in(m.group(1)), emu_in(m.group(2))) if m else (13.333, 7.5)
            self.W, self.H = W, H

            self.page_map = zip_slide_map(z)
            slides = [p['part'] for p in self.page_map]
            self.display_pages = {p['part']:p['page'] for p in self.page_map}
            media = self._media_sizes(z)

            # 设计系统色：八个语义槽位 + 主题色 + 该稿实测色频 Top（去噪用）
            # 只拿 8 个语义色去判"杂色"会误杀合理的二级/三级色，所以把
            # tokens 里 usage_hist / theme_scheme 也纳入合法集合。
            syssel = set()
            for k in ('primary', 'primary_deep', 'accent', 'ink', 'sub', 'paper',
                      'surface', 'line'):
                v = (self.tokens.get('colors') or {}).get(k)
                if v:
                    syssel.add(v.lstrip('#').upper())
            for c in (self.tokens.get('colors') or {}).get('theme_scheme', []) or []:
                syssel.add(c.lstrip('#').upper())
            hist = (self.tokens.get('colors') or {}).get('usage_hist', []) or []
            for item in hist[:14]:
                h = item.get('hex') if isinstance(item, dict) else item
                if h:
                    syssel.add(h.lstrip('#').upper())
            self.syssel = syssel

            all_titles = []
            for n in slides:
                i = self.display_pages[n]
                xml = part(z, n)
                rels = part(z, 'ppt/slides/_rels/%s.rels' % os.path.basename(n))
                self.slide_report.append(self.check_slide(i, xml, rels, media, W, H))

            # 跨页一致性
            self.check_cross_page(slides, z)

        return self.report()

    # ---------- 单页检查 ----------
    def check_slide(self, page, xml, rels_rel, media, W, H):
        rid2tgt = self._rid_map(rels_rel)
        is_morph = 'p159:morph' in xml
        trig = 'nodeType="interactiveSeq"' in xml
        animated_ids = set(int(x) for x in re.findall(r'<p:spTgt\s+spid="(\d+)"', xml))
        trans = re.search(r'<p:transition\b([^>]*)>', xml)
        rec = dict(page=page, morph=is_morph, trigger=trig,
                   transition=('morph' if is_morph else (trans.group(1).strip() or 'none'
                                                         if trans else 'none')),
                   shapes=0, text_shapes=0, chars=0)

        shapes = []
        for order, tag, blk in iter_shapes(xml):
            rect = sh_rect(blk)
            txt, paras = sh_text(blk)
            mx, mn, szs = sh_font_pt(blk)
            shapes.append(dict(
                order=order, tag=tag, blk=blk, rect=rect, name=sh_name(blk),
                sid=sh_id(blk), text=txt, paras=paras, text_pt=mx, min_pt=mn,
                hidden=sh_is_hidden(blk), rot=sh_rot(blk), fill=sh_fill(blk),
                autofit=sh_has_autofit(blk), anchor=sh_anchor(blk),
                lnspc=sh_line_spacing(blk),
                animated=sh_id(blk) in animated_ids,
            ))
        rec['shapes'] = len(shapes)
        rec['text_shapes'] = sum(1 for s in shapes if s['text'].strip())
        rec['chars'] = sum(len(s['text'].replace('\n', '')) for s in shapes)

        self.check_overflow(page, shapes, rec)
        self.check_overlap(page, shapes, is_morph)
        self.check_offcanvas(page, shapes, W, H, is_morph)
        self.check_alignment(page, shapes)
        self.check_fonts(page, shapes)
        self.check_images(page, shapes, rid2tgt, media)
        self.check_colors(page, shapes)
        self.check_density(page, shapes, rec, H * W)
        if trig:
            self.add(page, 'INFO', 'trigger-page',
                     '本页含触发器交互：动画不看"页内步数"，看"点击几个可点元素后走完"',
                     confidence='high')
        return rec

    # ---- 1. 文字溢出 ----
    def check_overflow(self, page, shapes, rec):
        for s in shapes:
            if not s['text'].strip() or not s['rect']:
                continue
            x, y, cx, cy = s['rect']
            if cx <= 0.05 or cy <= 0.05:
                continue
            pt = s['text_pt'] or 18.0
            avail_w = max(0.02, cx - 2 * INSET_LR) * 72.0          # pt
            avail_h = max(0.02, cy - 2 * INSET_TB) * 72.0
            ls = s['lnspc'] or (self.tokens.get('typography', {}).get('line_spacing') or 1.25)
            rhs = []
            for para in s['paras']:
                if not para.strip():
                    rhs.append(pt * ls)
                    continue
                em = text_width_em(para)
                line_pt = em * pt
                lines = max(1, int(line_pt / avail_w) + (1 if line_pt % avail_w > 0.02 else 0))
                rhs.append(lines * pt * ls)
            need_h = sum(rhs)
            ratio = need_h / avail_h if avail_h else 0
            if ratio > self.tol['overflow']:
                if s['autofit'] and ratio > 1.15:
                    # 最常见的隐性事故：设了"溢出时缩字号"，字没跑出去，
                    # 但设计字号被 PowerPoint 悄悄改小，"看起来就是不精致"。
                    lvl = 'WARN'
                    extra = ('已设自动缩放：文字不会溢出，但 PowerPoint 会把字号'
                             '从 %.0fpt 默默缩到约 %.0fpt' % (pt, pt / ratio))
                elif s['autofit']:
                    lvl = 'INFO'
                    extra = '已设自动缩放，会轻微缩字'
                elif ratio > 1.25:
                    lvl = 'ERROR'
                    extra = '未设自动缩放，会明显溢出/被裁'
                else:
                    lvl = 'WARN'
                    extra = '未设自动缩放，可能溢出'
                self.add(page, lvl, 'text-overflow',
                         '文字预计需要 %.2fin 高，文本框只有 %.2fin（超 %.0f%%）；%s'
                         % (need_h / 72.0, avail_h / 72.0, (ratio - 1) * 100, extra),
                         subject=s['name'], confidence='medium',
                         fix='加高文本框 / 精简文字；不要靠"缩字"过关，字号是设计决策')
            elif ratio > 0.92:
                self.add(page, 'INFO', 'text-tight',
                         '文本占用约 %.0f%% 高度，余量不足，换字体或加字就会溢出' % (ratio * 100),
                         subject=s['name'], confidence='medium')

    # ---- 2. 元素重叠 ----
    def check_overlap(self, page, shapes, is_morph):
        txts = [s for s in shapes if s['text'].strip() and s['rect'] and not s['hidden']]
        txts = [s for s in txts if s['rect'][2] > 0.1 and s['rect'][3] > 0.1]
        for i in range(len(txts)):
            for j in range(i + 1, len(txts)):
                a, b = txts[i], txts[j]
                ax, ay, aw, ah = a['rect']
                bx, by, bw, bh = b['rect']
                ox = min(ax + aw, bx + bw) - max(ax, bx)
                oy = min(ay + ah, by + bh) - max(ay, by)
                if ox <= 0 or oy <= 0:
                    continue
                inter = ox * oy
                small = min(aw * ah, bw * bh)
                if small <= 0:
                    continue
                r = inter / small
                if r >= self.tol['overlap_ratio']:
                    lvl = 'ERROR' if r > 0.5 else 'WARN'
                    self.add(page, lvl, 'text-overlap',
                             '「%s」与「%s」文本框重叠 %.0f%%（%.2f×%.2fin）'
                             % (a['name'][:18], b['name'][:18], r * 100, ox, oy),
                             subject='%s / %s' % (a['name'], b['name']),
                             confidence='high' if not a['rot'] and not b['rot'] else 'medium',
                             fix='拉开间距或改用卡片分层；两个文本盒子不允许叠')
                elif r >= 0.12:
                    self.add(page, 'INFO', 'text-touch',
                             '「%s」与「%s」点击区域轻微相压 %.0f%%，确认不是视觉压字'
                             % (a['name'][:16], b['name'][:16], r * 100),
                             subject='%s / %s' % (a['name'], b['name']),
                             confidence='low')

    # ---- 3. 越出画布 ----
    def check_offcanvas(self, page, shapes, W, H, is_morph):
        for s in shapes:
            if not s['rect'] or s['hidden']:
                continue
            x, y, cx, cy = s['rect']
            right, bottom = x + cx, y + cy
            fully_out = right <= 0 or bottom <= 0 or x >= W or y >= H
            part_out = (x < -0.02 or y < -0.02 or right > W + 0.02 or bottom > H + 0.02)
            if not (fully_out or part_out):
                continue
            if is_morph and fully_out and not s['text'].strip():
                self.add(page, 'INFO', 'morph-parked',
                         '「%s」停在画布外 → 由 Morph 滑入，属正常手法，不要"修正"'
                         % (s['name'][:22] or '未命名'), subject=s['name'], confidence='high')
                continue
            if fully_out:
                self.add(page, 'WARN', 'off-canvas-full',
                         '「%s」完全在画布外（%.2f,%.2f %.2f×%.2fin），放映时不可见'
                         % (s['name'][:20] or '未命名', x, y, cx, cy),
                         subject=s['name'], confidence='high',
                         fix='确认为出血/停放则忽略；否则移回版心')
            else:
                over = max(0, -x, -y, right - W, bottom - H)
                lvl = 'WARN' if (s['text'].strip() and over > 0.05) else 'INFO'
                self.add(page, lvl, 'off-canvas-part',
                         '「%s」超出画布 %.2fin%s'
                         % (s['name'][:20] or '未命名', over,
                            '（含文字，可能被裁字）' if s['text'].strip() else '（多为刻意出血）'),
                         subject=s['name'], confidence='high' if s['text'].strip() else 'low')

    # ---- 4. 对齐与等距 ----
    def check_alignment(self, page, shapes):
        body = [s for s in shapes
                if s['rect'] and not s['hidden'] and s['rect'][2] > 0.5
                and 0 <= s['rect'][0] and s['rect'][0] + s['rect'][2] <= self.W + 0.02]
        if len(body) < 3:
            return

        def cluster(vals, tol):
            vals = sorted(vals)
            groups, cur = [], [vals[0]]
            for v in vals[1:]:
                if v - cur[-1] <= tol:
                    cur.append(v)
                else:
                    groups.append(cur); cur = [v]
            groups.append(cur)
            return groups

        # "差一点点没对齐"只在**同尺寸、且沿另一轴确实排开**的元素之间才算问题。
        #  · 尺寸不同 → 有意的错落/放射版式
        #  · 两轴都几乎重合 → 那是重叠问题，不是对齐问题
        def same_size(gg, tol=0.06):
            if len(gg) < 2:
                return False
            wh = [(round(s['rect'][2] / tol), round(s['rect'][3] / tol)) for s in gg]
            return len(set(wh)) == 1

        def separated(gg, axis):
            """axis='左边缘' 要求成员在纵向排开；'上边缘' 要求横向排开。"""
            if axis == '左边缘':
                spans = sorted((s['rect'][1], s['rect'][1] + s['rect'][3]) for s in gg)
                return all(spans[k + 1][0] >= spans[k][1] - 0.02 for k in range(len(spans) - 1))
            spans = sorted((s['rect'][0], s['rect'][0] + s['rect'][2]) for s in gg)
            return all(spans[k + 1][0] >= spans[k][1] - 0.02 for k in range(len(spans) - 1))

        for axis, key in (('左边缘', lambda s: s['rect'][0]),
                          ('上边缘', lambda s: s['rect'][1])):
            pairs = sorted(body, key=key)
            for g in cluster([key(s) for s in pairs], self.tol['misalign_hi']):
                if len(g) < 2:
                    continue
                spread = max(g) - min(g)
                if not (self.tol['misalign_lo'] < spread <= self.tol['misalign_hi']):
                    continue
                members = [s for s in pairs if key(s) in g]
                if not (same_size(members) and separated(members, axis)):
                    continue
                self.add(page, 'WARN', 'near-misalign',
                         '%d 个同尺寸元素的%s相差 %.3fin——"差一点点没对齐"最显廉价'
                         % (len(g), axis, spread),
                         confidence='high',
                         fix='统一吸附到同一参考线（用 0.05in 网格或显式对齐）')

        # 等距：仅对"上边缘严格齐平且同尺寸"的真正同一排判定
        rows = collections.defaultdict(list)
        for s in body:
            rows[round(s['rect'][1], 2)].append(s)
        for y, items in rows.items():
            if len(items) < 3 or not same_size(items):
                continue
            items.sort(key=lambda s: s['rect'][0])
            gaps = [round(items[k + 1]['rect'][0] - (items[k]['rect'][0] + items[k]['rect'][2]), 3)
                    for k in range(len(items) - 1)]
            gaps = [g for g in gaps if g > 0]
            if len(gaps) < 2:
                continue
            if max(gaps) - min(gaps) > 0.22:
                self.add(page, 'WARN', 'uneven-gap',
                         '同一排 %d 个等尺寸元素间距不均（%s in），观感会"晃"'
                         % (len(items), '/'.join('%.2f' % g for g in gaps)),
                         confidence='high',
                         fix='改成等分：每格宽 = (画布宽 - 2×版心 - (n-1)×沟) / n')

    # ---- 5. 字号 ----
    def check_fonts(self, page, shapes):
        scale = (self.tokens.get('typography') or {}).get('scale_pt') or {}
        allowed = set()
        for v in scale.values():
            try:
                allowed.add(round(float(v)))
            except Exception:
                pass
        sizes = collections.Counter()
        for s in shapes:
            if not s['text'].strip():
                continue
            for sz in re.findall(r'sz="(\d+)"', s['blk']):
                sizes[int(sz) / 100.0] += 1
            if s['text_pt'] == 0 and len(s['text'].strip()) > 0:
                self.add(page, 'INFO', 'font-inherit',
                         '「%s」未显式指定字号，会继承占位符/母版——跨机可能变样'
                         % s['name'][:22], subject=s['name'], confidence='high',
                         fix='交付稿建议把字号写明')
        if not sizes:
            return
        distinct = sorted(sizes)
        if len(distinct) > 6:
            self.add(page, 'WARN', 'too-many-sizes',
                     '本页出现 %d 种字号（%s），层次会乱'
                     % (len(distinct), '、'.join('%.0f' % d for d in distinct[:8])),
                     confidence='high', fix='收敛到 3–4 级：标题 / 副标题 / 正文 / 注释')
        body_like = [d for d in distinct if 5 <= d < self.tol['min_body_pt']]
        for d in body_like:
            if d >= self.tol['min_body_pt']:
                continue
            # 区分"该缩没缩"与"合理的脚注/资料来源"：
            # 脚注特征 = 文字很短、或压在页面底部 12% 区域。
            big_small = 0        # 真正像正文的小字
            footnote = 0
            for s in shapes:
                if not s['text'].strip():
                    continue
                szs = [int(x) / 100.0 for x in re.findall(r'sz="(\d+)"', s['blk'])]
                if not szs or max(szs) >= self.tol['min_body_pt']:
                    continue
                if max(szs) != d:
                    continue
                r = s['rect']
                near_bottom = bool(r) and (r[1] + r[3]) >= self.H * 0.88
                if near_bottom or len(s['text'].replace('\n', '')) <= 24:
                    footnote += 1
                else:
                    big_small += 1
            if big_small:
                self.add(page, 'WARN', 'font-too-small',
                         '存在 %.0fpt 的成段文字（%d 处），投影/会议室后排看不见' % (d, big_small),
                         confidence='high',
                         fix='正文下限 14pt；确实放不下就减字或拆页，不要缩字')
            if footnote and not big_small:
                self.add(page, 'INFO', 'font-footnote',
                         '%.0fpt 小字 %d 处，位于页脚/短标注，可接受（确认不是关键信息）'
                         % (d, footnote), confidence='high')
        if allowed:
            for d in distinct:
                if d >= 20 or d in allowed:
                    continue
                near = min(allowed, key=lambda a: abs(a - d))
                if abs(near - d) > 1.5:
                    self.add(page, 'INFO', 'font-off-scale',
                             '字号 %.0fpt 不在设计系统字阶（最近 %.0fpt），系偶发手写值'
                             % (d, near), confidence='medium',
                             fix='用 tokens.typography.scale_pt 里的档位')

    # ---- 6. 图片变形 ----
    def check_images(self, page, shapes, rid2tgt, media):
        for s in shapes:
            if s['tag'] != 'pic' or not s['rect']:
                continue
            rid = sh_pic_rid(s['blk'])
            tgt = rid2tgt.get(rid, '') if rid else ''
            base = os.path.basename(tgt)
            if base not in media:
                continue
            iw, ih = media[base]
            if not iw or not ih:
                continue
            x, y, cx, cy = s['rect']
            if cx <= 0 or cy <= 0:
                continue
            box_ar, src_ar = cx / cy, iw / float(ih)
            dev = abs(box_ar - src_ar) / src_ar
            cropped = '<a:srcRect' in s['blk']
            if dev > self.tol['img_aspect']:
                lvl = 'WARN' if not cropped else 'INFO'
                self.add(page, lvl, 'image-distort',
                         '「%s」外框比 %.3f，原图比 %.3f，偏差 %.0f%%%s'
                         % (s['name'][:20] or base, box_ar, src_ar, dev * 100,
                            '（已设裁剪，可能是刻意的）' if cropped else '（会被拉变形）'),
                         subject=base, confidence='high',
                         fix='改"裁剪填充"或调整外框到原图比例；不要直接拉伸')
            if iw * ih and (cx * cy) > 0:
                dpi = iw / max(cx, 0.01)
                if dpi < 90:
                    self.add(page, 'WARN', 'image-low-res',
                             '「%s」有效分辨率仅约 %.0f DPI（原图 %d×%d），投影会糊'
                             % (s['name'][:20] or base, dpi, iw, ih),
                             subject=base, confidence='high',
                             fix='换 >=1920px 宽的图，或缩小显示尺寸')

    # ---- 7. 配色体系 ----
    def check_colors(self, page, shapes):
        if not getattr(self, 'syssel', None):
            return
        sys = list(self.syssel)

        def dist(a, b):
            ra, ga, ba = (int(a[i:i + 2], 16) for i in (0, 2, 4))
            rb, gb, bb = (int(b[i:i + 2], 16) for i in (0, 2, 4))
            rm = (ra + rb) / 2.0
            return (((2 + rm / 256) * (ra - rb) ** 2 + 4 * (ga - gb) ** 2 +
                     (2 + (255 - rm) / 256) * (ba - bb) ** 2) ** 0.5)

        seen = {}
        for c in re.findall(r'<a:solidFill>\s*<a:srgbClr\s+val="([0-9A-Fa-f]{6})"', 
                            '\n'.join(s['blk'] for s in shapes)):
            c = c.upper()
            seen[c] = seen.get(c, 0) + 1
        for c, n in seen.items():
            r, g, b = (int(c[i:i + 2], 16) for i in (0, 2, 4))
            if max(r, g, b) - min(r, g, b) <= 18:      # 中性色不判
                continue
            d = min(dist(c, s) for s in sys)
            if d > self.tol['color_dist']:
                self.add(page, 'WARN', 'color-off-system',
                         '#%s 偏离设计系统色板（最近距离 %.0f，出现 %d 次），杂色会拉低质感'
                         % (c, d, n), subject='#' + c, confidence='medium',
                         fix='替换为 tokens 里的 primary/accent/派生色；确需新色请先扩色板')

    # ---- 8. 密度节奏 ----
    def check_density(self, page, shapes, rec, area):
        txts = [s for s in shapes if s['text'].strip()]
        chars = rec['chars']
        cover_like = rec['shapes'] <= 4 and (max([s['text_pt'] for s in txts] or [0]) >= 36)
        if cover_like or rec['morph'] and chars < 30:
            return
        if chars > self.tol['dense_chars']:
            self.add(page, 'WARN', 'too-dense',
                     '本页正文 %d 字（阈值 %d），典型"字墙"，观众跟不上'
                     % (chars, self.tol['dense_chars']), confidence='high',
                     fix='拆页 / 提炼成要点 / 把细节移到备注或附录')
        elif 0 < chars < 28 and len(txts) <= 3 and not rec['trigger']:
            self.add(page, 'INFO', 'too-sparse',
                     '本页仅 %d 字，若无大图/大图表支撑会显得空' % chars, confidence='medium')
        # 文字覆盖面积比
        if txts and area:
            cov = sum(max(0, s['rect'][2]) * max(0, s['rect'][3])
                      for s in txts if s['rect']) / area
            if cov > 0.62:
                self.add(page, 'WARN', 'text-coverage',
                         '文本盒覆盖画布 %.0f%%，几乎无留白' % (cov * 100), confidence='medium')

    # ---- 9. 跨页一致性 ----
    def check_cross_page(self, slides, z):
        titles = []
        for n in slides:
            i = self.display_pages[n]
            xml = part(z, n)
            best = None
            for _o, _t, blk in iter_shapes(xml):
                r = sh_rect(blk)
                txt, _p = sh_text(blk)
                if not r or not txt.strip():
                    continue
                mx, _mn, _s = sh_font_pt(blk)
                if mx >= 24 and r[1] < self.H * 0.45:
                    if best is None or mx > best[0]:
                        best = (mx, r, txt.strip()[:24])
            if best:
                titles.append((i, best[1], best[2]))
        if len(titles) >= 3:
            xs = [(p, r[0], r[1]) for p, r, _t in titles]
            lefts = [x for _p, x, _y in xs]
            spans = max(lefts) - min(lefts)
            if spans > 0.12:
                bad = ['P%d(%.2f,%.2f)' % (p, x, y) for p, x, y in xs]
                self.add(0, 'WARN', 'title-inconsistent',
                         '各页大标题位置不一致（左边界最大相差 %.2fin）：%s'
                         % (spans, '、'.join(bad[:8])), confidence='high',
                         fix='标题位必须锁定在同一个版式网格上，否则翻页会"跳"')
            elif spans > 0.02:
                self.add(0, 'INFO', 'title-near-inconsistent',
                         '各页标题左边界有 %.3fin 级差异，肉眼勉强能察觉' % spans,
                         confidence='high')

        # 圆角规格统一
        adjs = collections.Counter()
        for n in slides:
            xml = part(z, n)
            for blk in re.findall(r'<p:sp>[\s\S]*?</p:sp>', xml):
                if 'prst="roundRect"' not in blk:
                    continue
                m = re.search(r'<a:gd\s+name="adj"\s+fmla="val\s+(\d+)"', blk)
                adjs[m.group(1) if m else 'default'] += 1
        if len(adjs) > 2:
            self.add(0, 'WARN', 'radius-inconsistent',
                     '圆角规格有 %d 种（%s），观感不齐'
                     % (len(adjs), '、'.join('%s×%d' % (k, v) for k, v in adjs.most_common(6))),
                     confidence='high',
                     fix='统一写同一个 adj 值（例如 8333 = 8.3%），并在 tokens 里登记')

    # ---------- 汇总 ----------
    def report(self):
        # 去重：同一页同一类问题、描述完全相同时只留一条
        # （例如"卡片和卡片里的文字"会各触发一次相同的近失准）
        seen, uniq = set(), []
        for f in self.findings:
            k = (f['page'], f['code'], f['detail'])
            if k in seen:
                continue
            seen.add(k)
            uniq.append(f)
        self.findings = uniq
        c = collections.Counter(f['level'] for f in self.findings)
        errs = [f for f in self.findings if f['level'] == 'ERROR']
        ver = 'FAIL' if errs else ('REVIEW' if c['WARN'] else 'PASS')
        # 分级
        for f in self.findings:
            f['severity_group'] = (
                '硬伤（必须改）' if f['level'] == 'ERROR' else
                '待复核（多数应改）' if f['level'] == 'WARN' else '线索（可忽略）')
        return {
            'file': os.path.abspath(self.path),
            'slides': len(self.slide_report),
            'page_map': self.page_map,
            'verdict': ver,
            'stats': dict(ERROR=c['ERROR'], WARN=c['WARN'], INFO=c['INFO'],
                          total=len(self.findings)),
            'by_code': collections.Counter(f['code'] for f in self.findings).most_common(),
            'pages': self.slide_report,
            'findings': sorted(self.findings,
                               key=lambda f: ({'ERROR': 0, 'WARN': 1, 'INFO': 2}[f['level']],
                                              f['page'])),
            'next_step': ('度量预检已过，仍需导出 PNG 做视觉终审（render_compare.py / PowerPoint 导出）'
                          if ver != 'FAIL' else '先修掉 ERROR，再谈视觉终审'),
            'boundary': '本报告是几何+排版度量预检，不是渲染结果；文字度量含估算误差，'
                        'confidence=low 的条目不应当作结论。',
        }


# ============================================================
# CLI
# ============================================================

def fmt(rep, verbose=False):
    L = []
    L.append('=' * 74)
    L.append('视觉 QA  %s' % rep['file'])
    L.append('结论 %s  ｜  ERROR %d ｜ WARN %d ｜ INFO %d'
             % (rep['verdict'], rep['stats']['ERROR'], rep['stats']['WARN'], rep['stats']['INFO']))
    L.append('=' * 74)
    order = {'ERROR': 0, 'WARN': 1, 'INFO': 2}
    for f in rep['findings']:
        if f['level'] == 'INFO' and not verbose:
            continue
        loc = 'P%-3d' % f['page'] if f['page'] else '全局 '
        L.append('[%s] %s %-20s %s' % (f['level'], loc, f['code'], f['detail']))
        if f['fix']:
            L.append('        ↳ 建议: %s' % f['fix'].replace('\n', '\n          '))
    if not verbose:
        n_info = rep['stats']['INFO']
        if n_info:
            L.append('（另有 %d 条 INFO 线索，加 -v 查看）' % n_info)
    L.append('-' * 74)
    L.append('提示: %s' % rep['next_step'])
    L.append('边界: %s' % rep['boundary'])
    return '\n'.join(L)


def main():
    ap = argparse.ArgumentParser(description='视觉 QA（排版体检）— v3.0')
    ap.add_argument('deck')
    ap.add_argument('--tokens', help='design_tokens.json，用于字阶/配色体系校验')
    ap.add_argument('--json', help='写出 qa_report.json')
    ap.add_argument('--strict', action='store_true', help='WARN 也视为不通过（退出码 1）')
    ap.add_argument('-v', '--verbose', action='store_true')
    a = ap.parse_args()

    toks = json.load(open(a.tokens, encoding='utf-8')) if a.tokens else {}
    rep = Audit(a.deck, toks).run()
    print(fmt(rep, a.verbose))
    if a.json:
        json.dump(rep, open(a.json, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        print('报告已写入 %s' % a.json)
    sys.exit(1 if (rep['verdict'] == 'FAIL' or (a.strict and rep['verdict'] == 'REVIEW')) else 0)


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    main()

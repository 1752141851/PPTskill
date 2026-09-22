from opc import zip_slide_map
# -*- coding: utf-8 -*-
"""
pptx_forensics.py — PPTX 高级动画技术取证器

用途：从任意 .pptx 中抽取可复现的 OOXML 技术模式，输出结构化证据。
纯标准库实现，无需 python-pptx。

用法：
    python pptx_forensics.py <file.pptx> [--full]
    python pptx_forensics.py --scan <dir>      # 批量扫描汇总
"""
import zipfile, re, os, sys, json, collections

EMU = 914400  # 1 inch


# ---------- 基础工具 ----------
def _iter_shapes(x):
    """产出 (tag, attrs, inner_xml) —— 支持带属性的 <p:sp ...>"""
    for m in re.finditer(r'<p:(sp|pic|grpSp|graphicFrame|contentPart)(\s[^>]*)?>(.*?)</p:\1>',
                         x, re.S):
        yield m.group(1), (m.group(2) or ''), m.group(3)


def _num(s, default=0):
    try:
        return int(s)
    except (TypeError, ValueError):
        return default


def _rot_deg(v):
    """OOXML rot 单位 1/60000 度"""
    return round(_num(v) / 60000.0, 2)


class SlideInfo:
    def __init__(self, idx, xml, cw, ch):
        self.idx = idx
        self.xml = xml
        self.cw, self.ch = cw, ch

    # --- 画布外元素 ---
    def off_canvas(self):
        out = []
        for tag, attrs, blk in _iter_shapes(self.xml):
            nm = re.search(r'name="([^"]*)"', attrs)
            off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>\s*<a:ext cx="(\d+)" cy="(\d+)"', blk)
            if not off:
                continue
            ox, oy, cx, cy = map(_num, off.groups())
            if ox < 0 or oy < 0 or ox + cx > self.cw or oy + cy > self.ch:
                rot = re.search(r'<a:xfrm[^>]*rot="(-?\d+)"', blk)
                txt = re.findall(r'<a:t>(.*?)</a:t>', blk)
                out.append(dict(name=nm.group(1) if nm else '?', tag=tag,
                                x=ox, y=oy, cx=cx, cy=cy,
                                rot_deg=_rot_deg(rot.group(1)) if rot else 0.0,
                                text=''.join(txt)[:40]))
        return out

    # --- 旋转元素 ---
    def rotations(self):
        out = []
        for tag, attrs, blk in _iter_shapes(self.xml):
            rot = re.search(r'<a:xfrm[^>]*rot="(-?\d+)"', blk)
            if not rot:
                continue
            nm = re.search(r'name="([^"]*)"', attrs)
            out.append(dict(name=nm.group(1) if nm else '?', tag=tag,
                            rot_deg=_rot_deg(rot.group(1))))
        return out

    # --- 切换 ---
    def transition(self):
        # 一页可能有多个 AlternateContent（历史残留），逐个扫，找真正带 morph 的那个
        for m in re.finditer(r'<mc:AlternateContent[^>]*>(.*?)</mc:AlternateContent>',
                             self.xml, re.S):
            if 'morph' in m.group(1):
                opt = re.search(r'morph option="([^"]+)"', m.group(1))
                dur = re.search(r'p14:dur="(\d+)"', m.group(1))
                return dict(kind='morph', option=opt.group(1) if opt else '?',
                            dur_ms=_num(dur.group(1)) if dur else None)
        m = re.search(r'<p:transition([^>]*)>(.*?)</p:transition>', self.xml, re.S)
        if m:
            eff = re.search(r'<p:(\w+)(?:\s|/>)', m.group(2))
            return dict(kind=eff.group(1) if eff else '?', raw=m.group(1).strip())
        m = re.search(r'<p:transition([^>]*)/>', self.xml)
        if m:
            return dict(kind='?', raw=m.group(1).strip())
        return None

    # --- 动画 ---
    def animations(self):
        t = re.search(r'<p:timing>(.*?)</p:timing>', self.xml, re.S)
        if not t:
            return None
        t = t.group(1)
        eff = collections.Counter()
        for k in ['animMotion', 'animRot', 'animScale', 'animEffect', 'animClr', 'anim', 'set']:
            n = len(re.findall(r'<p:%s[ />]' % k, t))
            if n:
                eff[k] = n
        presets = collections.Counter(re.findall(r'presetID="(\d+)" presetClass="(\w+)"', t))
        evts = collections.Counter(re.findall(r'evt="(\w+)"', t))
        trig = len(re.findall(r'<p:cond evt="onClick"[^>]*>\s*<p:tgtEl>\s*<p:spTgt', t))
        return dict(cTn=len(re.findall(r'<p:cTn\b', t)),
                    clickEffect=self.xml.count('clickEffect'),
                    afterEffect=self.xml.count('afterEffect'),
                    withEffect=self.xml.count('withEffect'),
                    effects=dict(eff),
                    presets={'%s/%s' % k: v for k, v in presets.most_common(8)},
                    events=dict(evts), trigger_count=trig,
                    loops=len(re.findall(r'repeatCount="indefinite"', t)),
                    autoplay=self.xml.count('autoRev="1"'))

    # --- 媒体 ---
    def media(self):
        out = {}
        if 'videoFile' in self.xml:
            out['video'] = len(re.findall(r'<a:videoFile', self.xml))
            out['video_autoplay'] = len(re.findall(r'<p14:media[^>]*>', self.xml))
        if 'audioFile' in self.xml:
            out['audio'] = len(re.findall(r'<a:audioFile', self.xml))
        return out

    # --- 3D ---
    def three_d(self):
        return dict(scene3d=self.xml.count('<a:scene3d'),
                    sp3d=self.xml.count('<a:sp3d'),
                    bevel=self.xml.count('<a:bevel'))

    # --- 自定义几何 ---
    def geometry(self):
        return dict(custGeom=len(re.findall(r'<a:custGeom', self.xml)),
                    prstGeom=len(re.findall(r'<a:prstGeom', self.xml)),
                    path=len(re.findall(r'<a:path\b', self.xml)))

    def texts(self):
        return [t.strip() for t in re.findall(r'<a:t>(.*?)</a:t>', self.xml, re.S) if t.strip()]


class PptxForensics:
    def __init__(self, path):
        self.path = path
        self.z = zipfile.ZipFile(path)
        self.names = self.z.namelist()
        pr = self._read('ppt/presentation.xml')
        m = re.search(r'<p:sldSz[^>]*cx="(\d+)" cy="(\d+)"', pr)
        self.cw, self.ch = (map(_num, m.groups()) if m else (12192000, 6858000))
        self.cw, self.ch = int(self.cw), int(self.ch)
        self.embedded_fonts = re.findall(r'typeface="([^"]+)"',
                                        ''.join(re.findall(r'<p:embeddedFont>.*?</p:embeddedFont>', pr, re.S)))
        self.sections = '<p:sectionLst' in pr
        self.page_map = zip_slide_map(self.z)
        self.slide_paths = [p['part'] for p in self.page_map]

    def _read(self, n):
        try:
            return self.z.read(n).decode('utf-8', 'ignore')
        except KeyError:
            return ''

    def slides(self):
        for p in self.page_map:
            yield SlideInfo(p['page'], self._read(p['part']), self.cw, self.ch)

    def media_inventory(self):
        mt = collections.Counter()
        big = []
        for n in self.names:
            # 目录项（'ppt/media/'）不是媒体文件，必须排除，
            # 否则 counts 里会多出一个空的 'ppt/media/' 键，把"51 张图"
            # 这种虚高数字写进报告。
            if n.startswith('ppt/media/') and not n.endswith('/'):
                ext = n.rsplit('.', 1)[-1].lower()
                mt[ext] += 1
                big.append((self.z.getinfo(n).file_size, n))
        big.sort(reverse=True)
        return dict(counts=dict(mt), largest=[(round(s / 1048576, 2), n) for s, n in big[:10]])

    def report(self):
        r = dict(file=os.path.basename(self.path),
                 size_mb=round(os.path.getsize(self.path) / 1048576, 1),
                 canvas=[self.cw, self.ch],
                 canvas_169=(self.cw == 12192000 and self.ch == 6858000),
                 slides=len(self.slide_paths),
                 # 只数真正的母版/版式 xml：_rels/ 下的关系文件和目录项
                 # 会把数量翻倍（14 个版式会被数成 28）。
                 masters=len([n for n in self.names
                              if re.match(r'ppt/slideMasters/[^/]+\.xml$', n)]),
                 layouts=len([n for n in self.names
                              if re.match(r'ppt/slideLayouts/[^/]+\.xml$', n)]),
                 embedded_fonts=self.embedded_fonts, sections=self.sections,
                 media=self.media_inventory())
        per = []
        for s in self.slides():
            per.append(dict(idx=s.idx, transition=s.transition(), anim=s.animations(),
                            media=s.media(), threed=s.three_d(), geom=s.geometry(),
                            off_canvas=len(s.off_canvas()),
                            rotations=[x['rot_deg'] for x in s.rotations()],
                            text_chars=sum(len(t) for t in s.texts())))
        r['page_map'] = self.page_map
        for record, page in zip(per, self.page_map):
            record.update(part=page['part'], part_index=page['part_index'])
        r['per_slide'] = per
        r['totals'] = dict(
            morph=sum(1 for p in per if p['transition'] and p['transition']['kind'] == 'morph'),
            ctn=sum((p['anim'] or {}).get('cTn', 0) for p in per),
            triggers=sum((p['anim'] or {}).get('trigger_count', 0) for p in per),
            off_canvas=sum(p['off_canvas'] for p in per),
            rotations=sum(len(p['rotations']) for p in per),
            scene3d=sum(p['threed']['scene3d'] for p in per),
            custGeom=sum(p['geom']['custGeom'] for p in per))
        return r


def main():
    import argparse
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('pptx',nargs='?')
    ap.add_argument('--scan',metavar='DIRECTORY')
    ap.add_argument('--full',action='store_true')
    ap.add_argument('--out',default='forensics_scan.json',help='Batch scan output')
    args=ap.parse_args()
    if bool(args.pptx)==bool(args.scan):
        ap.error('Provide one PPTX or --scan DIRECTORY')
    if args.scan:
        if not os.path.isdir(args.scan):
            ap.error('Scan directory does not exist')
        rows = []
        for root, _, fs in os.walk(args.scan):
            for f in fs:
                if f.lower().endswith('.pptx') and not f.startswith('~$'):
                    try:
                        rows.append(PptxForensics(os.path.join(root, f)).report())
                    except Exception as e:
                        print('ERR', f, e)
        with open(args.out, 'w', encoding='utf-8') as stream:
            json.dump(rows, stream, ensure_ascii=False, indent=1)
        print('scanned', len(rows))
        return
    r = PptxForensics(args.pptx).report()
    if args.full:
        print(json.dumps(r, ensure_ascii=False, indent=1))
    else:
        for k, v in r.items():
            if k != 'per_slide':
                print('%-16s %s' % (k, v))
        print('\n页 | 切换 | cTn | 触发器 | 画布外 | 旋转 | 3D | custGeom')
        for p in r['per_slide']:
            tr = (p['transition'] or {}).get('kind', '-')
            print(' %-3d %-8s %-5d %-6d %-6d %-5d %-4d %-6d' % (
                p['idx'], tr, (p['anim'] or {}).get('cTn', 0),
                (p['anim'] or {}).get('trigger_count', 0), p['off_canvas'],
                len(p['rotations']), p['threed']['scene3d'], p['geom']['custGeom']))


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    main()

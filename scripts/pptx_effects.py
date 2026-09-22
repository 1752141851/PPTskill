# -*- coding: utf-8 -*-
"""
pptx_effects.py — 跨设备 PPTX 高级动效生成库

设计原则
    1. 纯标准库。不依赖 python-pptx，不依赖 PowerPoint，不依赖操作系统。
       Windows / macOS / Linux 都能跑，产出的 .pptx 到处能播。
    2. 直接操作 OOXML，因为平滑切换、动画时序、3D、触发器这些东西
       python-pptx 的 API 层根本表达不了。
    3. 所有写入的结构都以"PowerPoint 自己会生成的样子"为准，可被真实
       PowerPoint 识别（已实机验证，见 tests/）。

覆盖能力
    duplicate_slide          复制幻灯片 —— 平滑切换的前提，没有它就没有 morph
    set_transition           平滑切换 / 淡入 / 推入
    set_rotation             按形状名设置旋转角（伪旋转的基础）
    set_position             按形状名设置位置（飞行构图的基础）
    pseudo_rotation          一键生成整段伪旋转（圆环连续转动）
    fly_in                   一键生成飞行构图（元素从画布外滑入/滑出）
    set_timing               写入动画时序（进入 / 强调 / 退出，含触发器）
    add_trigger              点击对象A → 触发对象B 的动画
    set_video / set_audio    媒体播放条件（自动播 / 点击播 / 循环）
    set_3d                   3D 透视与形变
    set_custgeom             手绘矢量路径

用法
    from pptx_effects import Pptx, inch
    d = Pptx("in.pptx")
    d.duplicate_slide(1)          # 复制第1页
    d.set_morph(2)                # 给第2页设平滑切换
    d.set_rotation(1, "圆环", 0)
    d.set_rotation(2, "圆环", 90)  # morph 补间 → 看起来转 90°
    d.save("out.pptx")

⚠️ 单位约定（最容易踩的坑）
    本库**所有坐标与尺寸都是 EMU**（English Metric Unit），不是英寸、不是磅。
    1 英寸 = 914400 EMU，1 磅 = 12700 EMU。
    直接用英寸数字会被原样写进 XML，形状缩成一个点，而 PowerPoint 不报错。
    请统一用 inch() / pt() 换算：
        d.add_shape(1, 'bg', *inch(0, 0, 13.333, 7.5), fill='FFFFFF')
        d.add_textbox(1, '标题', *inch(1.25, 0.9, 10.8, 1.1), '文字', size=36)
    例外：add_textbox 的 size 参数、set_timing 的 dur/delay 用磅/毫秒。
"""
import zipfile, re, os, shutil, copy, sys

NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main'
NS_P159 = 'http://schemas.microsoft.com/office/powerpoint/2015/09/main'

# 16:9 默认画布（EMU）
SLIDE_W, SLIDE_H = 12192000, 6858000
EMU_PER_DEG = 60000
EMU_PER_IN = 914400          # 1 英寸
EMU_PER_PT = 12700           # 1 磅


def inch(*vals):
    """英寸 → EMU 的换算助手。**本库所有坐标与尺寸都用 EMU**，不是英寸。

    这个坑踩过一次：直接传 1.25（本意英寸）会被原样写进 XML，
    变成 1 EMU ≈ 0.0000027 英寸，形状缩成一个点，
    而 PowerPoint 不会报错——它只会安静地画出一个看不见的东西。

    正确写法：
        from pptx_effects import Pptx, inch
        d.add_shape(1, 'bg', *inch(0, 0, 13.333, 7.5), fill='FFFFFF')
        d.add_textbox(1, '标题', *inch(1.25, 0.9, 10.8, 1.1), '标题文字', size=36)
    """
    return tuple(int(round(float(v) * EMU_PER_IN)) for v in vals)


def pt(v):
    """磅 → EMU。"""
    return int(round(float(v) * EMU_PER_PT))

# 进入动画预设 ID（PowerPoint 内部编号）
ENTRANCE = {
    'appear': 1, 'flyIn': 2, 'blinds': 3, 'box': 4, 'checkerboard': 5,
    'circle': 6, 'crawl': 7, 'diamond': 8, 'dissolve': 9, 'fade': 10,
    'flashOnce': 11, 'peek': 12, 'plus': 13, 'randomBars': 14, 'spiral': 15,
    'split': 16, 'stretch': 17, 'strips': 18, 'swirl': 19, 'wedge': 20,
    'wheel': 21, 'wipe': 22, 'zoom': 23, 'float': 42, 'grow': 47,
}
EMPHASIS = {
    'pulse': 6, 'spin': 8, 'growShrink': 3, 'colorPulse': 4,
    'transparency': 9, 'teeter': 20, 'bold': 11, 'wave': 27,
}
EXIT = {
    'fade': 10, 'disappear': 1, 'flyOut': 2, 'wipe': 22, 'zoom': 23,
    'shrink': 38, 'random': 24,
}

# animEffect 的 filter 值
EFFECT_FILTER = {
    'fade': 'fade', 'dissolve': 'dissolve', 'wipe': 'wipe(up)',
    'appear': None, 'flashOnce': 'fade',
}

_WIPE_DIR = {
    'left': 'wipe(up)', 'right': 'wipe(down)', 'up': 'wipe(right)',
    'down': 'wipe(left)', 'upleft': 'wipe(downRight)', 'upright': 'wipe(downLeft)',
    'downleft': 'wipe(upRight)', 'downright': 'wipe(upLeft)',
}

# 随包底稿：16:9，1 页空页 + 完整主题
BLANK_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          os.pardir, 'assets', 'blank_16x9.pptx')


def _deg2rot(deg):
    return int(round(deg * EMU_PER_DEG)) % (360 * EMU_PER_DEG)


def _xml_escape(s):
    return (str(s).replace('&', '&amp;').replace('<', '&lt;')
            .replace('>', '&gt;').replace('"', '&quot;'))


def image_px_bytes(data):
    """纯 stdlib 从内存字节读图片真实像素尺寸 (w, h)。读不出来返回 (None, None)。

    支持 PNG / JPEG / GIF / BMP。与 image_px 用同一套判定逻辑，
    给 replace_media 用：换图前先比对新旧尺寸，比例差太多就提前告警
    ——否则 morph 过程中图片会"抽一下"。
    """
    import struct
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
        if data[:2] == b'\xff\xd8':
            i, n = 2, len(data)
            while i < n:
                while i < n and data[i] != 0xFF:
                    i += 1
                while i < n and data[i] == 0xFF:
                    i += 1
                if i >= n:
                    break
                mk = data[i]
                i += 1
                if mk in (0xD8, 0x01) or 0xD0 <= mk <= 0xD7:
                    continue
                if i + 2 > n:
                    break
                seg = struct.unpack('>H', data[i:i + 2])[0]
                if mk in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                          0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    if i + 7 > n:
                        break
                    h, w = struct.unpack('>HH', data[i + 3:i + 7])
                    return w, h
                i += seg
    except Exception:
        pass
    return None, None


def image_px(path):
    """纯 stdlib 读图片真实像素尺寸 (w, h)。读不出来返回 (None, None)。

    用途：add_picture 在只给一边尺寸时按原图比例补齐另一边，
    以及视觉 QA 判断"图片有没有被拉变形"。支持 PNG/JPEG/GIF/BMP/TIFF。
    """
    try:
        with open(path, 'rb') as f:
            return image_px_bytes(f.read())
    except Exception:
        return None, None


import opc
import posixpath


class Pptx:
    # ------------------------------------------------------------------ 载入
    def __init__(self, path=None):
        self.parts = {}          # name -> bytes
        self.path = path
        if path:
            with zipfile.ZipFile(path) as z:
                for n in z.namelist():
                    # 刻意**保留** ZIP 目录项（如 'ppt/media/'，读出来是空字节）。
                    # 不要在这里过滤：PowerPoint 存盘的文件普遍带目录项，
                    # 过滤掉会让"读入→保存"凭空少掉若干成员，
                    # pptx_diff 立刻报一堆"部件被删除"。目录项的处理放在
                    # 各自的消费者里（verify / forensics / deck_audit 等显式跳过）。
                    self.parts[n] = z.read(n)
        self._slide_cache = {}
        pr = self._read('ppt/presentation.xml')
        m = re.search(r'<p:sldSz[^>]*cx="(\d+)" cy="(\d+)"', pr)
        self.cw, self.ch = (int(m.group(1)), int(m.group(2))) if m else (SLIDE_W, SLIDE_H)

    # ------------------------------------------------------- 从底稿新建
    @classmethod
    def blank(cls):
        """用随包附带的 16:9 空白底稿新建一份 deck（全程不需要 python-pptx）。

        底稿只有 1 页空页 + 完整主题/母版/版式。之后用 duplicate_slide 复制
        出需要的页数，再用 add_shape / add_textbox 铺版式。
        """
        if not os.path.exists(BLANK_PATH):
            raise FileNotFoundError('缺少底稿: %s' % BLANK_PATH)
        return cls(BLANK_PATH)

    # ------------------------------------------------------------- 基础读写
    def _read(self, name):
        b = self.parts.get(name)
        return b.decode('utf-8') if b else ''

    def _write(self, name, text):
        self.parts[name] = text.encode('utf-8')

    def names(self):
        return list(self.parts.keys())

    def slide_indices(self):
        out = []
        for n in self.parts:
            m = re.match(r'ppt/slides/slide(\d+)\.xml$', n)
            if m:
                out.append(int(m.group(1)))
        return sorted(out)

    def slide_path(self, idx):
        return 'ppt/slides/slide%d.xml' % idx

    def slide(self, idx):
        return self._read(self.slide_path(idx))

    def put_slide(self, idx, xml):
        self._write(self.slide_path(idx), xml)

    # ------------------------------------------------------- 幻灯片顺序管理
    def sldid_order(self):
        return [r['rid'] for r in opc.slide_map(self.parts)]

    def rid_to_slide(self):
        return {r['rid']:r['part_index'] for r in opc.slide_map(self.parts)}

    def order(self):
        """Display order expressed as slide part indices (not display page numbers)."""
        return [r['part_index'] for r in opc.slide_map(self.parts)]

    def page_map(self):
        return opc.slide_map(self.parts)

    def part_index_for_page(self, page):
        rows = self.page_map()
        if not isinstance(page, int) or not 1 <= page <= len(rows):
            raise IndexError('展示页码越界: %s' % page)
        return rows[page - 1]['part_index']

    def _max_rid_num(self):
        nums = [int(m.group(1)) for m in re.finditer(r'Id="rId(\d+)"', self._read('ppt/_rels/presentation.xml.rels'))]
        return max(nums) if nums else 0

    def _max_sldid_num(self):
        nums = [int(m.group(1)) for m in re.finditer(r'<p:sldId id="(\d+)"', self._read('ppt/presentation.xml'))]
        return max(nums) if nums else 255

    # ---------------------------------------------------------- 复制幻灯片
    def duplicate_slide(self, idx, after=True):
        """复制第 idx 页，返回新页索引。

        这是平滑切换的前提。不要用"从零重画"代替——
        morph 靠对象身份配对，重画的对象配不上（详见 references/01）。
        """
        source_rid = next(r['rid'] for r in self.page_map() if r['part_index'] == idx)
        new = max(self.slide_indices()) + 1
        # 1. 复制 slide xml
        self._write(self.slide_path(new), self.slide(idx))
        # 2. 复制 rels（媒体/版式引用）
        src_rels = 'ppt/slides/_rels/slide%d.xml.rels' % idx
        if src_rels in self.parts:
            self._write('ppt/slides/_rels/slide%d.xml.rels' % new, self._read(src_rels))
        # 3. 注册 Content_Types
        ct = self._read('[Content_Types].xml')
        override = ('<Override PartName="/ppt/slides/slide%d.xml" ContentType='
                    '"application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % new)
        if 'slide%d.xml' % new not in ct:
            ct = ct.replace('</Types>', override + '</Types>')
            self._write('[Content_Types].xml', ct)
        # 4. 注册 presentation rels
        rnum = self._max_rid_num() + 1
        rid = 'rId%d' % rnum
        rels = self._read('ppt/_rels/presentation.xml.rels')
        rel = ('<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/'
               '2006/relationships/slide" Target="slides/slide%d.xml"/>' % (rid, new))
        rels = rels.replace('</Relationships>', rel + '</Relationships>')
        self._write('ppt/_rels/presentation.xml.rels', rels)
        # 5. 插入 sldId（放在源页之后，保持放映顺序）
        pr = self._read('ppt/presentation.xml')
        sid = self._max_sldid_num() + 1
        new_sldid = '<p:sldId id="%d" r:id="%s"/>' % (sid, rid)
        # 找源页对应的 rId
        src_rid = source_rid
        if src_rid and ('r:id="%s"' % src_rid) in pr:
            m = re.search(r'(<p:sldId [^>]*r:id="%s"[^>]*/>)' % re.escape(src_rid), pr)
            insert_at = m.end() if after else m.start()
            pr = pr[:insert_at] + new_sldid + pr[insert_at:]
        else:
            pr = re.sub(r'(</p:sldIdLst>)', new_sldid + r'\1', pr)
        self._write('ppt/presentation.xml', pr)
        # Clone notes with their backlink; otherwise duplicate slides share notes.
        source = dict(self.parts)
        rows = opc.relationships(source, self.slide_path(new))
        changed = False
        for row in rows:
            if row.get('Type', '').endswith('/notesSlide'):
                old = opc.target_part(self.slide_path(idx), row['Target'])
                newnote = opc.copy_part_graph(source, self.parts, old,
                    {self.slide_path(idx): self.slide_path(new)})
                row['Target'] = posixpath.relpath(newnote, 'ppt/slides')
                changed = True
        if changed:
            opc.write_relationships(self.parts, self.slide_path(new), rows)
        return new

    def duplicate_range(self, idx, n):
        """连续复制 n 份，返回新页索引列表（用于伪旋转等需要多页的场景）"""
        out, cur = [], idx
        for _ in range(n):
            cur = self.duplicate_slide(cur, after=True)
            out.append(cur)
        return out

    def delete_slide(self, idx):
        """Delete an unreferenced slide and its exclusive notes; reject live links."""
        from xml.dom.minidom import parseString
        target = self.slide_path(idx)
        if target not in self.parts:
            raise KeyError(target)
        rows = opc.relationships(self.parts, target)
        notes = {opc.target_part(target,r['Target']) for r in rows
                 if r.get('Type','').endswith('/notesSlide') and r.get('TargetMode') != 'External'}
        for relpath in list(self.parts):
            if not relpath.endswith('.rels'):
                continue
            owner = opc.owner_part(relpath)
            for r in opc.relationships(self.parts, owner):
                if r.get('TargetMode') == 'External':
                    continue
                ref = opc.target_part(owner,r['Target'])
                if ref == target and owner not in notes | {'ppt/presentation.xml'}:
                    raise ValueError('其他部件仍引用待删页，请先处理链接: '+owner)
                if ref in notes and owner != target:
                    raise ValueError('待删页的备注仍被共享，请先分离备注: '+owner)
        staged = dict(self.parts)
        presrows = opc.relationships(staged,'ppt/presentation.xml')
        removed = {r['Id'] for r in presrows if r.get('TargetMode') != 'External'
                   and opc.target_part('ppt/presentation.xml',r['Target']) == target}
        opc.write_relationships(staged,'ppt/presentation.xml',[r for r in presrows if r['Id'] not in removed])
        dom = parseString(staged['ppt/presentation.xml'])
        for node in list(dom.getElementsByTagNameNS(NS_P,'sldId')):
            if node.getAttributeNS(NS_R,'id') in removed:
                node.parentNode.removeChild(node)
        staged['ppt/presentation.xml'] = dom.toxml(encoding='utf-8')
        doomed = notes | {target}
        for part in doomed:
            staged.pop(part,None);staged.pop(opc.rels_path(part),None)
        ct = parseString(staged['[Content_Types].xml'])
        for node in list(ct.getElementsByTagNameNS(opc.CT,'Override')):
            if node.getAttribute('PartName').lstrip('/') in doomed:
                node.parentNode.removeChild(node)
        staged['[Content_Types].xml'] = ct.toxml(encoding='utf-8')
        self.parts = staged

    # -------------------------------------------------------------- 切换效果
    # 清旧切换时必须连"带属性的" AlternateContent 一起清掉。写成
    # r'<mc:AlternateContent>' 是错的：真实节点带 xmlns:p159 等属性，
    # 匹配不到就会残留一个空壳，把新写的 morph 挡在后面。
    _CLEAR_TRANS = (
        (re.compile(r'<mc:AlternateContent\b[^>]*>.*?</mc:AlternateContent>', re.S), ''),
        (re.compile(r'<p:transition\b[^>]*/>', re.S), ''),
        (re.compile(r'<p:transition\b[^>]*>.*?</p:transition>', re.S), ''),
    )

    def _clear_transition(self, x):
        for pat, rep in self._CLEAR_TRANS:
            x = pat.sub(rep, x)
        return x

    def _put_transition(self, x, block):
        """把切换块插到 schema 要求的位置。

        <p:sld> 的子元素顺序是 cSld → clrMapOvr → transition → timing。
        直接 append 到 </p:sld> 前面，一旦该页已有 <p:timing>，切换就会
        排到 timing 之后 —— PowerPoint 能打开但**静默忽略**这个切换。
        """
        m = re.search(r'<p:timing\b', x)
        if m:
            return x[:m.start()] + block + x[m.start():]
        return x.replace('</p:sld>', block + '</p:sld>')

    def set_morph(self, idx, dur_ms=2000, option='byObject'):
        """设置平滑切换（morph）。

        OOXML 里它包在 mc:AlternateContent 中，Choice 放 p159:morph，
        Fallback 放 fade —— 所以不支持 morph 的版本会静默降级为淡入，不报错。
        """
        x = self._clear_transition(self.slide(idx))
        block = (
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
            ' xmlns:p159="%s"><mc:Choice Requires="p159">'
            '<p:transition spd="slow" xmlns:p14="%s" p14:dur="%d">'
            '<p159:morph option="%s"/></p:transition></mc:Choice>'
            '<mc:Fallback xmlns=""><p:transition spd="slow"><p:fade/></p:transition>'
            '</mc:Fallback></mc:AlternateContent>'
        ) % (NS_P159, NS_P14, dur_ms, option)
        self.put_slide(idx, self._put_transition(x, block))

    def set_transition(self, idx, kind='fade', dur_ms=None, direction=None):
        """普通切换。kind: fade / push / wipe / cover / split / none"""
        x = self._clear_transition(self.slide(idx))
        if kind == 'none':
            self.put_slide(idx, x)
            return
        attrs = ''
        if dur_ms:
            attrs += ' xmlns:p14="%s" p14:dur="%d"' % (NS_P14, dur_ms)
        inner = '<p:%s' % kind
        if direction:
            inner += ' dir="%s"' % direction
        inner += '/>'
        self.put_slide(idx, self._put_transition(x,
                       '<p:transition%s>%s</p:transition>' % (attrs, inner)))

    # ---------------------------------------------------------------- 形状层
    # 形状的 name / id 存在 <p:nvSpPr><p:cNvPr id="2" name="圆环"/> 里，
    # 不在 <p:sp> 标签自身属性上。所有解析都必须走下面两个助手。
    _SP_RE = re.compile(r'<p:(sp|pic|grpSp|graphicFrame)(\s[^>]*)?>(.*?)</p:\1>', re.S)
    _CNVPR_RE = re.compile(r'<p:cNvPr\b[^>]*>')

    @staticmethod
    def _name_of(blk):
        m = Pptx._CNVPR_RE.search(blk)
        if not m:
            return ''
        n = re.search(r'\bname="([^"]*)"', m.group(0))
        return n.group(1) if n else ''

    @staticmethod
    def _id_of(blk):
        m = Pptx._CNVPR_RE.search(blk)
        if not m:
            return None
        i = re.search(r'\bid="(\d+)"', m.group(0))
        return int(i.group(1)) if i else None

    def _iter_shapes(self, x):
        """产出 (match, name, id, block)。自动跳过 grpSp 里嵌套的重复 sp。"""
        for m in self._SP_RE.finditer(x):
            blk = m.group(3)
            yield m, self._name_of(blk), self._id_of(blk), blk

    def shapes(self, idx):
        """列出页面上的形状：[{id,name,kind,x,y,cx,cy,rot,off_canvas,text}]"""
        x = self.slide(idx)
        out = []
        for m, nm, sid, blk in self._iter_shapes(x):
            kind = m.group(1)
            off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>\s*<a:ext cx="(\d+)" cy="(\d+)"', blk)
            rot = re.search(r'<a:xfrm[^>]*rot="(-?\d+)"', blk)
            if not off:
                # group 没有自己的 off（继承子形状），仍列出但坐标 Unknown
                out.append(dict(id=sid, name=nm, kind=kind, x=0, y=0, cx=0, cy=0,
                                rot=round(int(rot.group(1)) / EMU_PER_DEG, 2) if rot else 0.0,
                                off_canvas=False,
                                text=''.join(re.findall(r'<a:t>(.*?)</a:t>', blk, re.S))[:40]))
                continue
            ox, oy, cx, cy = (int(g) for g in off.groups())
            out.append(dict(
                id=sid, name=nm,
                kind=kind, x=ox, y=oy, cx=cx, cy=cy,
                rot=round(int(rot.group(1)) / EMU_PER_DEG, 2) if rot else 0.0,
                off_canvas=(ox < 0 or oy < 0 or ox + cx > self.cw or oy + cy > self.ch),
                text=''.join(re.findall(r'<a:t>(.*?)</a:t>', blk, re.S))[:40]))
        return out

    def _rewrite_shape(self, idx, name, fn, nth=0):
        """对指定名称的形状执行 fn(blk) -> blk。nth 用于同名多实例。

        只改写形状自身的 block，且用 _name_of 精确识别名称，
        避免误伤文本里恰好出现 name="xxx" 的内容。
        """
        x = self.slide(idx)
        hits = [m for m in self._SP_RE.finditer(x) if self._name_of(m.group(3)) == name]
        if not hits:
            avail = sorted({s['name'] for s in self.shapes(idx) if s['name']})
            raise KeyError('形状未找到: %r (第%d页)。可用名称: %s' % (name, idx, avail))
        m = hits[min(nth, len(hits) - 1)]
        new_blk = fn(m.group(3))
        x = x[:m.start(3)] + new_blk + x[m.end(3):]
        self.put_slide(idx, x)

    def set_rotation(self, idx, name, deg, nth=0):
        """按形状名设置旋转角（度）。这是伪旋转的基础。"""
        rot = _deg2rot(deg)

        def fn(blk):
            if re.search(r'<a:xfrm[^>]*\brot="', blk):
                return re.sub(r'(<a:xfrm[^>]*)\brot="[-0-9]+"', r'\1rot="%d"' % rot, blk)
            if '<a:xfrm' in blk:
                return re.sub(r'<a:xfrm\b', '<a:xfrm rot="%d"' % rot, blk, count=1)
            # 无 xfrm：插到 spPr 开头
            return re.sub(r'(<p:spPr[^>]*>)', r'\1<a:xfrm rot="%d">' % rot + '</a:xfrm>', blk, count=1)
        self._rewrite_shape(idx, name, fn, nth)

    def set_position(self, idx, name, x=None, y=None, cx=None, cy=None, nth=0):
        """按形状名设置位置/尺寸（EMU）。这是飞行构图的基础。"""
        def fn(blk):
            def sub_off(m):
                nx = x if x is not None else int(m.group(1))
                ny = y if y is not None else int(m.group(2))
                return '<a:off x="%d" y="%d"/>' % (nx, ny)

            def sub_ext(m):
                ncx = cx if cx is not None else int(m.group(1))
                ncy = cy if cy is not None else int(m.group(2))
                return '<a:ext cx="%d" cy="%d"/>' % (ncx, ncy)
            blk = re.sub(r'<a:off x="(-?\d+)" y="(-?\d+)"/>', sub_off, blk, count=1)
            blk = re.sub(r'<a:ext cx="(\d+)" cy="(\d+)"/>', sub_ext, blk, count=1)
            return blk
        self._rewrite_shape(idx, name, fn, nth)

    def rename_shape(self, idx, old, new, nth=0):
        """重命名形状。morph 强制配对时让两个对象完全同名即可（可加 !! 前缀）。

        注意：改名只影响 <p:cNvPr name>，形状 id 不变。
        """
        x = self.slide(idx)
        hits = [m for m in self._SP_RE.finditer(x) if self._name_of(m.group(3)) == old]
        if not hits:
            raise KeyError('形状未找到: %s' % old)
        m = hits[min(nth, len(hits) - 1)]
        blk = m.group(3)
        cnv = self._CNVPR_RE.search(blk)
        if not cnv:
            raise KeyError('形状缺少 <p:cNvPr>，无法改名: %s' % old)
        new_cnv = re.sub(r'\bname="[^"]*"', 'name="%s"' % new, cnv.group(0), count=1)
        blk2 = blk[:cnv.start()] + new_cnv + blk[cnv.end():]
        x = x[:m.start(3)] + blk2 + x[m.end(3):]
        self.put_slide(idx, x)

    def force_pair(self, idx_a, name_a, idx_b, name_b=None):
        """把两页上的两个形状改成完全同名（加 !! 前缀），强制 morph 配对。

        PowerPoint 官方说明：绝大多数情况下同名 + 同 id 前缀 '!!' 会被强制配对。
        """
        name_b = name_b or name_a
        self.rename_shape(idx_a, name_a, '!!' + name_a)
        self.rename_shape(idx_b, name_b, '!!' + name_a)
        return '!!' + name_a

    def delete_shape(self, idx, name, nth=0):
        """删除形状。注意：删除会让 morph 认为"对象消失"，是硬切而非飞出。

        想让元素优雅离场，应改用 set_position 把它移到画布外，或做退出动画。
        """
        x = self.slide(idx)
        hits = [m for m in self._SP_RE.finditer(x) if self._name_of(m.group(3)) == name]
        if not hits:
            raise KeyError('形状未找到: %s' % name)
        m = hits[min(nth, len(hits) - 1)]
        self.put_slide(idx, x[:m.start()] + x[m.end():])

    def hide_shape(self, idx, name, hidden=True, nth=0):
        """隐藏/显示形状（<p:cNvPr hidden="1">）。隐藏对象不参与 morph 补间。"""
        def fn(blk):
            cnv = self._CNVPR_RE.search(blk)
            if not cnv:
                return blk
            tag = cnv.group(0)
            tag = re.sub(r'\s*hidden="[^"]*"', '', tag)
            if hidden:
                # 注意是 [-2:] 去掉 '/>' 两个字符；写成 [-1:] 会得到
                # <p:cNvPr .../" hidden="1"/>，XML 直接损坏。
                tag = (tag[:-2] + ' hidden="1"/>') if tag.endswith('/>') \
                    else (tag[:-1] + ' hidden="1">')
            return blk[:cnv.start()] + tag + blk[cnv.end():]
        self._rewrite_shape(idx, name, fn, nth)

    def z_to_top(self, idx, name, nth=0):
        """把形状移到最上层（重新插入到 spTree 末尾）。"""
        x = self.slide(idx)
        hits = [m for m in self._SP_RE.finditer(x) if self._name_of(m.group(3)) == name]
        if not hits:
            raise KeyError('形状未找到: %s' % name)
        m = hits[min(nth, len(hits) - 1)]
        blk = x[m.start():m.end()]
        x = x[:m.start()] + x[m.end():]
        close = re.search(r'</p:spTree>', x)
        self.put_slide(idx, x[:close.start()] + blk + x[close.start():])

    # ------------------------------------------------------------ 形状创建
    # 有了这几个方法，从一张空白底稿就能造出整份版式，不再依赖 python-pptx。
    def _next_sp_id(self, idx):
        ids = [s['id'] for s in self.shapes(idx) if s['id']]
        return (max(ids) + 1) if ids else 2

    def _into_sptree(self, idx, frag):
        """插入到 <p:spTree> 的**末尾**（z 序最上层）。

        z 序 = spTree 里的文档顺序，越靠后越靠上。锚在 </p:spTree> 前插入，
        后加的形状才会盖在先前形状之上；若锚在 </p:grpSpPr> 后面，每次插入
        都落在同一位置 → 后加的反倒被压在下面，文字会被背景图形盖住。
        """
        x = self.slide(idx)
        m = re.search(r'</p:spTree>', x)
        if not m:
            raise ValueError('第%d页没有 </p:spTree>' % idx)
        self.put_slide(idx, x[:m.start()] + frag + x[m.start():])

    @staticmethod
    def _rgb(c):
        if isinstance(c, (tuple, list)):
            return '%02X%02X%02X' % tuple(int(v) for v in c)
        return str(c).lstrip('#').upper()

    @staticmethod
    def _xfrm(x, y, cx, cy, rot=None):
        r = ' rot="%d"' % _deg2rot(rot) if rot else ''
        return ('<a:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                % (r, int(x), int(y), int(cx), int(cy)))

    def add_shape(self, idx, name, x, y, cx, cy, preset='rect',
                  fill='4472C4', line=None, line_w=12700, rot=None,
                  alpha=None, name_unique=True, adj=None):
        """加一个自选图形。preset 用 DrawingML 名：rect/roundRect/ellipse/
        triangle/rtTriangle/diamond/rightArrow/chevron/pie/donut/arc/star5/
        hexagon/parallelogram/trapezoid/wave/cloud 等。

        fill=None 表示无填充（配合 line 画框）。
        adj：形状调整值百分比（0–50）。roundRect 用它统一圆角规格，
             例如 adj=8.33 就是"圆角半径 = 短边 8.33%"。
             不传则用 PowerPoint 缺省（roundRect 为 16.67%）。
        """
        sid = self._next_sp_id(idx)
        fill_xml = ('<a:noFill/>' if fill is None else
                    '<a:solidFill><a:srgbClr val="%s">%s</a:srgbClr></a:solidFill>'
                    % (self._rgb(fill),
                       '<a:alpha val="%d"/>' % int(alpha * 1000) if alpha is not None else ''))
        line_xml = ('<a:ln w="%d"><a:noFill/></a:ln>' % line_w if line is None else
                    '<a:ln w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>'
                    % (line_w, self._rgb(line)))
        avlst = ('<a:avLst><a:gd name="adj" fmla="val %d"/></a:avLst>'
                 % int(round(adj * 1000)) if adj is not None else '<a:avLst/>')
        sp = ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
              '<p:spPr>%s<a:prstGeom prst="%s">%s</a:prstGeom>%s%s</p:spPr>'
              '<p:txBody><a:bodyPr rtlCol="0"/><a:lstStyle/><a:p/></p:txBody></p:sp>'
              % (sid, _xml_escape(name), self._xfrm(x, y, cx, cy, rot), preset, avlst,
                 fill_xml, line_xml))
        self._into_sptree(idx, sp)
        return sid

    def add_line(self, idx, name, x1, y1, x2, y2, color='FFFFFF', w=12700):
        """加一条直线（用 custGeom 画，避免翻转处理）。"""
        sid = self._next_sp_id(idx)
        span_x, span_y = x2 - x1, y2 - y1
        L = max(abs(span_x), 1)
        H = max(abs(span_y), 1)
        px = 100000 if span_x >= 0 else 0
        py = 100000 if span_y >= 0 else 0
        path = ('<a:path w="100000" h="100000"><a:moveTo><a:pt x="%d" y="%d"/></a:moveTo>'
                '<a:lnTo><a:pt x="%d" y="%d"/></a:lnTo><a:close/></a:path>' % (0, 0, px, py))
        sp = ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
              '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
              '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
              '<a:rect l="0" t="0" r="r" b="b"/><a:pathLst>%s</a:pathLst></a:custGeom>'
              '<a:noFill/><a:ln w="%d" cap="flat"><a:solidFill><a:srgbClr val="%s"/>'
              '</a:solidFill></a:ln></p:spPr>'
              '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
              % (sid, _xml_escape(name), min(x1, x2), min(y1, y2), L, H, path, w, self._rgb(color)))
        self._into_sptree(idx, sp)
        return sid

    def add_textbox(self, idx, name, x, y, cx, cy, text, size=24, color='FFFFFF',
                    bold=False, align='ctr', anchor='ctr', font=None, line_spacing=None,
                    italic=False, wrap=True):
        """加一个文本框。size 单位 pt。align: l/ctr/r；anchor: t/ctr/b。

        文本里的 \n 会拆成多个段落。
        """
        sid = self._next_sp_id(idx)
        tf = font or '微软雅黑'
        paras = []
        for ln in str(text).split('\n'):
            # line_spacing 是倍数字面量（1.0=单倍、1.35=135%）；
            # a:spcPct 的单位是 1/1000 百分比 → 单倍=100000。写 *1000 会变成 1.35%，
            # 行高趋近于 0，多段落会全部叠在同一行上（实测渲染成“糊成一团”）。
            spacing = ('<a:lnSpc><a:spcPct val="%d"/></a:lnSpc>' % int(round(line_spacing * 100000))
                       if line_spacing else '')
            paras.append(
                '<a:p><a:pPr algn="%s">%s</a:pPr><a:r>'
                '<a:rPr lang="zh-CN" altLang="en-US" sz="%d" b="%d" i="%d" dirty="0">'
                '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
                '<a:latin typeface="%s"/><a:ea typeface="%s"/></a:rPr>'
                '<a:t>%s</a:t></a:r></a:p>'
                % (align, spacing, int(size * 100), 1 if bold else 0, 1 if italic else 0,
                   self._rgb(color), _xml_escape(tf), _xml_escape(tf), _xml_escape(ln)))
        wrap_attr = 'square' if wrap else 'none'
        sp = ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/>'
              '</p:nvSpPr><p:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
              '<a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="%s" rtlCol="0" anchor="%s">'
              '<a:normAutofit/></a:bodyPr><a:lstStyle/>%s</p:txBody></p:sp>'
              % (sid, _xml_escape(name), self._xfrm(x, y, cx, cy), wrap_attr, anchor,
                 ''.join(paras)))
        self._into_sptree(idx, sp)
        return sid

    # ---------------------------------------------------------------- 片段合并
    def merge_fragment(self, idx, fragment, color_map=None, size_map=None,
                       dx=0, dy=0, src=None, src_page=None, rename_prefix=None):
        """把一段**形状级 XML 片段**合并进指定页（组件库复用的正式入口）。

        组件库（component_extractor.py）产出的是"一页里所有形状的 XML"，
        直接塞进去一定会踩三个坑，这里一次全处理掉：

          1. cNvPr id 冲突：同一页 id 必须唯一，否则 morph 会配错对象、
             PowerPoint 甚至可能丢动画。→ 自动整体平移到当前页最大 id 之后。
          2. 颜色不在目标设计系统里：直接搬过来的组件带着原模板的色，
             视觉 QA 会判"杂色拉低质感"。→ 用 color_map 批量换色。
          3. 字号不匹配：原模板 20pt 的正文放进 14pt 体系的稿子会失衡。
             → 用 size_map 批量改字号。

        dx / dy 单位 EMU，用于把组件摆到版心内合适位置。

        依赖媒体的片段（图/视频/图表）必须给 src + src_page，本方法会把
        媒体部件一并搬过来并重连关系；给了 src 却找不到引用时**直接报错**
        而不是静默产出坏文件——静默坏文件是最贵的 bug。
        """
        fragment = (fragment or '').strip()
        if not fragment:
            return 0
        if fragment.startswith('<!--'):                     # 去掉注释头
            fragment = fragment.split('-->', 1)[-1].strip()

        x = self.slide(idx)
        cur_max = max([int(v) for v in re.findall(r'<p:cNvPr\b[^>]*\bid="(\d+)"', x)]
                      or [1])
        fids = [int(v) for v in re.findall(r'<p:cNvPr\b[^>]*\bid="(\d+)"', fragment)]
        off = cur_max - min(fids) + 1 if fids else 0

        # --- 1. id 平移（cNvPr 的 id 和 timing 里的 spTgt spid 都要跟上）---
        if off:
            fragment = re.sub(r'(<p:cNvPr\b[^>]*?)\bid="(\d+)"',
                              lambda m: m.group(1) + 'id="%d"' % (int(m.group(2)) + off),
                              fragment)
            fragment = re.sub(r'(<p:spTgt\b[^>]*?)\bspid="(\d+)"',
                              lambda m: m.group(1) + 'spid="%d"' % (int(m.group(2)) + off),
                              fragment)
        # 名称去重
        if rename_prefix:
            fragment = re.sub(r'(<p:cNvPr\b[^>]*?\bname=")([^"]*)(")',
                              lambda m: m.group(1) + rename_prefix + m.group(2) + m.group(3),
                              fragment)

        # --- 2. 换色 ---
        for old, new in (color_map or {}).items():
            o, n = self._rgb(old), self._rgb(new)
            fragment = re.sub(r'(<a:srgbClr\s+val=")(%s)(")' % re.escape(o),
                              lambda m: m.group(1) + n + m.group(3),
                              fragment, flags=re.I)

        # --- 3. 改字号 ---
        for old, new in (size_map or {}).items():
            fragment = fragment.replace('sz="%d"' % int(float(old) * 100),
                                        'sz="%d"' % int(float(new) * 100))

        # --- 4. 位置偏移 ---
        if dx or dy:
            def shift(m):
                return 'x="%d" y="%d"' % (int(m.group(1)) + dx, int(m.group(2)) + dy)
            fragment = re.sub(r'x="(-?\d+)"\s+y="(-?\d+)"', shift, fragment)

        # --- 5. Preserve types, recursive dependencies, and distinct same-name media. ---
        rids = sorted(set(re.findall(r'r:(?:embed|link|id)="([^"]+)"', fragment)))
        if rids:
            if not (src and src_page):
                raise ValueError('片段依赖资源关系，必须提供 src 与 src_page')
            srcobj = src if isinstance(src, Pptx) else Pptx(src)
            source = dict(srcobj.parts)
            staged = dict(self.parts)
            owner = self.slide_path(idx)
            source_owner = srcobj.slide_path(src_page)
            source_rows = {r['Id']:r for r in opc.relationships(source, source_owner)}
            rows = opc.relationships(staged, owner)
            remap, migrated = {}, {}
            for rid in rids:
                if rid not in source_rows:
                    raise ValueError('源页里找不到关系 '+rid)
                row = dict(source_rows[rid])
                row['Id'] = opc.next_rid(rows)
                if row.get('TargetMode') != 'External':
                    part = opc.target_part(source_owner, row['Target'])
                    newpart = opc.copy_part_graph(source, staged, part, migrated)
                    row['Target'] = posixpath.relpath(newpart, posixpath.dirname(owner))
                rows.append(row)
                remap[rid] = row['Id']
            fragment = re.sub(r'(r:(?:embed|link|id)=")([^"]+)(")',
                lambda m: m[1]+remap.get(m[2],m[2])+m[3], fragment)
            opc.write_relationships(staged, owner, rows)
            self.parts = staged

        self._into_sptree(idx, fragment)
        return off

    # ---------------------------------------------------------------- 图片
    # 说明：这是 v3.0 为"完整设计制作"补的能力。此前本库只能画形状和文字，
    # 做不了真实排版（封面大图、人物照、图集、图表截图全都做不了）。
    # 纯标准库实现：图片二进制直接进 ppt/media，关系写进 slide rels，
    # Content_Types 自动补 Default，全部由 verify() 兜底检查。
    IMG_CT = {
        'png': 'image/png', 'jpg': 'image/jpeg', 'jpeg': 'image/jpeg',
        'gif': 'image/gif', 'bmp': 'image/bmp', 'tif': 'image/tiff',
        'tiff': 'image/tiff', 'webp': 'image/webp', 'emf': 'image/x-emf',
        'wmf': 'image/x-wmf', 'svg': 'image/svg+xml',
    }

    def _ensure_ext(self, ext):
        """确保 [Content_Types].xml 里有该扩展名的 Default，否则 PowerPoint 拒开。"""
        ct = self._read('[Content_Types].xml')
        if re.search(r'<Default\s+Extension="%s"' % re.escape(ext), ct, re.I):
            return
        add = ('<Default Extension="%s" ContentType="%s"/>'
               % (ext, self.IMG_CT.get(ext.lower(), 'application/octet-stream')))
        ct = re.sub(r'(<Types\b[^>]*>)', lambda m: m.group(1) + add, ct, count=1)
        self._write('[Content_Types].xml', ct)

    def _next_media_name(self, ext):
        nums = {int(m.group(1)) for m in
                (re.match(r'ppt/media/image(\d+)\.', n) for n in self.parts) if m}
        i = 1
        while i in nums:
            i += 1
        return 'ppt/media/image%d.%s' % (i, ext)

    def _ensure_slide_rels(self, idx):
        rel = 'ppt/slides/_rels/slide%d.xml.rels' % idx
        if rel in self.parts:
            return rel
        for n in self.parts:            # 复制一份已有骨架，保住 slideLayout 关系
            if re.match(r'ppt/slides/_rels/slide\d+\.xml\.rels$', n):
                self._write(rel, self._read(n))
                return rel
        self._write(rel, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                         '<Relationships xmlns="http://schemas.openxmlformats.org/'
                         'package/2006/relationships"/>')
        return rel

    def _next_rid(self, rels_xml):
        nums = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels_xml)]
        return 'rId%d' % ((max(nums) + 1) if nums else 1)

    def add_picture(self, idx, path, x, y, cx=None, cy=None, name=None,
                    preset='rect', radius=None, crop=None, keep_ratio=True):
        """插入一张图片（v3.0 新增）。

        path   : 图片文件路径（png/jpg/gif/bmp/tif/tiff/webp/svg/emf/wmf）
        x, y   : 左上角（**EMU**，用 inch(...) 换算）
        cx, cy : 宽高（**EMU**）。只给一边时按原图比例自动补齐另一边。
        preset : 外框形状，'rect' 或 'roundRect'（圆角卡片图）
        radius : preset='roundRect' 时，圆角半径占短边的比例（0–0.5），默认 0.08
        crop   : dict(l=, t=, r=, b=)，单位百分比（0–100），做"裁剪填充"
        keep_ratio : 给了 cx 和 cy 但比例与原图不符时，是否自动按原图比例修正 cy

        ⚠️ 想"保持构图不变形"：要么让 cx:cy 等于原图比例，要么用 crop 裁。
        直接把 4:3 的图塞进 16:9 的框会被拉变形——visual_audit.py 会报出来。
        """
        if not os.path.exists(path):
            raise FileNotFoundError('图片不存在: %s' % path)
        ext = os.path.splitext(path)[1].lstrip('.').lower() or 'png'
        iw, ih = image_px(path)
        if iw and ih:
            ar = iw / float(ih)
            if cx is None and cy is None:
                cx, cy = 4.0 * EMU_PER_IN, 4.0 * EMU_PER_IN / ar
            elif cx is None:
                cx = cy * ar
            elif cy is None:
                cy = cx / ar
            elif keep_ratio and not crop:
                if abs((cx / float(cy)) - ar) / ar > 0.03:
                    cy = cx / ar
        cx = int(cx if cx else 4 * EMU_PER_IN)
        cy = int(cy if cy else 3 * EMU_PER_IN)

        media = self._next_media_name(ext)
        with open(path, 'rb') as _fh:
            self.parts[media] = _fh.read()
        self._ensure_ext(ext)

        rel_path = self._ensure_slide_rels(idx)
        rels = self._read(rel_path)
        rid = self._next_rid(rels)
        rel = ('<Relationship Id="%s" Type="http://schemas.openxmlformats.org/'
               'officeDocument/2006/relationships/image" Target="../media/%s"/>'
               % (rid, os.path.basename(media)))
        self._write(rel_path, rels.replace('</Relationships>', rel + '</Relationships>'))

        sid = self._next_sp_id(idx)
        nm = name or os.path.splitext(os.path.basename(path))[0]

        src = ''
        if crop:
            def k(v):
                return int(round(float(v) * 1000))
            src = ('<a:srcRect l="%d" t="%d" r="%d" b="%d"/>'
                   % (k(crop.get('l', 0)), k(crop.get('t', 0)),
                      k(crop.get('r', 0)), k(crop.get('b', 0))))

        if preset == 'roundRect':
            adj = int(round((radius if radius is not None else 0.08) * 100000))
            geom = ('<a:prstGeom prst="roundRect"><a:avLst>'
                    '<a:gd name="adj" fmla="val %d"/></a:avLst></a:prstGeom>' % adj)
        else:
            geom = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'

        pic = ('<p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s"/>'
               '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/>'
               '</p:nvPicPr><p:blipFill><a:blip r:embed="%s"/>%s'
               '<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
               '<p:spPr>%s%s</p:spPr></p:pic>'
               % (sid, _xml_escape(nm), rid, src,
                  self._xfrm(x, y, cx, cy), geom))
        self._into_sptree(idx, pic)
        return sid

    def add_rect_picture(self, idx, path, x, y, w, h, **kw):
        """按"裁剪填充"插入图片：外框 100% 占满、不变形、超出部分裁掉。

        这是排版里最常用的图片处理方式（封面大图、证件照、卡片配图）。
        参数单位与 add_picture 一致（EMU）。
        """
        iw, ih = image_px(path)
        if not (iw and ih):
            return self.add_picture(idx, path, x, y, w, h, **kw)
        box_ar, src_ar = w / float(h), iw / float(ih)
        crop = {'l': 0, 't': 0, 'r': 0, 'b': 0}
        if box_ar > src_ar:              # 框更宽 → 裁上下
            cut = (1 - src_ar / box_ar) / 2 * 100
            crop['t'] = crop['b'] = cut
        else:                            # 框更高 → 裁左右
            cut = (1 - box_ar / src_ar) / 2 * 100
            crop['l'] = crop['r'] = cut
        kw.pop('crop', None)
        return self.add_picture(idx, path, x, y, cx=w, cy=h, crop=crop,
                                keep_ratio=False, **kw)

    # ------------------------------------------------------ 就地换图（REWORK）
    _IMG_EXT = {'png': b'\x89PNG\r\n\x1a\n', 'gif': b'GIF', 'bmp': b'BM'}

    @staticmethod
    def _media_target(rels_xml, rid):
        m = re.search(r'Id="%s"[^>]*Target="([^"]+)"' % re.escape(rid), rels_xml)
        if not m:
            return None
        tgt = m.group(1).replace('\\', '/').split('/')[-1]
        return 'ppt/media/%s' % tgt

    def replace_media(self, idx, shape_name, data, nth=0, keep_size=False, scope='shape'):
        """就地换掉一张图片的媒体字节，**形状本身一动不动**（REWORK 关键能力）。

        为什么不能"删掉旧图 + 插一张新图"：morph 靠**对象身份**配对。形状 id 变了，
        平滑切换就配不上——播放时表现为图片"闪现"而不是"随版式平滑变形"。
        本方法保留 pic 元素的 id / name / 位置 / 尺寸；共享媒体默认先隔离引用。
        全部保留，所以 morph、动画、触发器一律不受影响。

        参数
            idx        : 页码（1 基）
            shape_name : 图片形状名，用 self.shapes(idx) 查
            data       : 新的图片字节（bytes）
            nth        : 同名形状取第几个（0 基）
            keep_size  : True 时若新旧图片长宽比差超过 3% 直接报错（默认只告警）

        返回 dict(ok, media_part, ext, old_px, new_px, warn, shared)
            shared 是原媒体引用页数；默认 scope=shape 隔离指定图片。
            scope=all_references 才全局替换；affected_pages 给出实际影响页。

        格式必须与原件一致（PNG 换 PNG、JPEG 换 JPEG）。对不上直接抛错——
        PowerPoint 遇到"后缀是 png、内容是 jpeg"会解码失败，这不是可以靠猜的地方。
        """
        if scope not in ('shape', 'all_references'):
            raise ValueError('scope must be shape or all_references')
        x = self.slide(idx)
        target_rid = None
        seen = 0
        for m in self._SP_RE.finditer(x):
            kind, blk = m.group(1), m.group(3)
            if kind != 'pic' or self._name_of(blk) != shape_name:
                continue
            if seen != nth:
                seen += 1
                continue
            r = re.search(r'<a:blip[^>]*r:embed="([^"]+)"', blk)
            target_rid = r.group(1) if r else None
            break
        if not target_rid:
            raise KeyError('第%d页没找到图片形状: %s（第 %d 个）' % (idx, shape_name, nth))

        rel_path = 'ppt/slides/_rels/slide%d.xml.rels' % idx
        if rel_path not in self.parts:
            raise KeyError('第%d页缺少 rels，无法定位媒体' % idx)
        rows = opc.relationships(self.parts, self.slide_path(idx))
        rel = next((r for r in rows if r['Id'] == target_rid), None)
        part = opc.target_part(self.slide_path(idx), rel['Target']) if rel and rel.get('TargetMode') != 'External' else None
        if not part:
            raise KeyError('%s 里没有 %s 对应的关系项' % (rel_path, target_rid))
        if part not in self.parts:
            raise KeyError('媒体部件缺失: %s' % part)

        ext = part.rsplit('.', 1)[-1].lower()
        ext = 'jpg' if ext == 'jpeg' else ext
        if ext not in ('png', 'jpg', 'gif', 'bmp'):
            raise ValueError('不支持的媒体类型 .%s：只能就地换位图'
                             '（png/jpg/gif/bmp）。音频、视频、wdp 请用 '
                             'set_video / set_audio 或重新插入。' % ext)

        ok_magic = (data[:2] == b'\xff\xd8' if ext == 'jpg'
                    else data.startswith(self._IMG_EXT[ext]))
        if not ok_magic:
            raise ValueError('格式不符：目标部件是 .%s，但传入的数据不是该格式。'
                             '请先转码再换，不要混用后缀与内容。' % ext)

        old = self.parts[part]
        old_px, new_px = (image_px_bytes(old), image_px_bytes(data))
        warn = ''
        if old_px[0] and new_px[0]:
            ar_o, ar_n = old_px[0] / float(old_px[1]), new_px[0] / float(new_px[1])
            if abs(ar_o - ar_n) / ar_o > 0.03:
                msg = ('第%d页 %s 换图后长宽比从 %.3f 变成 %.3f（差 >3%%），'
                       'morph 过程中会被拉伸' % (idx, shape_name, ar_o, ar_n))
                if keep_size:
                    raise ValueError(msg)
                warn = msg
        if new_px[0] and not old_px[0]:
            warn = '原件尺寸读不出，无法判断是否变形'

        # Track affected display pages using the actual relationship graph.
        references = []
        for page in self.page_map():
            for row in opc.relationships(self.parts, page['part']):
                if row.get('TargetMode') != 'External' and opc.target_part(page['part'], row['Target']) == part:
                    references.append(dict(page=page['page'], part=page['part'], rid=row['Id']))
        shared = len({r['part'] for r in references})
        local_uses = len(re.findall(r'r:(?:embed|link)="%s"' % re.escape(target_rid), x))
        other_refs = any(r['part'] != self.slide_path(idx) or r['rid'] != target_rid for r in references)
        original_part = part
        if scope == 'shape' and (other_refs or local_uses > 1):
            part = self._next_media_name(ext)
            if local_uses > 1:
                newrid = opc.next_rid(rows)
                rows.append(dict(Id=newrid, Type=rel['Type'], Target=posixpath.relpath(part, 'ppt/slides')))
                def rebind(blk):
                    return blk.replace('r:embed="%s"' % target_rid, 'r:embed="%s"' % newrid, 1)
                self._rewrite_shape(idx, shape_name, rebind, nth)
            else:
                rel['Target'] = posixpath.relpath(part, 'ppt/slides')
            opc.write_relationships(self.parts, self.slide_path(idx), rows)
            self._ensure_ext(ext)
        self.parts[part] = data
        affected = sorted({r['page'] for r in references} if scope == 'all_references'
                          else {p['page'] for p in self.page_map() if p['part_index'] == idx})
        if scope == 'all_references' and shared > 1:
            warn = (warn+'; ' if warn else '') + '全局换图影响页面: '+str(affected)
        return dict(ok=True, media_part=part, original_media_part=original_part, ext=ext,
                    old_px=old_px, new_px=new_px, warn=warn, shared=shared,
                    scope=scope, affected_pages=affected, isolated=part != original_part)

    def set_text(self, idx, name, text, size=None, color=None, bold=None,
                 align=None, nth=0):
        """改已有形状的文字。保留原有字号/颜色，除非显式覆盖。"""

        def fn(blk):
            if '<p:txBody>' not in blk:
                return blk
            head = blk[:blk.index('<p:txBody>')]
            body = blk[blk.index('<p:txBody>'):]
            # 取第一段第一个 rPr 当模板
            m = re.search(r'<a:rPr\b[^>]*>.*?</a:rPr>|<a:rPr\b[^>]*/>', body, re.S)
            rpr = m.group(0) if m else '<a:rPr lang="zh-CN" dirty="0"/>'
            if size is not None:
                rpr = (re.sub(r'\bsz="\d+"', 'sz="%d"' % int(size * 100), rpr)
                       if re.search(r'\bsz="\d+"', rpr)
                       else rpr.replace('<a:rPr', '<a:rPr sz="%d"' % int(size * 100), 1))
            if bold is not None:
                rpr = (re.sub(r'\bb="\d"', 'b="%d"' % (1 if bold else 0), rpr)
                       if re.search(r'\bb="\d"', rpr)
                       else rpr.replace('<a:rPr', '<a:rPr b="%d"' % (1 if bold else 0), 1))
            if color is not None:
                c = self._rgb(color)
                if '<a:solidFill>' in rpr:
                    rpr = re.sub(r'(<a:rPr\b[^>]*>)(.*?)(</a:rPr>)',
                                 lambda mm: mm.group(1)
                                 + re.sub(r'<a:solidFill>.*?</a:solidFill>',
                                          '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % c,
                                          mm.group(2), flags=re.S)
                                 + mm.group(3), rpr, flags=re.S)
                else:
                    rpr = rpr.replace('</a:rPr>',
                                      '<a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:rPr>' % c)
            ppr = re.search(r'<a:pPr\b([^>]*?)\s*/?>', body)
            attrs = (ppr.group(1).strip() if ppr else '')
            if align is not None:
                if 'algn=' in attrs:
                    attrs = re.sub(r'\balgn="[^"]*"', 'algn="%s"' % align, attrs)
                else:
                    attrs = (attrs + ' algn="%s"' % align).strip()
            # 必须自闭合：<a:pPr ...> 不闭合会把后面的 <a:r> 吞进属性区，
            # 生成的 XML 直接不良构（PowerPoint 拒绝打开整个文件）。
            ppr_new = ('<a:pPr %s/>' % attrs) if attrs else '<a:pPr/>'
            paras = ''.join(
                '<a:p>%s<a:r>%s<a:t>%s</a:t></a:r></a:p>' % (ppr_new, rpr, _xml_escape(ln))
                for ln in str(text).split('\n'))
            # <a:bodyPr> 和 <a:lstStyle> 是 <p:txBody> 的必需前置子元素，
            # 重写段落时必须原样搬回来，否则 PowerPoint 直接拒绝打开文件。
            bp = re.search(r'<a:bodyPr\b[^>]*/>|<a:bodyPr\b[^>]*>.*?</a:bodyPr>', body, re.S)
            ls = re.search(r'<a:lstStyle\b[^>]*/>|<a:lstStyle\b[^>]*>.*?</a:lstStyle>', body, re.S)
            return (head + '<p:txBody>' + (bp.group(0) if bp else '<a:bodyPr/>')
                    + (ls.group(0) if ls else '<a:lstStyle/>') + paras + '</p:txBody>')
        self._rewrite_shape(idx, name, fn, nth)


    # ---------------------------------------------------------- 高级构图配方
    def pseudo_rotation(self, idx, shape_name, total_deg=360, steps=4, dur_ms=2000):
        """伪旋转：复制 n 份，每份只改旋转角，全部设为 morph。

        成品效果是圆环/轮盘连续平滑转动，但**不写任何动画时间轴**。
        要求形状远大于画布，否则转动时会露出边缘。
        返回新生成的页索引列表。
        """
        step = total_deg / float(steps)
        base = self._shape_rot(idx, shape_name)
        pages = [idx]
        cur = idx
        for i in range(1, steps):
            cur = self.duplicate_slide(cur, after=True)
            pages.append(cur)
        for i, p in enumerate(pages):
            self.set_rotation(p, shape_name, base + step * i)
            if i > 0:
                self.set_morph(p, dur_ms)
        return pages

    def _shape_rot(self, idx, name):
        for s in self.shapes(idx):
            if s['name'] == name:
                return s['rot']
        raise KeyError('形状未找到: %s' % name)

    def fly_in(self, idx, shape_name, direction='left', distance=None, dur_ms=2000,
               fade_out_prev=False):
        """飞行构图：把形状在"上一页"停到画布外，morph 会让它滑入。

        direction: left / right / top / bottom
        原理与实测依据见 references/02。
        """
        order = self.order()
        pos = order.index(idx)
        if pos == 0:
            raise ValueError('第%d页是首页，没有"上一页"可停放' % idx)
        prev = order[pos - 1]
        s = None
        for sh in self.shapes(idx):
            if sh['name'] == shape_name:
                s = sh
                break
        if s is None:
            raise KeyError('形状未找到: %s' % shape_name)
        d = distance or max(self.cw, self.ch)
        nx, ny = s['x'], s['y']
        if direction == 'left':
            nx = -s['cx'] - 200000
        elif direction == 'right':
            nx = self.cw + 200000
        elif direction == 'top':
            ny = -s['cy'] - 200000
        elif direction == 'bottom':
            ny = self.ch + 200000
        self.set_position(prev, shape_name, x=nx, y=ny)
        self.set_morph(idx, dur_ms)
        return prev

    # ---------------------------------------------------------------- 动画
    def _next_cTn_id(self, idx):
        x = self.slide(idx)
        ids = [int(v) for v in re.findall(r'<p:cTn id="(\d+)"', x)]
        return (max(ids) + 1) if ids else 1

    def set_timing(self, idx, effects, replace=True):
        """写入动画时序。

        effects: 列表，每项:
            dict(shape='形状名',  kind='entrance'|'emphasis'|'exit',
                 effect='fade',  start='onClick'|'with'|'after',
                 dur=500, delay=0, repeat=None, trigger='触发形状名'|None,
                 direction='left'  # wipe 用)

        start 对应 nodeType：onClick→clickEffect / with→withEffect / after→afterEffect
        给了 trigger 时，该项改为"点击某形状才触发"。

        注：主序列第 1 组额外带 onBegin(tn=2) 条件 → 该组随页面进入**自动播放**，
        不等点击（与 PowerPoint 语料一致）；从第 2 组起才等点击/推进。若要整页
        严格"每步都等点击"，请拆成多页或改为触发器（trigger=）。
        """
        x = self.slide(idx)
        name2id = {s['name']: s['id'] for s in self.shapes(idx) if s['id']}

        def sid_of(nm):
            if nm not in name2id:
                raise KeyError('形状未找到: %s (第%d页)' % (nm, idx))
            return name2id[nm]

        # 合并策略：replace=False 时先把本页已有动效读回来，避免生成第二个 <p:timing>
        merged = [] if replace else self.parse_timing(idx)
        merged.extend(effects)
        effects = merged
        if not effects:
            # 没有动效就彻底移除 timing 块，避免残留指向已删形状的孤儿动效
            self.put_slide(idx, re.sub(r'<p:timing>.*?</p:timing>', '',
                                       self.slide(idx), flags=re.S))
            return

        # 起始 id 避开已有 cTn id，root 固定占 1、2，所以首个子节点从 3 起
        existing = re.search(r'<p:timing>.*?</p:timing>', x, re.S)
        ex_ids = ([int(v) for v in re.findall(r'<p:cTn id="(\d+)"', existing.group(0))]
                  if existing else [])
        cid = max(ex_ids) if ex_ids else 2

        def nid():
            nonlocal cid
            cid += 1
            return cid

        # 分组：触发器驱动的效果各自成组；主序列中**每个 onClick 起一个新的点击步**。
        # 语料实测（SS19：8 个 clickEffect = 8 个顶层 par，各自 delay="indefinite"；
        # 全库 470 页主序列统计）证明：一个顶层 <p:par> 组 = 一个"点一下走一步"。
        # v2 的实现把多个 onClick 塞进同一组，结果是"点一次全部一起出现"，
        # 与 start='onClick' 的语义不符——这是 v3.0 修掉的核心缺陷。
        groups = []          # (key, [eff,...])
        last_key = None
        step = 0
        for e in effects:
            start = e.get('start', 'onClick')
            t = e.get('trigger')
            if t:
                key = ('trig', sid_of(t))
                last_key = key
            elif start == 'onClick' or last_key is None:
                step += 1
                key = ('step', step)
                last_key = key
            else:
                # with / after 紧跟上一步（或上一条触发器），
                # 否则"点按钮 → 板飞出 → 文字跟上"会退化成"文字等页面点击"
                key = last_key
            if groups and groups[-1][0] == key:
                groups[-1][1].append(e)
            else:
                groups.append((key, [e]))

        def inner_nodes(e):
            """单个效果内部：p:set 可见 + 具体动画"""
            sid = sid_of(e['shape'])
            kind = e.get('kind', 'entrance')
            eff = e.get('effect', 'fade')
            dur = int(e.get('dur', 500))
            nodes = []
            if kind == 'entrance':
                nodes.append(
                    '<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold">'
                    '<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl>'
                    '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
                    '</p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>' % (nid(), sid))
                if eff == 'appear':
                    pass
                elif eff == 'wipe':
                    flt = _WIPE_DIR.get(e.get('direction', 'left'), 'wipe(up)')
                    nodes.append(
                        '<p:animEffect transition="in" filter="%s"><p:cBhvr>'
                        '<p:cTn id="%d" dur="%d"/><p:tgtEl><p:spTgt spid="%d"/></p:tgtEl>'
                        '</p:cBhvr></p:animEffect>' % (flt, nid(), dur, sid))
                else:
                    flt = EFFECT_FILTER.get(eff, 'fade')
                    nodes.append(
                        '<p:animEffect transition="in" filter="%s"><p:cBhvr>'
                        '<p:cTn id="%d" dur="%d"/><p:tgtEl><p:spTgt spid="%d"/></p:tgtEl>'
                        '</p:cBhvr></p:animEffect>' % (flt, nid(), dur, sid))
            elif kind == 'exit':
                nodes.append(
                    '<p:animEffect transition="out" filter="%s"><p:cBhvr>'
                    '<p:cTn id="%d" dur="%d"/><p:tgtEl><p:spTgt spid="%d"/></p:tgtEl>'
                    '</p:cBhvr></p:animEffect>' % (EFFECT_FILTER.get(eff, 'fade'), nid(), dur, sid))
                nodes.append(
                    '<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold">'
                    '<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                    '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl>'
                    '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
                    '</p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set>' % (nid(), sid))
            else:  # emphasis
                rep = ' repeatCount="indefinite"' if e.get('repeat') else ''
                if eff == 'spin':
                    nodes.append(
                        '<p:animRot by="%d"><p:cBhvr><p:cTn id="%d" dur="%d"%s fill="hold"/>'
                        '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl>'
                        '<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst>'
                        '</p:cBhvr></p:animRot>' % (21600000, nid(), dur, rep, sid))
                elif eff == 'growShrink':
                    nodes.append(
                        '<p:animScale><p:cBhvr><p:cTn id="%d" dur="%d"%s fill="hold"/>'
                        '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl></p:cBhvr>'
                        '<p:by x="115000" y="115000"/></p:animScale>' % (nid(), dur, rep, sid))
                else:   # pulse 默认
                    nodes.append(
                        '<p:animScale><p:cBhvr><p:cTn id="%d" dur="%d"%s autoRev="1" fill="hold"/>'
                        '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl></p:cBhvr>'
                        '<p:by x="105000" y="105000"/></p:animScale>' % (nid(), dur, rep, sid))
            return ''.join(nodes)

        # presetClass 必须是 OOXML 短码 entr/emph/exit，不是 entrance/emphasis/exit
        # —— 写全称时 PowerPoint 认不出类别，动画会掉。语料实测为短码。
        preset_of = {'entrance': ('entr', ENTRANCE), 'emphasis': ('emph', EMPHASIS),
                     'exit': ('exit', EXIT)}
        node_type = {'onClick': 'clickEffect', 'with': 'withEffect', 'after': 'afterEffect'}

        def effect_node(e, default_nt):
            pclass = e.get('kind', 'entrance')
            pcls_code, table = preset_of.get(pclass, ('entr', ENTRANCE))
            eff = e.get('effect', 'fade')
            pre = table.get(eff, 1)
            delay = int(e.get('delay', 0))
            nt = default_nt
            if e.get('start') in ('with', 'after'):
                nt = node_type[e['start']]
            return (
                '<p:par><p:cTn id="%d" presetID="%d" presetClass="%s" presetSubtype="0" '
                'fill="hold" grpId="0" nodeType="%s">'
                '<p:stCondLst><p:cond delay="%d"/></p:stCondLst>'
                '<p:childTnLst>%s</p:childTnLst></p:cTn></p:par>'
                % (nid(), pre, pcls_code, nt, delay, inner_nodes(e)))

        def group_nodes(effs):
            """组内效果节点。首个用 clickEffect，其后按 start 决定。"""
            return ''.join(effect_node(e, 'clickEffect' if i == 0 else 'afterEffect')
                           for i, e in enumerate(effs))

        main_groups = [effs for key, effs in groups if key[0] == 'step']
        trig_groups = [(key[1], effs) for key, effs in groups if key[0] == 'trig']

        # ---- 主序列：每个组 = 外层 par → 包裹 par → 若干效果 par（同级兄弟）
        main_pars = []
        for gi, effs in enumerate(main_groups):
            pid, wid = nid(), nid()
            # 实测（全库 470 页主序列统计）：只有第 1 组带 onBegin(tn=2)，
            # 其余组仅 indefinite；后续组的"翻页推进"由 <p:seq nextAc="seek"> 负责。
            # 组数=1 时带 onBegin 的写法在语料里占绝对多数（386 页），保持一致。
            cond = ('<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0">'
                    '<p:tn val="2"/></p:cond>') if gi == 0 else '<p:cond delay="indefinite"/>'
            main_pars.append(
                '<p:par><p:cTn id="%d" fill="hold"><p:stCondLst>%s</p:stCondLst>'
                '<p:childTnLst><p:par><p:cTn id="%d" fill="hold">'
                '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                '<p:childTnLst>%s</p:childTnLst></p:cTn></p:par>'
                '</p:childTnLst></p:cTn></p:par>' % (pid, cond, wid, group_nodes(effs)))

        seqs = []
        if main_pars:
            seqs.append(
                '<p:seq concurrent="1" nextAc="seek">'
                '<p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
                '<p:childTnLst>%s</p:childTnLst></p:cTn>'
                '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl>'
                '</p:cond></p:prevCondLst>'
                '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl>'
                '</p:cond></p:nextCondLst></p:seq>' % ''.join(main_pars))

        # ---- 触发器：每个 trigger 一个独立的 interactiveSeq，与 mainSeq 平级。
        # 实测结构（语料 SS31/海浪结尾 等 12 份文件）：
        #   <p:seq><p:cTn nodeType="interactiveSeq">
        #     <p:stCondLst><p:cond evt="onClick"><p:tgtEl><p:spTgt spid=T/></p:tgtEl></p:cond></p:stCondLst>
        #     <p:endSync .../><p:childTnLst> 包裹par → 效果par ×N </p:childTnLst>
        for tsid, effs in trig_groups:
            seqid, pid, wid = nid(), nid(), nid()
            seqs.append(
                '<p:seq concurrent="1" nextAc="seek">'
                '<p:cTn id="%d" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" '
                'nodeType="interactiveSeq"><p:stCondLst>'
                '<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="%d"/></p:tgtEl></p:cond>'
                '</p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>'
                '<p:childTnLst><p:par><p:cTn id="%d" fill="hold">'
                '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                '<p:childTnLst><p:par><p:cTn id="%d" fill="hold">'
                '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                '<p:childTnLst>%s</p:childTnLst></p:cTn></p:par>'
                '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq>'
                % (seqid, tsid, pid, wid, group_nodes(effs)))

        timing = (
            '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" '
            'nodeType="tmRoot"><p:childTnLst>%s</p:childTnLst></p:cTn></p:par>'
            '</p:tnLst></p:timing>' % (''.join(seqs) or
                                       '<p:seq concurrent="1" nextAc="seek">'
                                       '<p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
                                       '<p:childTnLst/></p:cTn></p:seq>'))
        # 无论 replace 与否都先删掉旧块：merging 已把旧动效读进 effects 重建，
        # 保留旧块会得到两个 <p:timing>（PowerPoint 会忽略其一甚至报错）。
        x = re.sub(r'<p:timing>.*?</p:timing>', '', x, flags=re.S)
        x = x.replace('</p:sld>', timing + '</p:sld>')
        self.put_slide(idx, x)

    # ------------------------------------------------------- 动效回读（合并用）
    # 效果 par 的形状：<p:par><p:cTn ... presetID=.. presetClass=.. nodeType=..>
    #                  <p:stCondLst>..</p:stCondLst><p:childTnLst>..</p:childTnLst>
    _EFF_RE = re.compile(
        r'<p:par><p:cTn id="\d+" presetID="(\d+)" presetClass="(\w+)" presetSubtype="\d+"'
        r'[^>]*nodeType="(\w+)"><p:stCondLst>(.*?)</p:stCondLst>'
        r'<p:childTnLst>(.*?)</p:childTnLst></p:cTn></p:par>', re.S)

    @staticmethod
    def _split_top(xml, tag):
        """返回 xml 中"顶层"的 <tag ...>...</tag>，产出 (属性串, 内层文本)。

        用配平计数，跳过嵌套的同名标签。这是正确解析 <p:par>/<p:seq>/
        <p:cTn> 这种层层嵌套结构的关键——非贪婪正则会在第一个
        </p:childTnLst> 就截断，把子树切坏。
        """
        out = []
        open_re = re.compile(r'<%s(?P<a>\s[^>]*)?>' % re.escape(tag))
        close = '</%s>' % tag
        i = 0
        while True:
            m = open_re.search(xml, i)
            if not m:
                return out
            if m.group(0).endswith('/>'):
                out.append((m.group('a') or '', ''))
                i = m.end()
                continue
            depth, j = 1, m.end()
            while depth > 0:
                no = open_re.search(xml, j)
                nc = xml.find(close, j)
                if nc < 0:
                    return out
                if no and no.start() < nc:
                    if not no.group(0).endswith('/>'):
                        depth += 1
                    j = no.end()
                else:
                    depth -= 1
                    j = nc + len(close)
            out.append((m.group('a') or '', xml[m.end(): j - len(close)]))
            i = j

    def parse_timing(self, idx):
        """把本页已有动效读回成 effect dict 列表，供 set_timing(replace=False) 合并。

        覆盖 mainSeq（点击推进）与 interactiveSeq（点击形状触发）两种结构。
        只保证能解析本库写出的格式；PowerPoint 原生复杂动效（组合、路径、
        图表动画）不在保证范围内——那些用 pptx_forensics.py 做诊断。
        """
        x = self.slide(idx)
        mt = re.search(r'<p:timing>(.*)</p:timing>', x, re.S)
        if not mt:
            return []
        t = mt.group(1)
        id2name = {s['id']: s['name'] for s in self.shapes(idx) if s['id']}
        cls2kind = {'entr': 'entrance', 'emph': 'emphasis', 'exit': 'exit',
                    'entrance': 'entrance', 'emphasis': 'emphasis'}   # 兼容全称写法
        rev = {'entrance': {v: k for k, v in ENTRANCE.items()},
               'emphasis': {v: k for k, v in EMPHASIS.items()},
               'exit': {v: k for k, v in EXIT.items()}}
        out = []
        for _sattrs, sinner in self._split_top(t, 'p:seq'):
            ctns = self._split_top(sinner, 'p:cTn')
            if not ctns:
                continue
            cattrs, cinner = ctns[0]
            ntm = re.search(r'nodeType="(\w+)"', cattrs)
            seq_kind = ntm.group(1) if ntm else None
            trig_sid = None
            if seq_kind == 'interactiveSeq':
                tm = re.search(r'evt="onClick"[^>]*>\s*<p:tgtEl>\s*<p:spTgt spid="(\d+)"', cinner)
                trig_sid = int(tm.group(1)) if tm else None
            for _gattrs, ginner in self._split_top(cinner, 'p:par'):
                for em in self._EFF_RE.finditer(ginner):
                    preset, pclass, ntype, _c, child = em.groups()
                    sid_m = re.search(r'<p:spTgt spid="(\d+)"', child)
                    if not sid_m:
                        continue
                    shape = id2name.get(int(sid_m.group(1)))
                    if shape is None:
                        continue
                    kind = cls2kind.get(pclass, 'entrance')
                    durs = [int(v) for v in re.findall(r'\bdur="(\d+)"', child)
                            if int(v) != 1]
                    dm = re.search(r'<p:cond delay="(\d+)"', _c)
                    out.append(dict(
                        shape=shape, kind=kind,
                        effect=rev[kind].get(int(preset), 'fade'),
                        start={'clickEffect': 'onClick', 'withEffect': 'with',
                               'afterEffect': 'after'}.get(ntype, 'onClick'),
                        dur=max(durs) if durs else 500,
                        delay=int(dm.group(1)) if dm else 0,
                        trigger=id2name.get(trig_sid) if trig_sid else None,
                        repeat=('repeatCount="indefinite"' in child)))
        return out

    def add_trigger(self, idx, trigger_shape, target_shape, effect='fade',
                    kind='entrance', dur=500):
        """点击 trigger_shape → target_shape 播放动画（Append，不覆盖已有序列）"""
        self.set_timing(idx, [dict(shape=target_shape, kind=kind, effect=effect,
                                   start='onClick', trigger=trigger_shape, dur=dur)],
                        replace=False)

    def resync_timing(self, idx):
        """清掉指向已删形状的孤儿动效。

        delete_shape 之后一定要调用，否则 PowerPoint 会尝试给不存在的
        对象播动画。等价于"把本页动效全部读回、丢掉无效项、再写一遍"。
        """
        self.set_timing(idx, [], replace=False)
        return self.parse_timing(idx)

    # ---------------------------------------------------------------- 媒体
    def set_video(self, idx, name, autoplay=True, loop=False, hide=False):
        """设置视频播放方式。autoplay=True → 进入页面即播。"""
        delay = '0' if autoplay else 'indefinite'
        rep = ' repeatCount="indefinite"' if loop else ''

        def fn(blk):
            # cMediaNode 常带属性（vol= 等），cTn 也要连属性一起保留，
            # 否则会写出两个 <p:cTn> 或者丢掉音量设置。
            m = re.search(r'<p:video>\s*<p:cMediaNode[^>]*>\s*<p:cTn([^>]*)>', blk)
            if m:
                head = blk[m.start():m.start(1)]      # 含 <p:video>…<p:cTn（不含属性）
                blk = (blk[:m.start()] + head + m.group(1) + rep + '>'
                       + blk[m.end():])
                blk = re.sub(r'(<p:video>[^<]*<p:cMediaNode[^>]*>\s*<p:cTn[^>]*>\s*'
                             r'<p:stCondLst>)<p:cond[^>]*/>',
                             r'\1<p:cond delay="%s"/>' % delay, blk)
            return blk
        self._rewrite_shape(idx, name, fn)

    def set_audio(self, idx, name, autoplay=False, loop=False, stop_on_slide_change=True):
        """设置音频播放方式。stop_on_slide_change → 换页即停（防串页）。"""
        delay = '0' if autoplay else 'indefinite'
        rep = ' repeatCount="indefinite"' if loop else ''
        end = ('<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/>'
               '</p:tgtEl></p:cond></p:endCondLst>') if stop_on_slide_change else ''

        def fn(blk):
            blk = re.sub(r'(<p:audio>\s*<p:cMediaNode[^>]*>\s*<p:cTn)([^>]*)>',
                         lambda m: m.group(1) + m.group(2) + rep + '>', blk, count=1)
            blk = re.sub(r'(<p:audio>\s*<p:cMediaNode[^>]*>\s*<p:cTn[^>]*>\s*<p:stCondLst>)'
                         r'<p:cond[^>]*/>', r'\1<p:cond delay="%s"/>' % delay, blk)
            if end and '<p:endCondLst>' not in blk:
                blk = re.sub(r'(</p:stCondLst>)', r'\1' + end, blk, count=1)
            return blk
        self._rewrite_shape(idx, name, fn)

    # ------------------------------------------------------------------ 3D
    def set_3d(self, idx, name, camera='perspectiveFront', lon=0, lat=0, rev=0,
               rig='threePt', light_dir='t', extrusion=0, material='matte',
               bevel=63500, nth=0):
        """给形状加 3D 透视与形变。lon/lat/rev 单位度。

        <p:spPr> 的子元素顺序是 xfrm → prstGeom → 填充 → 线条 →
        scene3d → sp3d。scene3d/sp3d 必须放在**整个 spPr 的末尾**；
        插在 prstGeom 之后会让填充/线条排到它们后面，PowerPoint 会
        丢掉填充（柱子渲染成空心轮廓）。
        """

        def fn(blk):
            blk = re.sub(r'<a:scene3d>.*?</a:scene3d>', '', blk, flags=re.S)
            blk = re.sub(r'<a:sp3d>.*?</a:sp3d>', '', blk, flags=re.S)
            scene = ('<a:scene3d><a:camera prst="%s" fov="5400000" zoom="100000">'
                     '<a:rot lat="%d" lon="%d" rev="%d"/></a:camera>'
                     '<a:lightRig rig="%s" dir="%s"><a:rot lat="0" lon="0" rev="0"/>'
                     '</a:lightRig></a:scene3d>' % (camera, _deg2rot(lat), _deg2rot(lon),
                                                    _deg2rot(rev), rig, light_dir))
            sp3d = ('<a:sp3d extrusionH="%d" contourW="12700" prstMaterial="%s">'
                    '<a:bevelT w="%d" h="%d" prst="circle"/>'
                    '<a:bevelB w="%d" h="%d" prst="circle"/></a:sp3d>'
                    % (extrusion, material, bevel, bevel, bevel, bevel))
            return re.sub(r'(</p:spPr>)', scene + sp3d + r'\1', blk, count=1)
        self._rewrite_shape(idx, name, fn, nth)

    # --------------------------------------------------------------- custGeom
    def set_custgeom(self, idx, name, pts, close=True, nth=0):
        """把形状几何替换为自定义路径。pts 为 [(x,y),...]，单位用 0..100000 相对坐标。

        用于手绘图形（圆环、波浪、不规则封面形状）。商业模板里几乎所有
        "高级感图形"都是 custGeom，而不是 SmartArt。
        """
        minx = min(p[0] for p in pts)
        miny = min(p[1] for p in pts)
        maxx = max(p[0] for p in pts)
        maxy = max(p[1] for p in pts)
        w = max(maxx - minx, 1)
        h = max(maxy - miny, 1)
        norm = [((p[0] - minx) * 100000 // w, (p[1] - miny) * 100000 // h) for p in pts]
        path = ['<a:moveTo><a:pt x="%d" y="%d"/></a:moveTo>' % norm[0]]
        for p in norm[1:]:
            path.append('<a:lnTo><a:pt x="%d" y="%d"/></a:lnTo>' % p)
        if close:
            path.append('<a:close/>')
        geom = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
                '<a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100000" h="100000">'
                '%s</a:path></a:pathLst></a:custGeom>' % ''.join(path))

        def fn(blk):
            blk = re.sub(r'<a:custGeom>.*?</a:custGeom>', '', blk, flags=re.S)
            if '<a:prstGeom' in blk:
                blk = re.sub(r'<a:prstGeom[^>]*/>|<a:prstGeom[^>]*>.*?</a:prstGeom>', geom, blk, count=1)
            else:
                blk = re.sub(r'(<p:spPr[^>]*>)', r'\1' + geom, blk, count=1)
            return blk
        self._rewrite_shape(idx, name, fn, nth)

    # ---------------------------------------------------------------- 便利
    def set_bg_color(self, idx, rgb):
        """设置纯色背景（六位十六进制，如 '1F3864'；也接受带 '#' 的形式）

        ⚠️ 必须去掉 '#'：`<a:srgbClr val="#FFFFFF"/>` 不合 OOXML 规范，
        PowerPoint 会直接报"文件已损坏"拒绝打开，而静态 verify() 未必拦得住。
        design_tokens.json 里的色值自带 '#'，直接透传会踩这个坑。
        """
        rgb = str(rgb).lstrip('#')
        x = self.slide(idx)
        bg = ('<p:bg><p:bgPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
              '<a:effectLst/></p:bgPr></p:bg>' % rgb)
        x = re.sub(r'<p:bg>.*?</p:bg>', '', x, flags=re.S)
        x = re.sub(r'(<p:cSld[^>]*>)', r'\1' + bg, x, count=1)
        self.put_slide(idx, x)

    def set_notes(self, idx, text, notes_master='ppt/notesMasters/notesMaster1.xml'):
        """写备注（演讲者注释）。自动补全 Content_Types、rels 与反向关系。

        备注是"讲稿"，播放时观众看不到，但演讲者视图能看——复杂汇报必备。
        """
        owner = self.slide_path(idx)
        rows = opc.relationships(self.parts, owner)
        note_rel = next((r for r in rows if r.get('Type','').endswith('/notesSlide')), None)
        npath = (opc.target_part(owner, note_rel['Target']) if note_rel else
                 opc.unique_part(self.parts, 'ppt/notesSlides/notesSlide%d.xml' % idx))
        rels_path = opc.rels_path(npath)
        body = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                '<p:notes xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>'
                '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
                '</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
                '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="备注占位符 1"/><p:cNvSpPr/>'
                '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
                '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" '
                'dirty="0"/><a:t>%s</a:t></a:r></a:p></p:txBody></p:sp>'
                '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
                % (NS_A, NS_R, NS_P, _xml_escape(text)))
        self._write(npath, body)

        ct = self._read('[Content_Types].xml')
        if 'PartName="/%s"' % npath not in ct:
            ov = '<Override PartName="/%s" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>' % npath
            self._write('[Content_Types].xml', ct.replace('</Types>', ov+'</Types>'))
        note_rows = [dict(Id='rId1', Type=NS_R+'/slide', Target=posixpath.relpath(owner,posixpath.dirname(npath)))]
        if notes_master in self.parts:
            note_rows.append(dict(Id='rId2',Type=NS_R+'/notesMaster',Target=posixpath.relpath(notes_master,posixpath.dirname(npath))))
        opc.write_relationships(self.parts,npath,note_rows)
        if note_rel is None:
            rows.append(dict(Id=opc.next_rid(rows),Type=NS_R+'/notesSlide',Target=posixpath.relpath(npath,'ppt/slides')))
            opc.write_relationships(self.parts,owner,rows)
        return npath

    # ------------------------------------------------------------------ 保存
    def save(self, out, compress=True):
        guard = getattr(self, '_write_guard', None)
        if guard:
            guard(out)
        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED if compress else zipfile.ZIP_STORED) as z:
            for n, b in self.parts.items():
                z.writestr(n, b)
        return out

    def verify(self):
        """静态自检：返回发现的问题列表（不依赖 PowerPoint）

        第一项就是 XML 良构性——**这是最要命的一类错误**：任何一个 part
        不良构，PowerPoint 会直接拒绝打开整个文件（报"无法打开文件"），
        而且不告诉你是哪一页。生成式改写最容易在这里翻车。
        """
        issues = []
        # 0. zip 目录条目（名字以 / 结尾，如 'ppt/'、'ppt/slides/_rels/'）不是 OPC part。
        #    PowerPoint 自己导出的文件普遍带目录条目；若把它们也拿去查
        #    Content_Types 覆盖，会对**完全正常的文件**刷出一屏假告警。
        #    校验器一旦开始误报，用户就会开始忽略它——这是最坏的失效方式。
        parts = [n for n in self.parts if not n.endswith('/')]
        # 1. XML 良构性（必须排在最前）
        from xml.dom.minidom import parseString
        for n in parts:
            if not (n.endswith('.xml') or n.endswith('.rels')):
                continue
            try:
                parseString(self.parts[n])
            except Exception as e:
                issues.append('XML 不良构 %s: %s（PowerPoint 会拒绝打开整个文件）'
                              % (n, str(e)[:120]))
        issues.extend(opc.validate_relationships(self.parts))
        # 2. 结构自检
        for i in self.slide_indices():
            x = self.slide(i)
            if x.count('<p:timing>') > 1:
                issues.append('第%d页有多个 <p:timing>（会冲突）' % i)
            if x.count('nodeType="tmRoot"') > 1:
                issues.append('第%d页有多个动画根节点（会冲突）' % i)
            if x.count('nodeType="mainSeq"') > 1:
                issues.append('第%d页有多个 mainSeq（会冲突）' % i)
            if '<p:transition' in x and 'p159:morph' not in x and 'mc:AlternateContent' in x:
                issues.append('第%d页 transition 与 AlternateContent 状态可疑' % i)
            # 空壳 AlternateContent 会挡住后面的 morph，必须报出来
            for ac in re.finditer(r'<mc:AlternateContent\b[^>]*>(.*?)</mc:AlternateContent>',
                                  x, re.S):
                if '<p:transition' not in ac.group(1):
                    issues.append('第%d页有空的 AlternateContent（会遮住切换效果）' % i)
            ids = [int(v) for v in re.findall(r'<p:cTn id="(\d+)"', x)]
            dup = [k for k, v in __import__('collections').Counter(ids).items() if v > 1]
            if dup:
                issues.append('第%d页 cTn id 重复: %s' % (i, sorted(dup)[:8]))
            declared = set(int(v) for v in re.findall(r'<p:spTgt spid="(\d+)"', x))
            actual = set(s['id'] for s in self.shapes(i) if s['id'])
            ghost = declared - actual
            if ghost:
                issues.append('第%d页动画指向不存在的形状 id: %s' % (i, sorted(ghost)[:8]))
            # transition 必须排在 timing 之前（schema 顺序），否则 PowerPoint 静默忽略切换
            ti = x.find('<p:timing')
            tr = x.find('<p:transition')
            tr2 = x.find('<mc:AlternateContent')
            pos_tr = tr if tr >= 0 else tr2
            if pos_tr >= 0 and ti >= 0 and pos_tr > ti:
                issues.append('第%d页切换块排在 <p:timing> 之后'
                              '（PowerPoint 会静默忽略该切换）' % i)
            # spPr 子元素顺序：scene3d/sp3d 必须在填充与线条之后，否则填充会被丢弃
            for sp in re.finditer(r'<p:spPr\b[^>]*>(.*?)</p:spPr>', x, re.S):
                body = sp.group(1)
                i3 = min([body.find(t) for t in ('<a:scene3d', '<a:sp3d')
                          if body.find(t) >= 0] or [-1])
                if i3 < 0:
                    continue
                iln = body.find('<a:ln')
                ifl = max(body.find('<a:solidFill'), body.find('<a:noFill'))
                if (iln >= 0 and iln > i3) or (ifl >= 0 and ifl > i3):
                    issues.append('第%d页 <p:spPr> 中 scene3d/sp3d 排在填充或线条之前'
                                  '（PowerPoint 会丢掉填充）' % i)
                    break
            # 每个 <p:txBody> 必须有 <a:bodyPr>（schema 要求，缺了 PowerPoint 拒开）
            for tb in re.finditer(r'<p:txBody\b[^>]*>(.*?)</p:txBody>', x, re.S):
                if '<a:bodyPr' not in tb.group(1):
                    issues.append('第%d页有缺少 <a:bodyPr> 的 <p:txBody>'
                                  '（PowerPoint 会拒绝打开）' % i)
                    break
            # 形状 id / 名称重复会让 morph 配错对象
            shp = self.shapes(i)
            sids = [s['id'] for s in shp if s['id']]
            dupid = sorted({k for k in sids if sids.count(k) > 1})
            if dupid:
                issues.append('第%d页形状 id 重复: %s（morph 可能配错）' % (i, dupid[:8]))
        # 3. Content_Types 覆盖
        ct = self._read('[Content_Types].xml')
        ov = set(re.findall(r'PartName="([^"]+)"', ct))
        dfs = set(re.findall(r'Extension="([^"]+)"', ct))
        for n in parts:
            if n == '[Content_Types].xml' or n.endswith('.rels'):
                continue
            if ('/' + n) in ov or n.rsplit('.', 1)[-1] in dfs:
                continue
            issues.append('part 未被 [Content_Types].xml 覆盖: %s' % n)
        return issues


# ---------------------------------------------------------------- CLI 快捷用法
def _main():
    import argparse
    ap = argparse.ArgumentParser(description='PPTX 高级动效命令行工具')
    ap.add_argument('src'); ap.add_argument('dst')
    ap.add_argument('--list', action='store_true', help='列出每页形状')
    ap.add_argument('--morph-all', action='store_true', help='全部页设为平滑切换')
    ap.add_argument('--dur', type=int, default=2000)
    a = ap.parse_args()
    d = Pptx(a.src)
    if a.list:
        for i in d.slide_indices():
            print('--- P%d ---' % i)
            for s in d.shapes(i):
                print('   %-24s %-6s x=%-10d y=%-10d %sx%s rot=%.1f%s'
                      % (s['name'][:24], s['kind'], s['x'], s['y'], s['cx'], s['cy'], s['rot'],
                         '  [画布外]' if s['off_canvas'] else ''))
    if a.morph_all:
        for i in d.slide_indices()[1:]:
            d.set_morph(i, a.dur)
    if not (a.list or a.morph_all):
        print(__doc__)
    d.save(a.dst)
    print('已保存:', a.dst)
    issues = Pptx(a.dst).verify()
    print('自检:', '通过' if not issues else issues)


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    _main()

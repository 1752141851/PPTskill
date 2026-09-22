# -*- coding: utf-8 -*-
"""纯标准库 PPTX 复杂度分析器"""
import zipfile, re, sys, os, collections

ANIM_TAGS = ['p:par', 'p:seq', 'p:cTn', 'p:animEffect', 'p:animMotion', 'p:animRot',
             'p:animScale', 'p:anim', 'p:set', 'p:animClr', 'p:animMotion']

def analyze(path):
    r = {}
    try:
        z = zipfile.ZipFile(path)
    except Exception as e:
        return {'error': str(e)}
    names = z.namelist()
    r['size_mb'] = round(os.path.getsize(path) / 1048576, 2)
    r['entries'] = len(names)

    slides = [n for n in names if re.match(r'ppt/slides/slide\d+\.xml$', n)]
    layouts = [n for n in names if re.match(r'ppt/slideLayouts/slideLayout\d+\.xml$', n)]
    masters = [n for n in names if re.match(r'ppt/slideMasters/slideMaster\d+\.xml$', n)]
    media = [n for n in names
             if n.startswith('ppt/media/') and not n.endswith('/')]
    notes = [n for n in names if n.startswith('ppt/notesSlides/')]
    r['slides'] = len(slides)
    r['layouts'] = len(layouts)
    r['masters'] = len(masters)
    r['media'] = len(media)
    r['notes'] = len(notes)

    # media type breakdown
    mt = collections.Counter()
    for m in media:
        ext = m.rsplit('.', 1)[-1].lower()
        mt[ext] += 1
    r['media_types'] = dict(mt)

    # transition / morph
    trans = collections.Counter()
    morph = 0
    anim_counts = []
    shape_counts = []
    total_anim_nodes = 0
    has_video = 0
    has_audio = 0
    pic_counts = []
    chard = 0

    for s in slides:
        try:
            x = z.read(s).decode('utf-8', 'ignore')
        except Exception:
            continue
        for t in ['morph', 'fade', 'wipe', 'push', 'cover', 'uncover', 'dissolve',
                  'zoom', 'split', 'wheel', 'circle', 'plus', 'strips', 'pull', 'random']:
            if re.search(r'<p:transition[^>]*>.*?(\w+="%s"\s*/?>|p14:morph|<p:%s\b)' % (t, t), x, re.S):
                trans[t] += 1
        if 'p14:morph' in x or 'morph' in x:
            morph += 1
        # animation
        cnt = len(re.findall(r'<p:cTn\b', x))
        total_anim_nodes += cnt
        if cnt:
            anim_counts.append(cnt)
        n_anim = sum(x.count('<%s' % tag) for tag in ANIM_TAGS)
        if '<p:timing>' in x:
            pass
        # shapes
        n_sp = len(re.findall(r'<p:sp>', x))
        n_pic = len(re.findall(r'<p:pic>', x))
        n_grp = len(re.findall(r'<p:grpSp>', x))
        n_graphicframe = len(re.findall(r'<p:graphicFrame>', x))
        shape_counts.append(n_sp + n_pic + n_grp + n_graphicframe)
        pic_counts.append(n_pic)
        if 'videoFile' in x or 'p:video' in x or '<a:videoFile' in x:
            has_video += 1
        if 'audioFile' in x or 'p:audio' in x:
            has_audio += 1
        # charts
        chard += len(re.findall(r'<c:chart ', x))
        # custom geometry
    r['transition_types'] = dict(trans)
    r['morph_slides'] = morph
    r['anim_total_cTn'] = total_anim_nodes
    r['anim_max_per_slide'] = max(anim_counts) if anim_counts else 0
    r['anim_avg_per_slide'] = round(sum(anim_counts)/len(anim_counts), 1) if anim_counts else 0
    r['shape_total'] = sum(shape_counts)
    r['shape_max_per_slide'] = max(shape_counts) if shape_counts else 0
    r['shape_avg'] = round(sum(shape_counts)/len(shape_counts), 1) if shape_counts else 0
    r['pic_total'] = sum(pic_counts)
    r['video_slides'] = has_video
    r['audio_slides'] = has_audio
    r['chart_slides'] = chard

    # embedded charts / diagrams
    r['embedded_charts'] = len([n for n in names if re.match(r'ppt/charts/chart\d+\.xml$', n)])
    r['diagrams'] = len([n for n in names if n.startswith('ppt/diagrams/')])
    r['embedded_fonts'] = len([n for n in names if n.startswith('ppt/fonts/')])
    r['customXml'] = len([n for n in names if n.startswith('customXml/')])

    # shape geometry complexity in slide xml
    geom = 0
    for s in slides:
        x = z.read(s).decode('utf-8', 'ignore')
        geom += len(re.findall(r'<a:custGeom>', x))
        geom += len(re.findall(r'<a:path\b', x))
    r['custom_geometry_paths'] = geom

    z.close()
    return r


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    for p in sys.argv[1:]:
        print('=' * 100)
        print('FILE:', os.path.basename(p))
        d = analyze(p)
        for k, v in d.items():
            print('  %-24s %s' % (k, v))

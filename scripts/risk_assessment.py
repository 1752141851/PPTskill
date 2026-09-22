"""Conservative per-page feature assessment; operation context stays explicit."""
AV = {'mp4','mp3','wav','m4a','aac','wma','wmv','mov','avi'}


def grade(report, pages=None, operation='preserve'):
    selected=set(pages) if pages is not None else None
    per=[p for p in report.get('per_slide',[]) if selected is None or p['idx'] in selected]
    if selected is not None and selected - {p['idx'] for p in per}:
        raise ValueError('请求的展示页码不在取证报告中')
    if per:
        av=sum(sum(p.get('media',{}).get(k,0) for k in ('video','audio')) for p in per)
        scene=sum(p.get('threed',{}).get('scene3d',0)+p.get('threed',{}).get('sp3d',0) for p in per)
        geom=sum(p.get('geom',{}).get('custGeom',0) for p in per)
        morph=sum((p.get('transition') or {}).get('kind')=='morph' for p in per)
        triggers=sum((p.get('anim') or {}).get('trigger_count',0) for p in per)
        timing=sum((p.get('anim') or {}).get('cTn',0) for p in per)
    else:
        t=report.get('totals',{})
        av=sum(n for ext,n in report.get('media',{}).get('counts',{}).items() if ext.lower() in AV)
        scene=t.get('scene3d',0); geom=t.get('custGeom',0)
        morph=t.get('morph',0); triggers=t.get('triggers',0); timing=t.get('ctn',0)
    # File-level AV evidence cannot safely be called static if page attribution is missing.
    if selected is None:
        av=max(av,sum(n for ext,n in report.get('media',{}).get('counts',{}).items() if ext.lower() in AV))
    evidence='操作=%s; 媒体=%s, 3D=%s, custGeom=%s, morph=%s, 触发=%s, cTn=%s' % (operation,av,scene,geom,morph,triggers,timing)
    if av or scene or geom:
        return 'M4',evidence+'；保留复杂对象，局部修改也需复核相关页面'
    if morph or triggers:
        return 'M3',evidence
    if timing or operation in ('restyle','layout'):
        return 'M2',evidence
    return 'M1',evidence+'；未发现高级特性'

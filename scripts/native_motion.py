"""Native compound motion builder. Coordinates are relative to slide dimensions.

Writes a complete page timeline using the existing timing scaffold. Existing
animation is rejected unless replace=True; never round-trip through parse_timing.
"""
import math
import re
from xml.sax.saxutils import quoteattr


def _number(value, label, minimum=None):
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        raise ValueError(label + ' must be finite numeric')
    if minimum is not None and value < minimum:
        raise ValueError(label + ' below minimum')
    return value


def _path(commands):
    if not isinstance(commands, (list, tuple)) or not commands:
        raise ValueError('path must contain M followed by L or C commands')
    parts=[]
    for i, command in enumerate(commands):
        if not isinstance(command,(list,tuple)) or not command:
            raise ValueError('invalid path command')
        kind=command[0]
        if kind not in ('M','L','C') or len(command)!=({'M':3,'L':3,'C':7}.get(kind,0)):
            raise ValueError('supported path commands: M x y, L x y, C x1 y1 x2 y2 x y')
        if (i==0 and kind!='M') or (i>0 and kind=='M'):
            raise ValueError('path must start with exactly one M')
        parts.append(kind+' '+' '.join(format(_number(v,'path coordinate'),'.8g') for v in command[1:]))
    if len(parts)<2:raise ValueError('path needs a destination')
    return ' '.join(parts)+' E'


def apply_motion(deck, slide, effects, *, replace=False):
    """Create a native motion/rotation/scale timeline; no rasterized animation.

    Each effect: shape, type=motion|rotate|scale, duration_ms, delay_ms,
    start=after|with|onClick, optional trigger, repeat_count (positive integer),
    auto_reverse (bool), acceleration/deceleration (0..1, sum<=1).
    motion: path=[['M',0,0],['L',.2,-.1]]; slide width/height fractions.
    rotate: degrees (signed, 360 = one clockwise turn).
    scale: scale=[1.2,1.2] (relative multipliers, not percentages).
    Simultaneous effects share start='with' and the same delay within one group.
    Timing starts inherit the underlying library; first group auto-starts.
    """
    if not isinstance(effects,(list,tuple)) or not effects:raise ValueError('effects required')
    original=deck.slide(slide)
    if '<p:timing' in original and not replace:
        raise ValueError('existing timeline; use replace=True only when replacing it intentionally')
    names=[s['name'] for s in deck.shapes(slide)]
    prepared=[];scaffold=[]
    for effect in effects:
        if not isinstance(effect,dict):raise ValueError('effect must be a dictionary')
        e=dict(effect);name=e.get('shape')
        if not isinstance(name,str) or names.count(name)!=1:raise ValueError('shape must resolve uniquely')
        typ=e.get('type')
        if typ not in ('motion','rotate','scale'):raise ValueError('unknown motion type')
        e['duration_ms']=int(_number(e.get('duration_ms',1000),'duration_ms',1))
        e['delay_ms']=int(_number(e.get('delay_ms',0),'delay_ms',0))
        e['repeat_count']=e.get('repeat_count',1)
        if isinstance(e['repeat_count'],bool) or not isinstance(e['repeat_count'],int) or e['repeat_count']<1:raise ValueError('repeat_count must be a positive integer')
        if not isinstance(e.get('auto_reverse',False),bool):raise ValueError('auto_reverse must be boolean')
        ac=_number(e.get('acceleration',0),'acceleration',0);dc=_number(e.get('deceleration',0),'deceleration',0)
        if ac+dc>1:raise ValueError('acceleration + deceleration exceeds 1')
        e['acceleration']=ac;e['deceleration']=dc
        if typ=='motion':e['path_xml']=_path(e.get('path'))
        elif typ=='rotate':e['angle']=round(_number(e.get('degrees',360),'degrees')*60000)
        else:
            scale=e.get('scale')
            if not isinstance(scale,(list,tuple)) or len(scale)!=2:raise ValueError('scale requires x/y multipliers')
            e['scale_xml']=[round(_number(v,'scale',.00001)*100000) for v in scale]
        start=e.get('start','with' if scaffold else 'after')
        if start not in ('after','with','onClick'):raise ValueError('unknown start mode')
        trigger=e.get('trigger')
        if trigger is not None and (not isinstance(trigger,str) or names.count(trigger)!=1):raise ValueError('trigger must resolve uniquely')
        scaffold.append(dict(shape=name,kind='emphasis',effect='spin',start=start,dur=e['duration_ms'],delay=e['delay_ms'],trigger=trigger))
        prepared.append(e)
    try:
        deck.set_timing(slide,scaffold)
        xml=deck.slide(slide);it=iter(prepared)
        def behavior(match):
            e=next(it);block=match.group(0)
            bhvr=re.search(r'<p:cBhvr>.*?</p:cBhvr>',block,re.S).group(0)
            # Geometry behaviors use their own attribute names.
            bhvr=re.sub(r'<p:attrNameLst>.*?</p:attrNameLst>','',bhvr,flags=re.S)
            attrs=' repeatCount="%d" accel="%d" decel="%d" autoRev="%d"' % (e['repeat_count']*1000,round(e['acceleration']*100000),round(e['deceleration']*100000),int(e.get('auto_reverse',False)))
            bhvr=re.sub(r'(<p:cTn\b[^>]*)(/>)',lambda m:m[1]+attrs+m[2],bhvr,count=1)
            if e['type']=='motion':
                bhvr=bhvr.replace('</p:cBhvr>','<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>')
                return '<p:animMotion origin="layout" pathEditMode="relative" path='+quoteattr(e['path_xml'])+'>'+bhvr+'</p:animMotion>'
            if e['type']=='rotate':
                bhvr=bhvr.replace('</p:cBhvr>','<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr>')
                return '<p:animRot by="%d">%s</p:animRot>'%(e['angle'],bhvr)
            return '<p:animScale>'+bhvr+'<p:by x="%d" y="%d"/></p:animScale>'%tuple(e['scale_xml'])
        xml,n=re.subn(r'<p:animRot\b.*?</p:animRot>',behavior,xml,flags=re.S)
        if n!=len(prepared):raise ValueError('unexpected scaffold behavior count')
        it=iter(prepared)
        def preset(match):
            e=next(it);cls='path' if e['type']=='motion' else 'emph';pid={'motion':0,'rotate':8,'scale':6}[e['type']]
            return re.sub(r'presetID="\d+" presetClass="[^"]+"',f'presetID="{pid}" presetClass="{cls}"',match.group(0))
        xml=re.sub(r'<p:cTn\b[^>]*presetID="\d+"[^>]*>',preset,xml)
        deck.put_slide(slide,xml)
    except Exception:
        deck.put_slide(slide,original)
        raise

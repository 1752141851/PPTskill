"""Separate structural regression success from evidence of final delivery quality."""
import hashlib
import json
import xml.etree.ElementTree as ET
from pathlib import Path


def assess(deck, structural_ok, render=None, visual_review=None, playback_review=None):
    from pptx_effects import Pptx
    doc=Pptx(deck)
    digest=hashlib.sha256(Path(deck).read_bytes()).hexdigest()
    # Prefixes are arbitrary; inherited transitions/media can live in layouts.
    dynamic=False
    for name, raw in doc.parts.items():
        if name.startswith('ppt/') and name.endswith('.xml'):
            root=ET.fromstring(raw)
            if any(e.tag.rsplit('}',1)[-1] in ('timing','morph','audioFile','videoFile','media','snd') for e in root.iter()):
                dynamic=True
                break
    def review_status(value):
        if not value:
            return 'NOT_RUN'
        required=('reviewer','reviewed_at','evidence')
        if value.get('sha256')!=digest or not all(value.get(k) for k in required):
            return 'INVALID_EVIDENCE'
        return 'PASS' if value.get('status')=='PASS' else 'FAIL'
    visual=review_status(visual_review)
    playback=review_status(playback_review) if dynamic else 'NOT_APPLICABLE'
    result=dict(sha256=digest, structural_status='PASS' if structural_ok else 'FAIL',
        open_status=(render or {}).get('open_status','NOT_RUN'),
        render_status=(render or {}).get('render_status','NOT_RUN'),
        visual_review_status=visual, playback_status=playback, dynamic=dynamic)
    probe_status='NOT_RUN'
    if render:
        if any(render.get(k)=='FAIL' for k in ('open_status','render_status')):
            probe_status='FAIL'
        elif render.get('sha256') not in (None,digest):
            probe_status='INVALID_EVIDENCE'
        elif render.get('sha256')==digest and all(render.get(k)=='PASS' for k in ('open_status','render_status')):
            probe_status='PASS'
        else:
            probe_status='INCOMPLETE'
    result['probe_evidence_status']=probe_status
    failed=not structural_ok or any(x in ('FAIL','INVALID_EVIDENCE') for x in (visual,playback,probe_status))
    # No probe is valid when a reviewer supplies direct manual evidence. A supplied
    # but incomplete probe cannot silently disappear from the requested checks.
    ready=visual=='PASS' and playback in ('PASS','NOT_APPLICABLE') and probe_status in ('PASS','NOT_RUN')
    result['delivery_status']='FAIL' if failed else ('PASS' if ready else 'REVIEW')
    result['boundary']='Render/property checks do not verify playback or aesthetics. Review records must refer to this exact file hash.'
    return result


def main():
    import argparse
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('pptx');ap.add_argument('--probe');ap.add_argument('--visual-review');ap.add_argument('--playback-review');ap.add_argument('--out',required=True)
    a=ap.parse_args()
    def load(p):
        return json.loads(Path(p).read_text(encoding='utf-8-sig')) if p else None
    from safe_write import validate
    result=assess(a.pptx,validate(a.pptx)['ok'],load(a.probe),load(a.visual_review),load(a.playback_review))
    Path(a.out).parent.mkdir(parents=True,exist_ok=True)
    Path(a.out).write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps(result,ensure_ascii=False,indent=2))
    return {'PASS':0,'REVIEW':77,'FAIL':1}[result['delivery_status']]


if __name__=='__main__':
    from runtime_support import configure_console
    configure_console()
    raise SystemExit(main())

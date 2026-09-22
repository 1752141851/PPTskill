"""Portable MODE B acceptance with an owned fixture or explicit input/edit plan.

The default fixture needs no private template library. --src requires --plan;
plan pages are display pages, resolved through presentation relationships.
This is structural regression; delivery status remains REVIEW without visual
and playback evidence for the exact final file.
"""
import argparse
import json
import os
from pathlib import Path
import sys
import tempfile

ROOT=Path(__file__).resolve().parents[2]
sys.path[:0]=[str(ROOT/'scripts'),str(ROOT/'tests')]
from _common import Check,write_png
from pptx_effects import Pptx,inch
from safe_write import SafeWrite,sha1
from runtime_support import finding_delta,configure_console
from risk_assessment import grade
from delivery_status import assess
import com_probe
import opc
import pptx_forensics
import pptx_diff
import visual_audit
import render_compare


def fixture(directory):
    directory=Path(directory); directory.mkdir(parents=True,exist_ok=True)
    image=write_png(str(directory/'original.png'),400,300,(25,80,145))
    d=Pptx.blank();d.duplicate_range(1,3)
    for i in d.slide_indices():
        d.set_bg_color(i,'FFFFFF')
        d.add_textbox(i,'Title',*inch(1,0.6,11,1),'项目进度与交付复盘',size=30,color='14315C',align='l')
        d.add_textbox(i,'Body',*inch(1,2.0,10,1),'示例数据仅用于结构回归验证',size=20,color='14315C',align='l')
        d.set_notes(i,'Self-authored fixture. Demonstration data only.')
    d.add_picture(1,image,*inch(8,3,3,2.25),name='Photo')
    duplicate=d.duplicate_slide(1)
    d.set_morph(duplicate,1200)
    d.add_shape(duplicate,'Button',*inch(1,4,1,0.5),fill='00C2A8')
    d.set_timing(duplicate,[dict(shape='Title',kind='entrance',effect='fade',start='onClick',dur=400)])
    d.add_trigger(duplicate,'Button','Photo',effect='fade',dur=400)
    d.add_shape(3,'Decoration',*inch(11,6,0.4,0.4),fill='14315C')
    d.add_shape(4,'Geometry',*inch(1,4,1,1),fill='00C2A8')
    d.set_custgeom(4,'Geometry',[(0,0),(100000,0),(50000,100000)])
    d.set_3d(4,'Geometry',extrusion=127000)
    source=directory/'source.pptx'; d.save(str(source))
    return source,dict(text=dict(page=3,shape='Title',value='项目进度与成果复盘'),
        image=dict(page=2,shape='Photo'),delete=dict(page=4,shape='Decoration'),
        dangerous_delete=dict(page=2,shape='Title'))


def run(source,plan,out,skip_render=False):
    out=Path(out);out.mkdir(parents=True,exist_ok=True)
    ck=Check('Portable B ')
    original=sha1(str(source));sw=SafeWrite(str(out/'versions'),original=str(source))
    before=Pptx(str(source))
    ck.ok('原稿结构与关系完整',before.verify()==[],before.verify())
    ck.ok('原稿快照只读',sw.snapshot_readonly)
    forensic=pptx_forensics.PptxForensics(str(source)).report()
    level,why=grade(forensic,operation='rework')
    print('Risk:',level,why)
    base_visual=visual_audit.Audit(str(source)).run()
    def idx(doc,action):
        return doc.part_index_for_page(action['page'])
    changes=[]
    if 'text' in plan:
        action=plan['text'];d=sw.stage();i=idx(d,action)
        d.set_text(i,action['shape'],action['value'])
        rep=sw.commit(d,'text',expect_changed={action['page']},expect_slides=len(before.page_map()))
        ck.ok('文字修改成功',rep['ok'],rep['errors'])
        if not rep['ok']: return 1
        changed={v['part'] for v in rep['diff']['changed']}
        ck.ok('文字只改变指定展示页',changed=={d.slide_path(i)},sorted(changed))
        changes.append(rep)
    if 'image' in plan:
        action=plan['image'];d=sw.stage();i=idx(d,action)
        prior=dict(d.parts);ids=[(v['id'],v['name']) for v in d.shapes(i)]
        supplied=action.get('file')
        replacement=Path(supplied) if supplied else Path(write_png(str(out/'replacement.png'),400,300,(0,150,120)))
        info=d.replace_media(i,action['shape'],replacement.read_bytes())
        ck.ok('换图形状身份不变',ids==[(v['id'],v['name']) for v in d.shapes(i)])
        ck.ok('换图影响范围明确',info['affected_pages']==[action['page']],info)
        if info['shared']>1:
            ck.ok('共享媒体原字节未改',d.parts[info['original_media_part']]==prior[info['original_media_part']])
        other=[p['part'] for p in d.page_map() if p['part_index']!=i]
        ck.ok('其他页 XML 未变',all(prior[p]==d.parts[p] for p in other))
        rep=sw.commit(d,'image',expect_changed={action['page']},expect_slides=len(before.page_map()))
        ck.ok('换图提交成功',rep['ok'],rep['errors'])
        if not rep['ok']: return 1
        changes.append(rep)
    if 'dangerous_delete' in plan:
        action=plan['dangerous_delete'];d=sw.stage();i=idx(d,action);count=len(sw.chain())
        d.delete_shape(i,action['shape'])
        rep=sw.commit(d,'must_fail')
        ck.ok('误删动画目标被拦截',not rep['ok'] and any('不存在的形状' in e for e in rep['errors']),rep['errors'])
        ck.ok('失败不推进版本链',len(sw.chain())==count)
    if 'delete' in plan:
        action=plan['delete'];d=sw.stage();i=idx(d,action)
        ck.ok('待删装饰对象存在',action['shape'] in [v['name'] for v in d.shapes(i)])
        d.delete_shape(i,action['shape']);d.resync_timing(i)
        rep=sw.commit(d,'decoration',expect_changed={action['page']},expect_slides=len(before.page_map()))
        ck.ok('装饰删除成功',rep['ok'],rep['errors'])
        if not rep['ok']: return 1
        changes.append(rep)
    after=Pptx(sw.current())
    ck.ok('放映顺序保持',after.order()==before.order())
    ck.ok('最终结构通过',after.verify()==[],after.verify())
    after_visual=visual_audit.Audit(sw.current()).run()
    new_findings=[f for f in finding_delta(base_visual,after_visual) if f['level'] in ('ERROR','WARN')]
    ck.ok('没有新增视觉 ERROR/WARN（逐项比较）',not new_findings,new_findings)
    fin=sw.finalize(after,'FINAL')
    ck.ok('终版先校验后生成',fin['ok'],fin['errors'])
    ck.ok('原文件哈希保持',sha1(str(source))==original)
    ck.ok('快照和历史均保留',len(sw.chain())==1+len(changes))
    if not fin['ok']:return 1
    render={'ok':False,'reason':'Explicit structural-only run','open_status':'NOT_RUN','render_status':'NOT_RUN'}
    if not skip_render:
        render=com_probe.probe(fin['file'],str(out/'png'),(960,540))
    comparison=render_compare.run(str(source),fin['file'],str(out/'comparison'),force_wireframe=True)
    ck.ok('结构比较报告存在',Path(comparison['html']).exists())
    structural_ok=not ck.failed
    delivery=assess(fin['file'],structural_ok,render)
    report=dict(mode='B',source=str(source),source_sha1=original,plan=plan,risk=level,
        structural_status='PASS' if structural_ok else 'FAIL',delivery=delivery,render=render,
        new_visual_findings=new_findings,final=fin['file'],original_unchanged=sw.assert_original_untouched())
    payloads={'build_report.json':report,'qa_report.json':after_visual,
              'forensics.json':forensic,'delivery_status.json':delivery,
              'pptx_diff_report.json':pptx_diff.analyze(str(source),fin['file'])}
    for name,value in payloads.items():
        (out/name).write_text(json.dumps(value,ensure_ascii=False,indent=2),encoding='utf-8')
    ck.summary()
    print('DELIVERY:',delivery['delivery_status'],'playback:',delivery['playback_status'])
    print('OUTPUT:',out)
    return 0 if structural_ok else 1


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--src');ap.add_argument('--plan');ap.add_argument('--out');ap.add_argument('--skip-render',action='store_true')
    a=ap.parse_args()
    if bool(a.src)!=bool(a.plan):ap.error('--src and --plan must be supplied together')
    from runtime_support import new_work_dir
    out=Path(a.out).resolve() if a.out else new_work_dir('acceptance-B')
    if a.out and out.exists() and any(out.iterdir()):ap.error('--out must be empty (prior runs are preserved)')
    out.mkdir(parents=True,exist_ok=True)
    if a.src:
        source=Path(a.src).resolve();plan=json.loads(Path(a.plan).read_text(encoding='utf-8'))
    else:
        source,plan=fixture(out/'fixture')
    return run(source,plan,out,a.skip_render)


if __name__=='__main__':
    configure_console()
    raise SystemExit(main())

"""Behavioral regressions for the 2026-09 source review, using owned temporary data."""
import hashlib
import importlib.util
import json
import os
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest.mock import patch

from _common import ROOT, work, write_png
from pptx_effects import Pptx, inch
from safe_write import SafeWrite, validate, sha1, atomic_json
import opc
import pptx_diff
import visual_audit
import render_compare
from risk_assessment import grade
from runtime_support import finding_delta
from delivery_status import assess


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp=Path(tempfile.mkdtemp(prefix='regression-',dir=work()))

    def deck(self,name='source.pptx'):
        d=Pptx.blank();d.add_textbox(1,'Title',*inch(1,1,8,1),'Original',color='14315C')
        file=self.tmp/name;d.save(str(file));return d,file

    def sw(self):
        d,file=self.deck();return SafeWrite(str(self.tmp/'versions'),original=str(file)),d,file

    def image_deck(self,rgb,name='Photo'):
        image=write_png(str(self.tmp/(name+'.png')),40,40,rgb)
        d=Pptx.blank();d.add_picture(1,image,*inch(1,1,2,2),name=name)
        return d,Path(image).read_bytes()


class VersionHistory(Base):
    def test_rollback_recommit_never_overwrites_history(self):
        sw,d,_=self.sw();d.set_text(1,'Title','One');r1=sw.commit(d,'edit')
        old=Path(r1['file']).read_bytes();sw.rollback()
        d=sw.stage();d.set_text(1,'Title','Two');r2=sw.commit(d,'edit')
        self.assertTrue(r2['ok'],r2)
        self.assertNotEqual(r1['file'],r2['file'])
        self.assertEqual(old,Path(r1['file']).read_bytes())
        self.assertEqual([0,1,2],[r['n'] for r in sw.chain()])
        self.assertEqual(0,sw.chain()[-1]['parent'])
        sw.rollback();self.assertTrue(sw.current().endswith('V000_original.pptx'))

    def test_rolled_back_files_remain_guarded(self):
        sw,d,_=self.sw();r=sw.commit(d,'edit');sw.rollback()
        with self.assertRaises(PermissionError):sw.guard(r['file'])

    @unittest.skipUnless(os.name=='nt','Windows case aliases')
    def test_case_alias_is_guarded(self):
        sw,_,file=self.sw()
        with self.assertRaises(PermissionError):sw.guard(str(file).upper())

    def test_hardlink_original_alias_is_guarded(self):
        sw,_,file=self.sw();alias=self.tmp/'alias.pptx';os.link(file,alias)
        with self.assertRaises(PermissionError):sw.guard(str(alias))

    def test_stage_save_calls_guard(self):
        sw,_,file=self.sw();d=sw.stage()
        with self.assertRaises(PermissionError):d.save(str(file))

    def test_reopen_preserves_current_pointer(self):
        sw,d,file=self.sw();sw.commit(d,'one');sw.rollback()
        loaded=SafeWrite(sw.workdir)
        self.assertEqual(sw.current(),loaded.current());self.assertEqual(2,len(loaded.chain()))

    def test_cannot_register_different_original(self):
        sw,_,_=self.sw();_,other=self.deck('other.pptx')
        with self.assertRaises(ValueError):SafeWrite(sw.workdir,original=str(other))

    def test_stale_stage_is_rejected(self):
        sw,_,_=self.sw();stale=sw.stage();fresh=sw.stage();sw.commit(fresh,'one')
        self.assertFalse(sw.commit(stale,'stale')['ok'])

    def test_finalize_does_not_publish_invalid_file(self):
        sw,d,_=self.sw();d.put_slide(1,'<invalid')
        rep=sw.finalize(d)
        self.assertFalse(rep['ok']);self.assertIsNone(rep['file'])
        self.assertFalse((Path(sw.workdir)/'FINAL.pptx').exists())

    def test_finalize_never_overwrites_existing_result(self):
        sw,d,_=self.sw();first=sw.finalize(d);old=Path(first['file']).read_bytes()
        with self.assertRaises(FileExistsError):sw.finalize(d)
        self.assertEqual(old,Path(first['file']).read_bytes())

    def test_recover_publication_before_manifest_commit(self):
        sw,d,_=self.sw()
        import safe_write
        real=safe_write.atomic_json
        def fail_manifest(path,data):
            if path==sw.mpath:raise OSError('simulated interruption')
            return real(path,data)
        with patch.object(safe_write,'atomic_json',side_effect=fail_manifest):
            result=sw.commit(d,'interrupted')
        self.assertFalse(result['ok'])
        recovered=SafeWrite(sw.workdir)
        self.assertEqual(2,len(recovered.chain()))
        self.assertTrue(Path(recovered.current()).is_file())
        self.assertFalse(Path(recovered.journal).exists())

    def test_failed_structure_does_not_advance_version(self):
        sw,d,_=self.sw();rows=opc.relationships(d.parts,d.slide_path(1));rows[0]['Target']='../absent.xml'
        opc.write_relationships(d.parts,d.slide_path(1),rows)
        self.assertFalse(sw.commit(d,'bad')['ok']);self.assertEqual(1,len(sw.chain()))


class RelationshipsAndMedia(Base):
    def test_missing_target_rejected(self):
        d,file=self.deck();rows=opc.relationships(d.parts,d.slide_path(1));rows[0]['Target']='../absent.xml'
        opc.write_relationships(d.parts,d.slide_path(1),rows);d.save(str(file))
        self.assertTrue(any('关系目标不存在' in e for e in d.verify()))
        self.assertFalse(validate(str(file))['ok'])

    def test_duplicate_relationship_ids_rejected(self):
        d,_=self.deck();rows=opc.relationships(d.parts,d.slide_path(1));rows.append(dict(rows[0]))
        opc.write_relationships(d.parts,d.slide_path(1),rows)
        self.assertTrue(any('关系 Id' in e for e in d.verify()))

    def test_external_link_does_not_require_local_file(self):
        d,_=self.deck();rows=opc.relationships(d.parts,d.slide_path(1))
        rows.append(dict(Id='rExternal',Type=opc.DOCREL+'/hyperlink',Target='https://example.invalid/no-fetch',TargetMode='External'))
        opc.write_relationships(d.parts,d.slide_path(1),rows)
        self.assertEqual([],d.verify())

    def test_internal_traversal_rejected(self):
        with self.assertRaises(ValueError):opc.target_part('ppt/slides/slide1.xml','../../../outside.xml')

    def test_xml_undeclared_relationship_rejected(self):
        d,_=self.image_deck((255,0,0))
        d.put_slide(1,re.sub(r'r:embed="[^"]+"','r:embed="missing"',d.slide(1)))
        self.assertTrue(any('未声明的关系' in e for e in d.verify()))

    def test_relationship_attribute_order_is_irrelevant(self):
        d,_=self.deck();raw=d._read('ppt/_rels/presentation.xml.rels')
        raw=re.sub(r'<Relationship Id="([^"]+)" Type="([^"]+)" Target="([^"]+)"',r'<Relationship Target="\3" Type="\2" Id="\1"',raw)
        d._write('ppt/_rels/presentation.xml.rels',raw)
        self.assertEqual([1],d.order());self.assertEqual([],d.verify())

    def test_same_name_different_media_is_migrated(self):
        src,red=self.image_deck((255,0,0),'Source')
        dst,blue=self.image_deck((0,0,255),'Dest')
        fragment=re.search(r'<p:pic>.*?</p:pic>',src.slide(1),re.S).group()
        dst.merge_fragment(1,fragment,src=src,src_page=1)
        self.assertIn(red,dst.parts.values());self.assertIn(blue,dst.parts.values())
        self.assertEqual(2,dst.slide(1).count('<p:pic>'));self.assertEqual([],dst.verify())

    def test_chart_and_workbook_dependencies_keep_types(self):
        src,_=self.deck();dst,_=self.deck('dest.pptx')
        chart='ppt/charts/chart1.xml';book='ppt/embeddings/book.xlsx'
        src.parts[chart]=b'<chart/>';src.parts[book]=b'owned-workbook-bytes'
        for name,kind in [(chart,'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'),(book,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')]:
            ct=src._read('[Content_Types].xml');src._write('[Content_Types].xml',ct.replace('</Types>','<Override PartName="/'+name+'" ContentType="'+kind+'"/></Types>'))
        opc.write_relationships(src.parts,chart,[dict(Id='rId1',Type=opc.DOCREL+'/package',Target='../embeddings/book.xlsx')])
        rows=opc.relationships(src.parts,src.slide_path(1));rows.append(dict(Id='rChart',Type=opc.DOCREL+'/chart',Target='../charts/chart1.xml'))
        opc.write_relationships(src.parts,src.slide_path(1),rows)
        fragment='<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><a:graphic><a:graphicData><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rChart"/></a:graphicData></a:graphic></p:graphicFrame>'
        dst.merge_fragment(1,fragment,src=src,src_page=1)
        self.assertIn(src.parts[book],dst.parts.values())
        self.assertTrue(any(r['Type'].endswith('/chart') for r in opc.relationships(dst.parts,dst.slide_path(1))))
        self.assertEqual([],dst.verify())

    def test_failed_migration_does_not_mutate_destination(self):
        src,_=self.image_deck((255,0,0));dst,_=self.deck();before=dict(dst.parts)
        fragment=re.search(r'<p:pic>.*?</p:pic>',src.slide(1),re.S).group().replace('r:embed="rId2"','r:embed="absent"')
        # Resolve independent of the image relationship number.
        fragment=re.sub(r'r:embed="[^"]+"','r:embed="absent"',fragment)
        with self.assertRaises(ValueError):dst.merge_fragment(1,fragment,src=src,src_page=1)
        self.assertEqual(before,dst.parts)

    def test_single_slide_replacement_isolated(self):
        d,old=self.image_deck((255,0,0));p=d.duplicate_slide(1)
        _,blue=self.image_deck((0,0,255),'Blue')
        before1=d.slide(1);before2=d.slide(p)
        info=d.replace_media(p,'Photo',blue)
        self.assertTrue(info['isolated']);self.assertEqual([2],info['affected_pages'])
        self.assertEqual(old,d.parts[info['original_media_part']])
        self.assertEqual(blue,d.parts[info['media_part']])
        self.assertEqual(before1,d.slide(1));self.assertEqual(before2,d.slide(p));self.assertEqual([],d.verify())

    def test_explicit_global_replacement_reports_affected_pages(self):
        d,_=self.image_deck((255,0,0));d.duplicate_slide(1)
        _,blue=self.image_deck((0,0,255),'Blue')
        info=d.replace_media(2,'Photo',blue,scope='all_references')
        self.assertEqual([1,2],info['affected_pages']);self.assertTrue(info['warn']);self.assertFalse(info['isolated'])

    def test_shared_rid_on_same_slide_only_rebinds_one_picture(self):
        d,_=self.image_deck((255,0,0));block=re.search(r'<p:pic>.*?</p:pic>',d.slide(1),re.S).group()
        block=block.replace('id="2"','id="3"').replace('name="Photo"','name="Other"')
        d._into_sptree(1,block);_,blue=self.image_deck((0,0,255),'Blue')
        info=d.replace_media(1,'Photo',blue)
        embeds=re.findall(r'r:embed="([^"]+)"',d.slide(1))
        self.assertEqual(2,len(set(embeds)));self.assertTrue(info['isolated']);self.assertEqual([],d.verify())

    def test_duplicate_notes_are_independent(self):
        d,_=self.deck();d.set_notes(1,'original note');p=d.duplicate_slide(1);d.set_notes(p,'new note')
        notes=[]
        for i in [1,p]:
            row=next(r for r in opc.relationships(d.parts,d.slide_path(i)) if r['Type'].endswith('/notesSlide'))
            notes.append(opc.target_part(d.slide_path(i),row['Target']))
        self.assertNotEqual(*notes);self.assertIn(b'original note',d.parts[notes[0]])
        self.assertIn(b'new note',d.parts[notes[1]]);self.assertEqual([],d.verify())

    def test_delete_slide_removes_exclusive_notes_backlink(self):
        d,_=self.deck();d.set_notes(1,'note');second=d.duplicate_slide(1);d.delete_slide(second)
        self.assertEqual([1],d.order());self.assertEqual([],d.verify())


class MappingAndGates(Base):
    def reordered(self):
        d,path=self.deck();d.duplicate_slide(1);d.duplicate_slide(1)
        d.set_text(3,'Title','DISPLAY SECOND');d.save(str(path));return d,path

    def test_wireframe_tracks_display_order(self):
        d,path=self.reordered();wf=render_compare.wireframe(str(path))
        self.assertEqual([1,3,2],d.order());self.assertEqual([1,2,3],[p['page'] for p in wf['pages']])
        self.assertEqual(3,wf['pages'][1]['part_index'])
        self.assertIn('DISPLAY SECOND',str(wf['pages'][1]['shapes']))

    def test_visual_and_forensics_use_same_display_mapping(self):
        d,path=self.reordered()
        import pptx_forensics
        va=visual_audit.Audit(str(path)).run();fr=pptx_forensics.PptxForensics(str(path)).report()
        self.assertEqual(d.page_map(),va['page_map']);self.assertEqual(d.page_map(),fr['page_map'])

    def test_diff_expected_display_page_resolves_part(self):
        d,before=self.reordered();d.set_text(3,'Title','changed');after=self.tmp/'after.pptx';d.save(str(after))
        rep=pptx_diff.analyze(str(before),str(after),expect_slides={2})
        self.assertFalse(any('预期外' in w for w in rep['warning']))
        rep=pptx_diff.analyze(str(before),str(after),expect_slides={3})
        self.assertTrue(any('预期外' in w for w in rep['warning']))

    def test_video_without_animation_is_not_static(self):
        self.assertEqual('M4',grade({'totals':{},'media':{'counts':{'mp4':1}}})[0])

    def test_3d_without_morph_is_high_risk(self):
        self.assertEqual('M4',grade({'totals':{'scene3d':1},'media':{'counts':{}}})[0])

    def test_finding_replacement_is_not_hidden_by_equal_counts(self):
        old={'findings':[dict(page=1,shape='A',code='overflow',level='ERROR',detail='old')]}
        new={'findings':[dict(page=2,shape='B',code='overflow',level='ERROR',detail='new')]}
        self.assertEqual(1,len(finding_delta(old,new)))

    def test_runner_exit_codes(self):
        spec=importlib.util.spec_from_file_location('acceptance_runner',Path(ROOT)/'tests/acceptance/run_acceptance.py')
        module=importlib.util.module_from_spec(spec);spec.loader.exec_module(module)
        for codes,want in [([0,0],0),([0,77],77),([77,2],1),([0,-9],1),([],1)]:
            self.assertEqual(want,module.aggregate(codes))

    def test_dynamic_deck_without_playback_review_cannot_pass_delivery(self):
        d,path=self.deck();d.set_morph(1);d.save(str(path))
        self.assertEqual('REVIEW',assess(str(path),True,{'render_status':'PASS'})['delivery_status'])

    def test_stale_evidence_rejected(self):
        _,path=self.deck()
        evidence=dict(sha256='incorrect',reviewer='tester',reviewed_at='2026-09-19',evidence='manual',status='PASS')
        self.assertEqual('FAIL',assess(str(path),True,visual_review=evidence)['delivery_status'])

    def test_verified_static_delivery_passes(self):
        _,path=self.deck()
        evidence=dict(sha256=hashlib.sha256(path.read_bytes()).hexdigest(),reviewer='tester',reviewed_at='2026-09-19',evidence='review record',status='PASS')
        self.assertEqual('PASS',assess(str(path),True,visual_review=evidence)['delivery_status'])

    def test_failed_probe_overrides_visual_pass(self):
        _,path=self.deck()
        evidence=dict(sha256=hashlib.sha256(path.read_bytes()).hexdigest(),reviewer='tester',reviewed_at='2026-09-20',evidence='review',status='PASS')
        for field in ('open_status','render_status'):
            self.assertEqual('FAIL',assess(str(path),True,{field:'FAIL'},evidence)['delivery_status'])

    def test_probe_requires_matching_hash_and_completed_checks(self):
        _,path=self.deck()
        evidence=dict(sha256=hashlib.sha256(path.read_bytes()).hexdigest(),reviewer='tester',reviewed_at='2026-09-20',evidence='review',status='PASS')
        probe=dict(open_status='PASS',render_status='PASS')
        self.assertEqual('REVIEW',assess(str(path),True,probe,evidence)['delivery_status'])
        probe['sha256']='stale'
        self.assertEqual('FAIL',assess(str(path),True,probe,evidence)['delivery_status'])
        probe['sha256']=evidence['sha256']
        self.assertEqual('PASS',assess(str(path),True,probe,evidence)['delivery_status'])
        probe['render_status']='BLOCKED'
        self.assertEqual('REVIEW',assess(str(path),True,probe,evidence)['delivery_status'])

    def test_morph_alias_still_requires_playback(self):
        d,path=self.deck();d.set_morph(1)
        part=d.slide_path(1)
        d.parts[part]=d.parts[part].replace(b'p159',b'alias159')
        d.save(str(path))
        self.assertTrue(assess(str(path),True)['dynamic'])

    def test_probe_does_not_mix_old_exports(self):
        import com_probe
        _,path=self.deck();out=self.tmp/'png';out.mkdir();old=out/'slide999.png';old.write_bytes(b'keep')
        with patch.object(com_probe,'capability',return_value={'ok':True,'shell':'powershell'}),patch.object(com_probe.subprocess,'run',side_effect=AssertionError('must not launch')):
            result=com_probe.probe(path,out)
        self.assertFalse(result['ok']);self.assertEqual(b'keep',old.read_bytes())

    def test_forensics_cli_help_and_missing_scan_argument(self):
        import subprocess
        command=[sys.executable,str(Path(ROOT)/'scripts/pptx_forensics.py')]
        self.assertEqual(0,subprocess.run(command+['--help'],capture_output=True).returncode)
        self.assertEqual(2,subprocess.run(command+['--scan'],capture_output=True).returncode)

    def test_no_render_flag_never_launches_powerpoint(self):
        _,path=self.deck()
        with patch.object(render_compare,'export_png',side_effect=AssertionError('must not render')):
            rep=render_compare.run(str(path),str(path),str(self.tmp/'compare'),no_render=True)
        self.assertEqual('wireframe',rep['meta']['mode'])


if __name__=='__main__':
    unittest.main()

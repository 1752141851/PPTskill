import unittest
import xml.etree.ElementTree as E
from _common import blank_deck
from pptx_effects import inch
from native_motion import apply_motion

class NativeMotionTests(unittest.TestCase):
 def setUp(self):
  self.d=blank_deck();self.d.add_shape(1,'subject',*inch(1,1,2,2),fill='338899')
 def effect(self,**kw):
  e=dict(shape='subject',type='motion',path=[['M',0,0],['L',.25,-.1]],duration_ms=1200);e.update(kw);return e
 def test_native_path(self):
  apply_motion(self.d,1,[self.effect()]);s=self.d.slide(1)
  self.assertIn('p:animMotion',s);self.assertIn('presetClass="path"',s);self.assertIn('ppt_x',s);self.assertFalse(self.d.verify());E.fromstring(s)
 def test_curve_and_scale_simultaneous(self):
  apply_motion(self.d,1,[self.effect(path=[['M',0,0],['C',.1,-.1,.2,-.2,.3,0]]),self.effect(type='scale',scale=[1.8,.8],start='with')])
  s=self.d.slide(1);self.assertIn('x="180000" y="80000"',s);self.assertIn(' C ',s)
 def test_signed_rotation(self):
  apply_motion(self.d,1,[self.effect(type='rotate',degrees=-45)]);self.assertIn('by="-2700000"',self.d.slide(1))
 def test_finite_repeat_reverse(self):
  apply_motion(self.d,1,[self.effect(repeat_count=2,auto_reverse=True)]);s=self.d.slide(1)
  self.assertIn('repeatCount="2000"',s);self.assertIn('autoRev="1"',s)
 def test_reject_existing_without_mutation(self):
  self.d.set_timing(1,[dict(shape='subject',effect='fade')]);old=self.d.slide(1)
  with self.assertRaises(ValueError):apply_motion(self.d,1,[self.effect()])
  self.assertEqual(old,self.d.slide(1))
 def test_replace_explicit(self):
  self.d.set_timing(1,[dict(shape='subject',effect='fade')]);apply_motion(self.d,1,[self.effect()],replace=True)
  self.assertEqual(self.d.slide(1).count('<p:timing>'),1);self.assertNotIn('<p:animEffect',self.d.slide(1))
 def test_bad_input_atomic(self):
  for kw in [dict(shape='missing'),dict(duration_ms=0),dict(duration_ms=float('nan')),dict(scale=[0,1],type='scale'),dict(repeat_count=True),dict(acceleration=.8,deceleration=.8),dict(type='unknown'),dict(path=[['Q',0,0]]),dict(trigger='missing')]:
   with self.subTest(kw=kw):
    old=self.d.slide(1)
    with self.assertRaises(ValueError):apply_motion(self.d,1,[self.effect(),self.effect(**kw)])
    self.assertEqual(old,self.d.slide(1))
 def test_trigger_and_steps_structure(self):
  self.d.add_shape(1,'button',*inch(4,1,1,1),fill='FFFFFF')
  apply_motion(self.d,1,[self.effect(trigger='button')]);self.assertIn('interactiveSeq',self.d.slide(1));self.assertFalse(self.d.verify())
 def test_rollback_on_scaffold_failure(self):
  old=self.d.slide(1)
  def fail(*args,**kwargs):self.d.put_slide(1,'broken');raise RuntimeError('failure')
  self.d.set_timing=fail
  with self.assertRaises(RuntimeError):apply_motion(self.d,1,[self.effect()])
  self.assertEqual(old,self.d.slide(1))
 def test_serialized_reopen(self):
  from _common import work
  from pptx_effects import Pptx
  apply_motion(self.d,1,[self.effect()]);p=work('native-motion.pptx');self.d.save(p)
  q=Pptx(p);self.assertIn('<p:animMotion',q.slide(1));self.assertFalse(q.verify())

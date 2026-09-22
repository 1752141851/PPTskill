"""Build six editable motion examples. Usage: python build_motion_demo.py --out DIR"""
import argparse,sys
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from pptx_effects import Pptx,inch
from native_motion import apply_motion

def build(out):
 out=Path(out).resolve();root=Path(__file__).resolve().parents[1]
 if out==root or root in out.parents:raise ValueError('Output must be outside the skill')
 out.mkdir(parents=True,exist_ok=True)
 d=Pptx.blank()
 for _ in range(4):d.duplicate_slide(d.order()[-1],after=True)
 bg='101E2B';white='F4F1E7';gold='E8B76B';teal='62C4BA'
 def text(p,n,t,x,y,w,h,size=25,color=white):d.add_textbox(p,n,*inch(x,y,w,h),t,size=size,color=color,font='微软雅黑',line_spacing=1.15)
 def shape(p,n,x,y,w,h,color,preset='rect'):d.add_shape(p,n,*inch(x,y,w,h),preset=preset,fill=color)
 def heading(p,title,sub):
  d.set_bg_color(p,bg);text(p,'title',title,.75,.5,12,1,34);text(p,'sub',sub,.78,1.5,12,.7,21,'B5C3CE')
  text(p,'index',f'{p:02}',12,6.9,.6,.4,14)
 heading(1,'双幕揭示','两块遮罩沿相反路径移动，露出下层内容。')
 text(1,'reveal','让内容成为主角',3.5,3.6,7,1,38,gold)
 shape(1,'left',1,2.7,5.67,3.5,'28465A');shape(1,'right',6.67,2.7,5.67,3.5,'355C70')
 apply_motion(d,1,[dict(shape='left',type='motion',path=[['M',0,0],['L',-.52,0]],duration_ms=2200,delay_ms=500,deceleration=.4),dict(shape='right',type='motion',path=[['M',0,0],['L',.52,0]],duration_ms=2200,delay_ms=500,deceleration=.4)])
 heading(2,'反向联动旋转','旋转角度、方向与圈数可控；中央文字保持静止。')
 shape(2,'gearA',2.7,2.75,3,3,gold,'gear6');shape(2,'gearB',5.4,3.4,2.1,2.1,teal,'gear6')
 text(2,'note','同一时间起动\n相反方向转动',8.4,3.5,4,1.8,28)
 apply_motion(d,2,[dict(shape='gearA',type='rotate',degrees=360,duration_ms=4000,repeat_count=2),dict(shape='gearB',type='rotate',degrees=-360,duration_ms=2800,repeat_count=2)])
 heading(3,'多层视差','同向位移，不同速度，形成前后层次。')
 for j,(y,c,dx) in enumerate([(2.7,'294255',.08),(3.65,'3D7786',.16),(4.6,teal,.24)]):
  for k in range(4):shape(3,f'layer{j}-{k}',.8+k*3,y,1.8,.6,c)
 effects=[dict(shape=f'layer{j}-{k}',type='motion',path=[['M',0,0],['L',dx,0]],duration_ms=3500,auto_reverse=True) for j,dx in enumerate([.08,.16,.24]) for k in range(4)]
 apply_motion(d,3,effects)
 heading(4,'曲线路径与同步放大','同一对象同时位移与缩放，运动轨迹使用三次贝塞尔曲线。')
 shape(4,'subject',1.2,4.6,1,1,teal,'ellipse');shape(4,'destination',9.8,5.45,1.9,.04,gold)
 text(4,'target','焦点',10.1,5.7,2,.7,26,gold)
 apply_motion(d,4,[dict(shape='subject',type='motion',path=[['M',0,0],['C',.16,-.22,.45,-.22,.65,-.12]],duration_ms=3500,deceleration=.3),dict(shape='subject',type='scale',scale=[1.8,1.8],duration_ms=3500,deceleration=.3)])
 heading(5,'跨页焦点切换','保留对象身份，在下一页改变位置与大小；用 Morph 完成重排。')
 for j,c in enumerate([gold,teal,'8CA6DC']):
  shape(5,f'!!item{j}',1.1+j*4,3.2,3,2.3,c,'roundRect')
  text(5,f'!!label{j}',f'{j+1:02}',1.4+j*4,3.8,2,.8,40,bg)
 p=d.duplicate_slide(5,after=True);d.set_morph(p,2000)
 d.set_position(p,'!!item0',*inch(.8,4.4,2,1.5));d.set_position(p,'!!label0',*inch(1.0,4.65,1.5,.8))
 d.set_position(p,'!!item1',*inch(3.8,2.6,5.0,3.7));d.set_position(p,'!!label1',*inch(4.2,3.8,2,.8))
 d.set_position(p,'!!item2',*inch(10.1,4.4,2,1.5));d.set_position(p,'!!label2',*inch(10.3,4.65,1.5,.8))
 d.set_text(p,'index','06')
 for p in d.order():d.set_notes(p,'原生可编辑动画示例。进入页面后自动播放；阅读完成后翻页。第5至6页演示跨页Morph。')
 issues=d.verify()
 if issues:raise ValueError(issues)
 path=out/'复杂动画能力示例.pptx';d.save(str(path));return path
if __name__=='__main__':
 parser=argparse.ArgumentParser();parser.add_argument('--out',required=True);args=parser.parse_args();print(build(args.out))

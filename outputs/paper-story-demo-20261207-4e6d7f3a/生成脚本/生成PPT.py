import json, sys, math
sys.dont_write_bytecode=True
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
OUT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(Path.home()/'.codex/skills/scu-academic-ppt/scripts'))
import make_ppt as m
d=json.loads((OUT/'PPT内容源.json').read_text())
P=OUT/'采样式最优运动规划_六部分论述示范.pptx'
m.build(d,OUT,P)
prs=Presentation(P)
GREEN='#54814F'; DARK='#345A37'; TEXT='#26352C'; MUTED='#53645A'; PALE='#EEF3EB'; BLUE='#587080'; RED='#936158'
def txt(slide,text,x,y,w,h,size=19,bold=False,color=TEXT,align=PP_ALIGN.LEFT):
    return m.add_text(slide,text,x,y,w,h,size=size,bold=bold,color=color.lstrip('#'),align=align,margin=0.02,valign=MSO_ANCHOR.MIDDLE)
def rect(slide,x,y,w,h,color=PALE,line=None):
    return m.add_shape(slide,MSO_SHAPE.RECTANGLE,x,y,w,h,fill=color.lstrip('#'),line=line.lstrip('#') if line else None)
def line(slide,x1,y1,x2,y2,color=GREEN,width=2,dash=False):
    sh=slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1),Inches(y1),Inches(x2),Inches(y2));sh.line.color.rgb=m.rgb(color.lstrip('#'));sh.line.width=Pt(width)
    if dash:
        from pptx.enum.dml import MSO_LINE_DASH_STYLE
        sh.line.dash_style=MSO_LINE_DASH_STYLE.DASH
    for effect in sh._element.xpath('.//a:effectRef'): effect.set('idx','0')
    return sh

def dot(slide,x,y,label=None,color=GREEN,r=.055):
    m.add_shape(slide,MSO_SHAPE.OVAL,x-r,y-r,2*r,2*r,fill=color.lstrip('#'))
    if label: txt(slide,label,x-.23,y-.43,1.15 if len(label)>2 else .6,.35,size=16,bold=True,color=color)
def picture(slide,file,x,y,w,h):
    im=Image.open(file);iw,ih=im.size;scale=min(w/iw,h/ih);dw,dh=iw*scale,ih*scale
    slide.shapes.add_picture(str(file),Inches(x+(w-dw)/2),Inches(y+(h-dh)/2),width=Inches(dw),height=Inches(dh))
def clear_body(slide):
    for sh in list(slide.shapes):
        if sh.top/Inches(1)>=2.4 and sh.name!='style:summary':
            el=sh._element;el.getparent().remove(el)
def callout(slide,label,body,x,y,w,h):
    txt(slide,label,x,y,w,.38,size=20,bold=True,color=DARK)
    txt(slide,body,x,y+.47,w,h-.47,size=18,color=MUTED)
# Cover attribution, kept legible and editable.
cover=prs.slides[0]
txt(cover,'Sampling-based Algorithms for Optimal Motion Planning',1.1,4.32,11.1,.55,size=22,align=PP_ALIGN.CENTER)
txt(cover,'Sertac Karaman · Emilio Frazzoli',1.1,5.05,11.1,.4,size=19,align=PP_ALIGN.CENTER)
txt(cover,'arXiv:1105.1186v1 · 2011-05-05',1.1,5.58,11.1,.4,size=18,color=MUTED,align=PP_ALIGN.CENTER)
txt(cover,'论文梳理示范 · 依据原文理论与实验结果',1.1,6.2,11.1,.4,size=18,color=MUTED,align=PP_ALIGN.CENTER)
flat=[sp for sec in d['sections'] for sp in sec['slides']]
for i,spec in enumerate(flat,1):
    slide=prs.slides[i]; c=spec.get('custom_body')
    if not c:continue
    clear_body(slide);kind=c['kind']
    if kind=='background':
        # Two feasible routes around the same obstacle; no fake measured result.
        rect(slide,.9,2.67,5.45,3.25,'#F6F8F5')
        rect(slide,3.0,3.55,1.5,1.1,'#CBD3C6')
        txt(slide,'障碍',3.35,3.91,.8,.35,size=17,color=MUTED)
        s=(1.55,4.15);t=(5.72,4.15)
        p1=[s,(2.0,2.98),(5.2,2.98),t];p2=[s,(2.68,4.98),(4.85,4.98),t]
        for pts,col in [(p1,RED),(p2,GREEN)]:
            for a,b in zip(pts,pts[1:]):line(slide,*a,*b,color=col,width=3)
        dot(slide,*s,'起点',r=.08);dot(slide,*t,'目标',r=.08)
        txt(slide,'两条路线都可行，绕行程度却不同',1.15,5.46,4.95,.37,size=18,align=PP_ALIGN.CENTER)
        callout(slide,'研究对象','在无碰撞路径中，以路径长度等代价衡量质量。',6.9,2.82,5.35,1.22)
        callout(slide,'现实矛盾','找到第一条可行路径后，新增计算还应带来路径质量改善。',6.9,4.26,5.35,1.25)
        txt(slide,'左图为机制示意；依据原文 §2 的路径规划问题定义。',6.9,5.78,5.35,.4,size=16,color=MUTED)
    elif kind=='questions':
        txt(slide,'同一个问题，分别落在三种数据结构上',.85,2.55,11.7,.5,size=22,bold=True,color=DARK)
        qs=[('P1 · PRM*','批量路网','近邻规模怎样随样本数变化，才能兼顾路径质量与构图代价？'),('P2 · RRG','增量图','逐步加入样本时，怎样保留通往更低代价路径的连接？'),('P3 · RRT*','增量树','保持一个父节点的树结构时，怎样更新已有路径代价？')]
        for j,(id,label,q) in enumerate(qs):
            x=.85+j*4.02;rect(slide,x,3.32,3.82,2.37)
            txt(slide,id,x+.2,3.52,3.42,.4,size=21,bold=True,color=DARK)
            txt(slide,label,x+.2,4.02,3.42,.35,size=18,color=MUTED)
            txt(slide,q,x+.2,4.5,3.42,1.0,size=19)
    elif kind=='goal':
        rect(slide,.83,2.51,11.67,1.38)
        txt(slide,'总体研究目标',1.03,2.62,2.1,.36,size=20,bold=True,color=DARK)
        txt(slide,c['goal'],1.03,3.05,11.23,.7,size=21,bold=True,color=DARK)
        for j,b in enumerate(c['branches']):
            x=.85+j*4.02
            txt(slide,b['id'],x,4.26,3.78,.43,size=21,bold=True,color=DARK)
            txt(slide,b['text'],x,4.87,3.72,1.0,size=19)
        line(slide,4.75,4.3,4.75,5.95,color='#D9E1D5',width=1)
        line(slide,8.77,4.3,8.77,5.95,color='#D9E1D5',width=1)
    elif kind=='radius':
        txt(slide,'rₙ ∝ (log n / n)^(1/d)',.9,2.65,6.1,.85,size=30,bold=True,color=DARK)
        txt(slide,'n：样本数    d：维度\n比例系数须满足理论阈值',.95,3.65,5.8,.85,size=20,color=MUTED)
        txt(slide,'半径逐渐收缩，预期近邻规模仍约为 log n。',.95,4.87,5.65,.95,size=20)
        for x,r,label in [(8.17,.9,'较少样本'),(11.2,.58,'更多样本')]:
            m.add_shape(slide,MSO_SHAPE.OVAL,x-r,3.9-r,2*r,2*r,fill='F1F5EF',line='54814F');dot(slide,x,3.9,r=.07)
            for dx,dy in [(-.34,.18),(.25,.3),(.15,-.28),(-.2,-.3)]:dot(slide,x+dx,y=3.9+dy,color=BLUE,r=.035)
            txt(slide,label,x-1.1,5.03,2.2,.4,size=18,align=PP_ALIGN.CENTER)
        txt(slide,'邻域示意，不表示实际采样密度',7.1,5.72,5.25,.4,size=16,color=MUTED,align=PP_ALIGN.CENTER)
    elif kind=='prm':
        # Native editable flow, with explicit input/output and mechanism.
        steps=[('批量采样','输入：自由空间与起终点\n输出：候选节点'),('近邻连边','按 rₙ 或相应规则找近邻\n碰撞检测筛除不可行边'),('路径查询','在路网中求低代价路径\n输出：当前最佳路径')]
        for j,(head,body) in enumerate(steps):
            x=.87+j*4.0;rect(slide,x,2.9,3.67,1.9);txt(slide,head,x+.18,3.1,3.3,.4,size=21,bold=True,color=DARK);txt(slide,body,x+.18,3.72,3.3,.8,size=18)
            if j<2:txt(slide,'→',x+3.68,3.55,.32,.5,size=24,color=GREEN)
        txt(slide,'为何可能有效',.95,5.15,2.45,.43,size=20,bold=True,color=DARK)
        txt(slide,'连接尺度随样本变化：保持覆盖低代价路径所需的局部连接，同时控制不必要的边。',3.53,5.05,8.55,1.05,size=20)
    elif kind=='rrg':
        coords=[(1.2,4.8),(2.2,3.3),(3.25,4.3),(4.6,3.2),(5.55,4.65)]
        for a,b in [(0,1),(0,2),(1,2),(1,3),(2,3),(2,4),(3,4)]:line(slide,*coords[a],*coords[b],color='#AAB8AA',width=2)
        for p in coords:dot(slide,*p,r=.06)
        new=(3.75,5.15)
        for k in [0,2,4]:line(slide,*new,*coords[k],color=GREEN,width=3)
        dot(slide,*new,'新节点',color=GREEN,r=.09)
        txt(slide,'增量图保留多条候选连接',.95,5.76,5.3,.4,size=18,align=PP_ALIGN.CENTER)
        callout(slide,'扩展空间','新样本通过可行扩展加入图中。',6.75,2.67,5.55,1.0)
        callout(slide,'保留改进机会','除扩展边外，加入满足条件的近邻边，使路径查询有更多候选连接。',6.75,3.89,5.55,1.4)
        txt(slide,'左图为机制示意；理论结果见定理 36。',6.75,5.73,5.55,.4,size=16,color=MUTED)
    elif kind=='rewire':
        txt(slide,'选父：在可行近邻中最小化“到达代价＋连接代价”；重连：若经 X 到 V 更便宜，则更新父边。',.94,2.46,11.5,.64,size=18,color=MUTED)
        for j,label in enumerate(['更新前','通过新节点重连后']):
            x=.9+j*6.05;txt(slide,label,x,3.15,5.65,.42,size=21,bold=True,color=DARK)
            pts={'S':(x+.45,5.12),'A':(x+1.35,3.81),'V':(x+4.05,4.25),'X':(x+3.15,4.69)}
            line(slide,*pts['S'],*pts['A'],color='#A6B3A6')
            if j==0:
                line(slide,*pts['A'],*pts['V'],color=RED,width=3);line(slide,*pts['S'],*pts['X'],color=GREEN,width=2)
            else:
                line(slide,*pts['A'],*pts['V'],color='#C5CDC1',dash=True);line(slide,*pts['S'],*pts['X'],color=GREEN,width=3);line(slide,*pts['X'],*pts['V'],color=GREEN,width=3)
            for k,p in pts.items():dot(slide,*p,k,color=GREEN if k in ['S','X'] else BLUE,r=.07)
            txt(slide,'到达 V：'+(c['old_cost'] if j==0 else c['new_cost']),x,5.47,5.65,.42,size=20,bold=True,color=RED if j==0 else DARK)
        txt(slide,'机制示意（非实测）：S(0,0)、A(1,3)、V(4,2)、X(3,1)；更新 V 后还须将代价变化传播到后代。',.94,5.99,11.45,.35,size=16,color=MUTED)
    elif kind=='prm_result':
        picture(slide,OUT/c['image'],.82,2.45,4.45,3.95)
        callout(slide,'对照条件','无障碍示例；固定 k 近邻 sPRM 为蓝，PRM* 为红；最优代价归一化为 1。',5.75,2.55,6.52,1.22)
        callout(slide,'结果意味着什么','PRM* 曲线更接近 1；多种固定 k 曲线仍有差距，显示连接规则影响有限预算下的路径质量。',5.75,3.95,6.52,1.36)
        txt(slide,'边界：曲线不能替代极限证明；不同曲线因查询内存上限而停止，不能直接推出耗时优势。',5.75,5.62,6.52,.98,size=18,color=MUTED)
        txt(slide,'来源：Karaman & Frazzoli，2011，图 10；查询阶段超过约 4 GB 内存时停止。',.93,6.79,11.5,.37,size=16,color=MUTED)
    elif kind=='rrt_result':
        for j,img in enumerate(c['images']):
            x=.84+j*6.05;txt(slide,'平均最佳路径代价' if j==0 else '跨 500 次运行的方差',x,2.47,5.7,.4,size=20,bold=True,color=DARK)
            picture(slide,OUT/img,x,3.0,5.73,2.35)
        txt(slide,'RRT 红 · RRT* 蓝 · 最优值黑虚线；每次 20,000 迭代，重复 500 次（原文图 13）。',.96,5.48,11.5,.4,size=17,color=MUTED)
        txt(slide,'该场景下，RRT* 的平均代价更接近最优，跨次波动也下降；支持持续计算带来质量与稳定性改善。',.96,6.02,11.5,.64,size=20,bold=True,color=DARK)
        txt(slide,'同迭代数不等于同耗时；运行时间另见图 18–19。本页为原文结果解读。',.96,6.83,11.5,.35,size=16,color=MUTED)
next(sh for sh in prs.slides[11].shapes if sh.name=='content:table').top=Inches(d['sections'][5]['slides'][1]['table_top'])
txt(prs.slides[11],d['sections'][5]['slides'][1]['complexity_note'],.94,5.95,11.45,.35,size=17,color=MUTED)
# Add concise source attribution to standard conceptual pages where useful, within the body.
# Content source and native bodies intentionally share the same claims; all diagrams are editable.
from pptx.oxml.xmlchemy import OxmlElement

def write_notes(slide, notes):
    tf=slide.notes_slide.notes_text_frame;tf.clear();first=True
    def paragraph(text='',heading=False,bullet=False):
        nonlocal first
        p=tf.paragraphs[0] if first else tf.add_paragraph();first=False;p.text=text
        for r in p.runs:r.font.bold=heading;r.font.size=Pt(12)
        if bullet:
            pp=p._p.get_or_add_pPr();bu=OxmlElement('a:buChar');bu.set('char','•');pp.append(bu)
        return p
    if notes.get('cues'):
        paragraph('Notes',heading=True)
        for c in notes['cues']:paragraph(c,bullet=True)
        paragraph();paragraph()
    paragraph('Sources',heading=True)
    for s in notes.get('sources',[]):paragraph(s,bullet=True)
write_notes(prs.slides[0],d['cover_notes'])
for slide,spec in zip(list(prs.slides)[1:-1],flat):write_notes(slide,spec['speaker_notes'])
write_notes(prs.slides[-1],{'sources':[d['source']['url']]})

prs.save(P)
print(P)

"""Piezas de formato para armar diapositivas sobre una plantilla .pptx propia."""
from pptx import Presentation
from pptx.util import Inches as I, Pt
from pptx.dml.color import RGBColor as C
from pptx.enum.shapes import MSO_SHAPE as M
from pptx.enum.text import PP_ALIGN as A, MSO_ANCHOR as V
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.oxml.ns import qn
NAVY,GOLD,ICE,BLUE,CREAM,TXT,W=[C.from_string(x) for x in('1B3A5C','F5B83D','F3F7FC','DBE8FC','FFF1D6','263238','FFFFFF')]


def abrir(plantilla, conservar):
    """Abre la plantilla y deja solo las diapositivas indicadas (desde 0), en ese orden."""
    p = Presentation(plantilla)
    sl = list(p.slides)
    ids = p.slides._sldIdLst
    el = list(ids)
    for i, e in enumerate(el):
        ids.remove(e)
        if i not in conservar:
            p.part.drop_rel(e.get(qn('r:id')))
    for i in conservar:
        ids.append(el[i])
    for x in p.part._element.findall('.//{*}ext'):  # secciones de diapositivas borradas
        if any(c.tag.endswith('sectionLst') for c in x):
            x.getparent().remove(x)
    return p, [sl[i] for i in conservar]


def clean(s,t,sub):
    for h in list(s.shapes)[4:]: h._element.getparent().remove(h._element)
    for k in s._element.findall(qn('p:timing')): s._element.remove(k)
    from lxml import etree
    xml=etree.tostring(s._element).decode()
    for r in list(s.part.rels):
        if 'slideLayout' not in s.part.rels[r].reltype and '"%s"'%r not in xml: s.part.drop_rel(r)
    q=s.shapes[3].text_frame.paragraphs
    for par,tx,z in((q[0],t,26),(q[1],'— %s —'%sub,12)):
        par.runs[0].text=tx; par.runs[0].font.size=Pt(z)
        for r in par.runs[1:]: r._r.getparent().remove(r._r)
def par(tf,first,runs,al=A.LEFT,aft=3):
    q=tf.paragraphs[0] if first else tf.add_paragraph(); q.alignment=al; q.space_after=Pt(aft)
    for t,z,b,c in runs:
        r=q.add_run(); r.text=t; r.font.size=Pt(z); r.font.bold=b; r.font.name='Arial'; r.font.color.rgb=c
def box(s,x,y,w,h,name,fill=None,line=None,shape=M.ROUNDED_RECTANGLE,adj=.1,paras=(),al=A.LEFT,anc=V.MIDDLE,m=.14,aft=3,ml=None):
    if fill is None and line is None: b=s.shapes.add_textbox(I(x),I(y),I(w),I(h))
    else:
        b=s.shapes.add_shape(shape,I(x),I(y),I(w),I(h)); b.shadow.inherit=False
        if shape==M.ROUNDED_RECTANGLE: b.adjustments[0]=adj
        b.fill.solid(); b.fill.fore_color.rgb=fill or W
        if line: b.line.color.rgb=line; b.line.width=Pt(1.5)
        else: b.line.fill.background()
    b.name=name; tf=b.text_frame; tf.word_wrap=True; tf.vertical_anchor=anc
    tf.margin_left=I(ml or m); tf.margin_right=I(m); tf.margin_top=tf.margin_bottom=I(.04)
    for i,r in enumerate(paras): par(tf,i==0,r,al,aft)
    return b
def bar(s,x,y,w,t,icono='●'):
    box(s,x+.05,y,w-.05,.46,'Encabezado '+t,NAVY,adj=.5,paras=[[(t,15,True,W)]],ml=.66)
    box(s,x,y-.07,.6,.6,'Icono '+t,GOLD,shape=M.OVAL,paras=[[(icono,18,False,NAVY)]],al=A.CENTER,m=.05,aft=0)
def titular(s,t): box(s,.3,1.47,12.75,.74,'Titular',CREAM,adj=.25,paras=[[(t,16,True,NAVY)]],m=.25)
def num(s,x,y,n,gold=False,d=.5): box(s,x,y,d,d,'Numero %s'%n,GOLD if gold else NAVY,shape=M.OVAL,paras=[[(str(n),14,True,NAVY if gold else W)]],al=A.CENTER,m=.02,aft=0)

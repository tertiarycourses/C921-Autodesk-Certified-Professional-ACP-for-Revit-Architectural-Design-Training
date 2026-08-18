#!/usr/bin/env python3
"""Generate the Gemini Agent ADK course slide deck (all-white Tertiary house style).

Design helpers are the same set used by the tertiary-course-slides skill that
produced the n8n reference deck (cover, section, content, two_col, cards3,
big_statement, step_slide, test_slide, brk). Content is driven entirely by
course_data.py + data_domainN.py so the deck stays 100% aligned with the LP,
LG and labs.
"""
import os, sys, copy, re
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.chart.data import ChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.oxml.ns import qn
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import course_data as C
from data_domain1 import DOMAIN1
from data_domain2 import DOMAIN2
from data_domain3 import DOMAIN3
from data_domain4 import DOMAIN4
ACTIVITIES = DOMAIN1 + DOMAIN2 + DOMAIN3 + DOMAIN4

def _find_repo(start):
    """Locate the course repo (a dir containing both courseware/ and labs/).
    Env COURSE_REPO overrides. Keeps the build working wherever the skill lives."""
    env = os.environ.get("COURSE_REPO")
    if env and os.path.isdir(env):
        return env
    d = start
    for _ in range(8):
        d = os.path.dirname(d)
        if os.path.isdir(os.path.join(d, "courseware")) and os.path.isdir(os.path.join(d, "labs")):
            return d
    return os.path.dirname(os.path.dirname(HERE))
REPO = _find_repo(HERE)
ASSETS = os.path.join(os.path.dirname(HERE), "assets")   # co-located with the skill

# ---------------- palette (matches reference) ----------------
BLUE=RGBColor(0x1F,0x6F,0xEB); TEAL=RGBColor(0x10,0xB9,0x81); AMBER=RGBColor(0xF5,0x9E,0x0B)
INK=RGBColor(0x16,0x1B,0x26); GREY=RGBColor(0x5B,0x63,0x72); LIGHT=RGBColor(0xF5,0xF8,0xFC)
WHITE=RGBColor(0xFF,0xFF,0xFF); LINE=RGBColor(0xE2,0xE8,0xF0); VIOLET=RGBColor(0x7C,0x3A,0xED)

prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
SW,SH=prs.slide_width,prs.slide_height
BLANK=prs.slide_layouts[6]

def slide(): return prs.slides.add_slide(BLANK)
def rect(s,x,y,w,h,color,line=None):
    sp=s.shapes.add_shape(1,x,y,w,h); sp.fill.solid(); sp.fill.fore_color.rgb=color
    if line is None: sp.line.fill.background()
    else: sp.line.color.rgb=line; sp.line.width=Pt(1)
    sp.shadow.inherit=False; return sp
def oval(s,x,y,w,h,color):
    sp=s.shapes.add_shape(9,x,y,w,h); sp.fill.solid(); sp.fill.fore_color.rgb=color
    sp.line.fill.background(); sp.shadow.inherit=False; return sp
def txt(s,x,y,w,h,runs,align=PP_ALIGN.LEFT,anchor=MSO_ANCHOR.TOP,space=4):
    tb=s.shapes.add_textbox(x,y,w,h); tf=tb.text_frame; tf.word_wrap=True; tf.vertical_anchor=anchor
    for i,line in enumerate(runs):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment=align; p.space_after=Pt(space)
        for t,sz,col,bold in line:
            r=p.add_run(); r.text=t; r.font.size=Pt(sz); r.font.bold=bold
            r.font.color.rgb=col; r.font.name="Arial"
    return tb
def bullets(s,x,y,w,h,items,size=18,color=INK,gap=10,mcolor=BLUE):
    tb=s.shapes.add_textbox(x,y,w,h); tf=tb.text_frame; tf.word_wrap=True
    for i,it in enumerate(items):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.space_after=Pt(gap)
        lvl=it[1] if isinstance(it,tuple) else 0
        text=it[0] if isinstance(it,tuple) else it
        r=p.add_run(); r.text=("•  " if lvl==0 else "–  ")+text
        r.font.size=Pt(size if lvl==0 else size-2); r.font.color.rgb=color if lvl==0 else GREY
        r.font.name="Arial"; r.font.bold=(lvl==0 and isinstance(it,tuple) and len(it)>2 and it[2])
    return tb

# ---------------- motion: restrained transitions + build animation ----------------
# House rule: ONE transition family for the whole deck (morph is unavailable in the
# OOXML PowerPoint 2010 transition set that python-pptx can emit, so we use a short
# push/fade pair). Content slides fade; section dividers push. Nothing else moves.
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"

def _transition(s, kind="fade", speed="med"):
    """Attach a restrained slide transition. kind: fade | push | wipe."""
    sld = s._element
    for old in sld.findall(qn("p:transition")):
        sld.remove(old)
    tr = etree.SubElement(sld, qn("p:transition"))
    tr.set("spd", speed)
    tr.set("advClick", "1")
    if kind == "fade":
        etree.SubElement(tr, qn("p:fade"))
    elif kind == "push":
        el = etree.SubElement(tr, qn("p:push")); el.set("dir", "l")
    elif kind == "wipe":
        el = etree.SubElement(tr, qn("p:wipe")); el.set("dir", "r")
    # keep the transition last in the slide element (schema order)
    sld.append(tr)
    return tr

# Appear-on-click build for a list of shape ids — used ONLY on process maps so the
# trainer can reveal one stage at a time. No spins, no flying, no sound.
_TIMING = """<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
<p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">
<p:childTnLst>{pars}</p:childTnLst></p:cTn>
<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"""

_PAR = """<p:par><p:cTn id="{i0}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
<p:childTnLst><p:par><p:cTn id="{i1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>
<p:childTnLst><p:par><p:cTn id="{i2}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="{nt}">
<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:set><p:cBhvr><p:cTn id="{i3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
</p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>
<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{i4}" dur="400"/>
<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>
</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"""

def _build_on_click(s, spids):
    """Fade each shape id in on click, in order. Used sparingly (process maps)."""
    if not spids:
        return
    pars, nid = [], 10
    for k, spid in enumerate(spids):
        pars.append(_PAR.format(i0=nid, i1=nid+1, i2=nid+2, i3=nid+3, i4=nid+4,
                                spid=spid, nt="clickEffect" if k == 0 else "afterEffect"))
        nid += 10
    sld = s._element
    for old in sld.findall(qn("p:timing")):
        sld.remove(old)
    sld.append(etree.fromstring(_TIMING.format(pars="".join(pars))))

def connector(s, x1, y1, x2, y2, color, width=Pt(2.0), arrow=True):
    """A REAL PowerPoint connector line (not a typed arrow glyph)."""
    cx, cy = min(x1, x2), min(y1, y2)
    cn = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2)
    cn.line.color.rgb = color; cn.line.width = width
    ln = cn.line._get_or_add_ln()
    if arrow:
        tail = etree.SubElement(ln, qn("a:tailEnd"))
        tail.set("type", "triangle"); tail.set("w", "med"); tail.set("len", "med")
    return cn

def chevron(s, x, y, w, h, color):
    """A staged chevron shape — the real CHEVRON autoshape, not a text glyph."""
    sp = s.shapes.add_shape(MSO_SHAPE.CHEVRON, x, y, w, h)
    sp.fill.solid(); sp.fill.fore_color.rgb = color
    sp.line.fill.background(); sp.shadow.inherit = False
    return sp

def roundrect(s, x, y, w, h, color, line=None, adj=0.10):
    sp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    sp.fill.solid(); sp.fill.fore_color.rgb = color
    if line is None: sp.line.fill.background()
    else: sp.line.color.rgb = line; sp.line.width = Pt(1.25)
    sp.shadow.inherit = False
    try: sp.adjustments[0] = adj
    except Exception: pass
    return sp

def diamond(s, x, y, w, h, color, line=None):
    sp = s.shapes.add_shape(MSO_SHAPE.DIAMOND, x, y, w, h)
    sp.fill.solid(); sp.fill.fore_color.rgb = color
    if line is None: sp.line.fill.background()
    else: sp.line.color.rgb = line; sp.line.width = Pt(1.25)
    sp.shadow.inherit = False
    return sp

def label_in(sp, text, size, color, bold=True):
    """Put centred text inside an autoshape."""
    tf = sp.text_frame; tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = text
    r.font.size = Pt(size); r.font.bold = bold
    r.font.color.rgb = color; r.font.name = "Arial"
    return sp

PAGE={"n":1}   # the cover is slide 1 and carries no number, so numbering starts at 2
def footer(s):
    PAGE["n"]+=1
    txt(s,Inches(0.4),Inches(7.05),Inches(7.5),Inches(0.35),
        [[(f"{C.SHORT_TITLE}  ·  {C.COURSE_CODE}",9,GREY,False)]])
    txt(s,Inches(5.0),Inches(7.05),Inches(3.3),Inches(0.35),
        [[("© 2026 Tertiary Infotech Academy Pte Ltd",9,GREY,False)]],align=PP_ALIGN.CENTER)
    txt(s,Inches(12.4),Inches(7.05),Inches(0.6),Inches(0.35),
        [[(str(PAGE["n"]),9,GREY,False)]],align=PP_ALIGN.RIGHT)
def _ellipsis(text,limit):
    """Truncate on a WORD boundary with an ellipsis — never slice mid-word."""
    t=" ".join(str(text).split())
    if len(t)<=limit: return t
    cut=t[:limit]
    sp=cut.rfind(" ")
    if sp>limit*0.55: cut=cut[:sp]
    return cut.rstrip(" ,.;:-—(") + "…"

def _short_cmd(cmd,limit=30):
    """Shorten a shell command for a caption. Paths/URLs have no spaces, so a
    word-boundary ellipsis cuts them mid-token — drop the runner prefix and keep the
    meaningful tail (the script/target) instead."""
    c=" ".join(str(cmd).split())
    for pre in ("uv run python ","uv run ","python3 ","python ","bash ","sh "):
        if c.startswith(pre): c=c[len(pre):]; break
    if len(c)<=limit: return c
    parts=c.split(" ")
    head=parts[0]
    rest=" ".join(parts[1:]).strip()
    if rest:
        # a URL argument → keep the verb and the host, drop the path
        m=re.match(r'https?://([^/\s]+)',rest)
        if m:
            for cand in (f"{head} {m.group(1)}/…", f"{head} {m.group(1)}"):
                if len(cand)<=limit: return cand
        # "git clone …/repo" — keep the verb plus the final path segment
        tail=rest.rstrip("/").split("/")[-1]
        cand=f"{head} …/{tail}" if "/" in rest else f"{head} {tail}"
        if len(cand)<=limit: return cand
        if len(head)+2<=limit: return _ellipsis(head,limit-2)+" …"
    if "/" in c:                   # a bare path → keep the last segment
        tail=c.rstrip("/").split("/")[-1]
        if len(tail)+2<=limit: return "…/"+tail
    return _ellipsis(c,limit)

def _fit_title(title,size=29):
    """Shrink long titles so they never wrap into the hairline rule below."""
    n=len(title)
    if n<=52: return size
    if n<=66: return 25
    if n<=82: return 22
    return 20

def head(s,title,kicker=None,kcolor=BLUE):
    rect(s,0,0,SW,SH,WHITE); rect(s,0,0,Inches(0.28),Inches(1.55),kcolor)
    if kicker: txt(s,Inches(0.85),Inches(0.5),Inches(11.6),Inches(0.4),[[(kicker,14,kcolor,True)]])
    txt(s,Inches(0.85),Inches(0.88),Inches(11.9),Inches(0.78),
        [[(title,_fit_title(title),INK,True)]],anchor=MSO_ANCHOR.MIDDLE)
    rect(s,Inches(0.85),Inches(1.7),Inches(11.63),Inches(0.02),LINE)
    return s
def _logo(name):
    p=os.path.join(ASSETS,name)
    return p if os.path.exists(p) else None

# ---------------- slide templates ----------------
def cover():
    s=slide(); rect(s,0,0,SW,SH,WHITE)
    rect(s,0,0,SW,Inches(0.22),BLUE); rect(s,0,Inches(7.28),SW,Inches(0.22),TEAL)
    org=_logo("tertiary-infotech-logo.png")
    if org: s.shapes.add_picture(org,Inches(0.85),Inches(0.7),height=Inches(1.05))
    # course badge (top-right) — Gemini Agent ADK badge, else text fallback
    badge=_logo("gemini-adk-badge.png")
    if badge:
        s.shapes.add_picture(badge,Inches(10.35),Inches(0.6),width=Inches(2.2))
    else:
        rect(s,Inches(10.75),Inches(0.66),Inches(1.85),Inches(1.12),BLUE)
        txt(s,Inches(10.75),Inches(0.78),Inches(1.85),Inches(0.52),[[("GEMINI",20,WHITE,True)]],align=PP_ALIGN.CENTER)
        txt(s,Inches(10.75),Inches(1.32),Inches(1.85),Inches(0.4),[[("AGENT ADK",10,WHITE,True)]],align=PP_ALIGN.CENTER)
    txt(s,Inches(0.9),Inches(2.3),Inches(12),Inches(0.6),[[("COURSE SLIDES  ·  WSQ",16,BLUE,True)]])
    txt(s,Inches(0.9),Inches(2.85),Inches(12.0),Inches(1.9),[[(C.TITLE,40,INK,True)]])
    rect(s,Inches(0.92),Inches(4.75),Inches(2.4),Inches(0.06),TEAL)
    txt(s,Inches(0.9),Inches(5.05),Inches(12),Inches(1.4),
        [[(f"WSQ Course Code: {C.COURSE_CODE}",16,GREY,False)],
         [("Conducted by Tertiary Infotech Academy Pte Ltd  ·  UEN 201200696W",14,GREY,False)]],space=6)
    txt(s,Inches(0.9),Inches(6.5),Inches(12),Inches(0.4),[[(f"Version {C.VERSION}  ·  {C.VERSION_DATE}",12,GREY,False)]])
    txt(s,Inches(0.9),Inches(6.85),Inches(12),Inches(0.34),[[("© 2026 Tertiary Infotech Academy Pte Ltd. All rights reserved.  ·  www.tertiarycourses.com.sg",10,GREY,False)]])

def section(kicker,title,n,sub=""):
    s=slide(); rect(s,0,0,SW,SH,WHITE); rect(s,0,0,Inches(0.28),SH,BLUE)
    rect(s,Inches(0.85),Inches(2.5),Inches(0.14),Inches(2.0),TEAL)
    txt(s,Inches(1.25),Inches(2.55),Inches(11),Inches(0.6),[[(kicker,18,BLUE,True)]])
    txt(s,Inches(1.25),Inches(3.0),Inches(11.4),Inches(1.6),[[(title,40,INK,True)]])
    if sub: txt(s,Inches(1.27),Inches(4.55),Inches(11),Inches(0.8),[[(sub,16,GREY,False)]])
    txt(s,Inches(10.0),Inches(0.7),Inches(2.8),Inches(1.6),[[(n,72,RGBColor(0xE2,0xE8,0xF0),True)]],align=PP_ALIGN.RIGHT)
    footer(s)
def content(title,items,kicker=None,size=20):
    s=head(slide(),title,kicker); bullets(s,Inches(0.85),Inches(1.95),Inches(11.6),Inches(4.9),items,size=size); footer(s); return s
def two_col(title,left,right,kicker=None,lhead="",rhead=""):
    s=head(slide(),title,kicker)
    rect(s,Inches(0.85),Inches(1.95),Inches(5.7),Inches(4.7),LIGHT); rect(s,Inches(6.95),Inches(1.95),Inches(5.55),Inches(4.7),LIGHT)
    if lhead: txt(s,Inches(1.1),Inches(2.15),Inches(5.2),Inches(0.4),[[(lhead,16,BLUE,True)]])
    if rhead: txt(s,Inches(7.2),Inches(2.15),Inches(5.0),Inches(0.4),[[(rhead,16,TEAL,True)]])
    bullets(s,Inches(1.1),Inches(2.7),Inches(5.2),Inches(3.8),left,size=16)
    bullets(s,Inches(7.2),Inches(2.7),Inches(5.05),Inches(3.8),right,size=16,mcolor=TEAL); footer(s); return s
def cards3(title,cards,kicker):
    s=head(slide(),title,kicker); xs=[Inches(0.85),Inches(5.0),Inches(9.15)]
    for i,c in enumerate(cards[:3]):
        x=xs[i]; col=c[0]
        rect(s,x,Inches(1.95),Inches(3.65),Inches(4.7),LIGHT); rect(s,x,Inches(1.95),Inches(3.65),Inches(0.12),col)
        txt(s,x+Inches(0.25),Inches(2.2),Inches(3.2),Inches(0.6),[[(c[1],19,col,True)]])
        bullets(s,x+Inches(0.25),Inches(2.95),Inches(3.2),Inches(3.4),c[2],size=14,mcolor=col,gap=9)
    footer(s); return s
def big_statement(line1,line2,kicker,color=BLUE):
    s=slide(); rect(s,0,0,SW,SH,WHITE); rect(s,0,0,Inches(0.28),SH,color)
    txt(s,Inches(1.1),Inches(2.2),Inches(11),Inches(0.5),[[(kicker,16,color,True)]])
    txt(s,Inches(1.1),Inches(2.8),Inches(11.3),Inches(2.4),[[(line1,38,INK,True)]])
    if line2: txt(s,Inches(1.12),Inches(4.9),Inches(11),Inches(1.2),[[(line2,20,GREY,False)]])
    footer(s); return s
import math
PALETTE=[BLUE,TEAL,VIOLET,AMBER]
def tile_grid(title,items,kicker=None,cols=2,size=15,icons=None,accent=BLUE):
    """Grid of light panels, each with a coloured icon/number badge + text.
    items: list of strings (or (title,caption) tuples). Much richer than a bullet list."""
    s=head(slide(),title,kicker,kcolor=accent)
    n=len(items); rows=math.ceil(n/cols)
    X0=Inches(0.85); Y0=Inches(1.95); TOTW=Inches(11.63); AREAH=Inches(4.78)
    gx=Inches(0.3); gy=Inches(0.26)
    cw=int((TOTW-gx*(cols-1))/cols); ch=int((AREAH-gy*(rows-1))/rows)
    bd=Inches(0.6)
    for i,it in enumerate(items):
        r=i//cols; c=i%cols
        x=int(X0+(cw+gx)*c); y=int(Y0+(ch+gy)*r); col=PALETTE[i%len(PALETTE)]
        rect(s,x,y,cw,ch,LIGHT); rect(s,x,y,Inches(0.1),ch,col)
        oval(s,x+Inches(0.28),int(y+ch/2-bd/2),bd,bd,col)
        ic=icons[i] if icons else str(i+1)
        txt(s,x+Inches(0.28),int(y+ch/2-bd/2),bd,bd,[[(ic,19,WHITE,True)]],align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE)
        tx=x+Inches(1.08); tw=cw-Inches(1.32)
        if isinstance(it,tuple):
            txt(s,tx,int(y+Inches(0.14)),tw,int(ch-Inches(0.2)),
                [[(it[0],size+2,INK,True)],[(it[1],size-2,GREY,False)]],anchor=MSO_ANCHOR.MIDDLE,space=3)
        else:
            txt(s,tx,int(y+Inches(0.1)),tw,int(ch-Inches(0.16)),[[(it,size,INK,False)]],anchor=MSO_ANCHOR.MIDDLE)
    footer(s); return s
def flow_h(title,steps,kicker=None,color=BLUE):
    """Horizontal numbered flow: coloured chips connected by chevrons."""
    s=head(slide(),title,kicker,kcolor=color)
    n=len(steps); X0=Inches(0.85); TOTW=Inches(11.63); gap=Inches(0.34)
    cw=int((TOTW-gap*(n-1))/n); y=Inches(2.55); ch=Inches(3.15); bd=Inches(0.82)
    for i,st in enumerate(steps):
        x=int(X0+(cw+gap)*i)
        rect(s,x,y,cw,ch,LIGHT); rect(s,x,y,cw,Inches(0.1),color)
        oval(s,int(x+cw/2-bd/2),int(y+Inches(0.42)),bd,bd,color)
        txt(s,int(x+cw/2-bd/2),int(y+Inches(0.42)),bd,bd,[[(str(i+1),30,WHITE,True)]],align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE)
        txt(s,x+Inches(0.16),int(y+Inches(1.55)),cw-Inches(0.32),int(ch-Inches(1.7)),[[(st,14,INK,False)]],align=PP_ALIGN.CENTER)
        if i<n-1:
            txt(s,int(x+cw-Inches(0.04)),int(y+ch/2-Inches(0.3)),int(gap+Inches(0.08)),Inches(0.6),
                [[("▶",15,color,True)]],align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE)
    footer(s); return s
def process_map(title,stages,kicker=None,color=BLUE,synthesis=None,animate=True):
    """STAGED PROCESS MAP — real rounded-rect stages joined by real connectors with
    arrowheads, each stage numbered, optional synthesis band. stages: list of
    (label, detail). This replaces flow_h wherever a genuine process is taught."""
    s=head(slide(),title,kicker,kcolor=color)
    n=len(stages); X0=Inches(0.85); TOTW=Inches(11.63)
    gap=Inches(0.42); cw=int((TOTW-gap*(n-1))/n)
    y=Inches(2.35); ch=Inches(2.35) if synthesis else Inches(3.0)
    spids=[]
    for i,st in enumerate(stages):
        lbl,detail=(st if isinstance(st,tuple) else (st,""))
        x=int(X0+(cw+gap)*i)
        box=roundrect(s,x,y,cw,ch,LIGHT,line=LINE)
        rect(s,x,y,cw,Inches(0.11),color)
        bd=Inches(0.62)
        oval(s,int(x+cw/2-bd/2),int(y+Inches(0.34)),bd,bd,color)
        txt(s,int(x+cw/2-bd/2),int(y+Inches(0.34)),bd,bd,[[(str(i+1),24,WHITE,True)]],
            align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE)
        # label sits in its own fixed band; the caption gets a single line beneath it
        lbl=_ellipsis(lbl,44)
        lsz=13 if len(lbl)<=28 else (12 if len(lbl)<=38 else 11)
        txt(s,x+Inches(0.14),int(y+Inches(1.06)),cw-Inches(0.28),Inches(0.94),
            [[(lbl,lsz,INK,True)]],align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE,space=0)
        if detail:
            # ONE line only, sized to the card — a 2-line caption overflows the card bottom
            det=_ellipsis(detail,26)
            txt(s,x+Inches(0.1),int(y+ch-Inches(0.52)),cw-Inches(0.2),Inches(0.38),
                [[(det,9,GREY,False)]],align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE,space=0)
        spids.append(box.shape_id)
        if i<n-1:   # REAL connector in the gap, with an arrowhead
            cy=int(y+ch/2)
            cn=connector(s,int(x+cw+Inches(0.06)),cy,int(x+cw+gap-Inches(0.06)),cy,color)
            spids.append(cn.shape_id)
    if synthesis:
        by=int(y+ch+Inches(0.34))
        rect(s,Inches(0.85),by,Inches(11.63),Inches(1.15),LIGHT)
        rect(s,Inches(0.85),by,Inches(0.11),Inches(1.15),color)
        txt(s,Inches(1.15),int(by+Inches(0.12)),Inches(11.1),Inches(0.32),
            [[(synthesis[0].upper(),11,color,True)]])
        txt(s,Inches(1.15),int(by+Inches(0.46)),Inches(11.1),Inches(0.62),
            [[(synthesis[1],13,INK,False)]])
    if animate: _build_on_click(s,spids)
    footer(s); return s

def decision_map(title,question,yes,no,kicker=None,color=VIOLET,note=None):
    """A real decision diamond with two branches drawn as connectors — used for
    'which pattern do I choose' teaching moments."""
    s=head(slide(),title,kicker,kcolor=color)
    # a diamond's usable text area is ~50% of its box — size generously or text spills
    # past the facets. 4.6 x 2.7 fits 2-3 short lines at 12pt.
    dx,dy,dw,dh=Inches(0.85),Inches(2.75),Inches(4.6),Inches(2.7)
    d=diamond(s,dx,dy,dw,dh,color); label_in(d,question,12,WHITE)
    bx=Inches(6.1); bw=Inches(6.35); bh=Inches(1.5)
    ys=[Inches(2.15),Inches(4.35)]
    for (hdr,items),by,col in zip([yes,no],ys,[TEAL,AMBER]):
        b=roundrect(s,bx,by,bw,bh,LIGHT,line=LINE)
        rect(s,bx,by,Inches(0.11),bh,col)
        txt(s,bx+Inches(0.3),int(by+Inches(0.16)),bw-Inches(0.55),Inches(0.4),[[(hdr,15,col,True)]])
        txt(s,bx+Inches(0.3),int(by+Inches(0.6)),bw-Inches(0.55),Inches(0.82),[[(items,12,INK,False)]])
        connector(s,int(dx+dw),int(dy+dh/2),bx,int(by+bh/2),col)
    if note:
        rect(s,Inches(0.85),Inches(6.15),Inches(11.63),Inches(0.72),LIGHT)
        txt(s,Inches(1.15),Inches(6.28),Inches(11.1),Inches(0.5),[[(note,12,GREY,False)]])
    footer(s); return s

def compare_table(title,headers,rows,kicker=None,accent=BLUE,note=None):
    """A real comparison matrix — the substantive alternative to two bullet columns."""
    s=head(slide(),title,kicker,kcolor=accent)
    X0=Inches(0.85); TOTW=Inches(11.63); ncol=len(headers)
    first=int(TOTW*0.26); rest=int((TOTW-first)/(ncol-1))
    widths=[first]+[rest]*(ncol-1)
    y=Inches(1.95); hh=Inches(0.52)
    x=X0
    for i,h in enumerate(headers):
        col=accent if i==0 else PALETTE[(i-1)%len(PALETTE)]
        rect(s,x,y,widths[i],hh,col)
        txt(s,x+Inches(0.14),y,widths[i]-Inches(0.28),hh,[[(h,13,WHITE,True)]],anchor=MSO_ANCHOR.MIDDLE)
        x+=widths[i]
    # body must end above the note band AND the footer (7.05). Budget it explicitly.
    ry=int(y+hh)
    BOTTOM=Inches(6.88)-(Inches(1.24) if note else Emu(0))
    avail=BOTTOM-ry
    rh=int(min(Inches(0.78),avail/max(len(rows),1)))
    for r,row in enumerate(rows):
        x=X0
        for i,cell in enumerate(row):
            fill=LIGHT if r%2==0 else WHITE
            rect(s,x,ry,widths[i],rh,fill,line=LINE)
            bold=(i==0)
            txt(s,x+Inches(0.14),ry,widths[i]-Inches(0.28),rh,
                [[(cell,11.5,INK if bold else GREY,bold)]],anchor=MSO_ANCHOR.MIDDLE)
            x+=widths[i]
        ry+=rh
    if note:
        rect(s,X0,int(ry+Inches(0.22)),TOTW,Inches(0.92),LIGHT)
        rect(s,X0,int(ry+Inches(0.22)),Inches(0.11),Inches(0.92),accent)
        txt(s,X0+Inches(0.3),int(ry+Inches(0.34)),TOTW-Inches(0.6),Inches(0.66),
            [[("WHEN IT MATTERS  ",11,accent,True),(note,12,INK,False)]])
    footer(s); return s

def worked_example(title,intro,code,explain,kicker=None,accent=TEAL):
    """A worked example: the code on the left, the line-by-line reading on the right.
    This is what turns a decorative lab slide into a teaching slide."""
    s=head(slide(),title,kicker,kcolor=accent)
    txt(s,Inches(0.85),Inches(1.9),Inches(11.63),Inches(0.46),[[(intro,15,GREY,False)]])
    cx,cw=Inches(0.85),Inches(6.5)
    rect(s,cx,Inches(2.5),cw,Inches(4.15),RGBColor(0x0B,0x12,0x20))
    tb=s.shapes.add_textbox(cx+Inches(0.22),Inches(2.62),cw-Inches(0.44),Inches(3.9))
    tf=tb.text_frame; tf.word_wrap=True
    for i,ln in enumerate(code):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.space_after=Pt(2)
        r=p.add_run(); r.text=ln; r.font.size=Pt(11); r.font.name="Consolas"
        col=RGBColor(0x9C,0xDC,0xFE)
        st=ln.strip()
        if st.startswith("#"): col=RGBColor(0x6A,0x99,0x55)
        elif "=" in ln and not st.startswith(("def","class")): col=RGBColor(0xD4,0xD4,0xD4)
        if st.startswith(("def ","class ","from ","import ")): col=RGBColor(0xC5,0x86,0xC0)
        r.font.color.rgb=col
    ex,ew=Inches(7.65),Inches(4.83)
    for i,(lbl,body) in enumerate(explain[:4]):
        y=int(Inches(2.5)+(Inches(1.0)+Inches(0.05))*i)
        col=PALETTE[i%len(PALETTE)]
        rect(s,ex,y,ew,Inches(1.0),LIGHT); rect(s,ex,y,Inches(0.09),Inches(1.0),col)
        txt(s,ex+Inches(0.26),int(y+Inches(0.1)),ew-Inches(0.45),Inches(0.32),[[(lbl,12,col,True)]])
        txt(s,ex+Inches(0.26),int(y+Inches(0.42)),ew-Inches(0.45),Inches(0.52),[[(body,11,INK,False)]])
    footer(s); return s

def steps_slide(act_title,steps,kicker,accent=TEAL,part=None,start=1):
    """Substantive lab procedure: numbered steps WITH their commands, up to 5 per
    slide. Replaces the old one-sentence step slide."""
    s=head(slide(),act_title+(f" — {part}" if part else ""),kicker,kcolor=accent)
    y0=Inches(1.92); n=len(steps); gapy=Inches(0.1)
    AVAIL=Inches(4.92)          # 1.92 → 6.84, clear of the 7.05 footer
    rh=int(min(Inches(1.12),(AVAIL-gapy*(n-1))/max(n,1)))
    for i,(text,cmd) in enumerate(steps):
        y=int(y0+(rh+gapy)*i); col=PALETTE[i%len(PALETTE)]
        rect(s,Inches(0.85),y,Inches(11.63),rh,LIGHT); rect(s,Inches(0.85),y,Inches(0.09),rh,col)
        bd=Inches(0.4)
        oval(s,Inches(1.06),int(y+rh/2-bd/2),bd,bd,col)
        txt(s,Inches(1.06),int(y+rh/2-bd/2),bd,bd,[[(str(start+i),13,WHITE,True)]],
            align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE)
        if cmd:
            txt(s,Inches(1.62),int(y+Inches(0.08)),Inches(10.6),Inches(0.34),[[(text,12.5,INK,True)]])
            rect(s,Inches(1.62),int(y+Inches(0.44)),Inches(10.5),int(rh-Inches(0.54)),RGBColor(0x0B,0x12,0x20))
            one=cmd.split("\n")[0]
            if len(one)>96: one=one[:93]+"..."
            txt(s,Inches(1.78),int(y+Inches(0.44)),Inches(10.2),int(rh-Inches(0.54)),
                [[(one,10.5,RGBColor(0x9C,0xDC,0xFE),False)]],anchor=MSO_ANCHOR.MIDDLE)
        else:
            txt(s,Inches(1.62),y,Inches(10.6),rh,[[(text,12.5,INK,False)]],anchor=MSO_ANCHOR.MIDDLE)
    footer(s); return s

def chart_slide(title,categories,series,kicker=None,accent=BLUE,
                kind="bar",insight=None,number_format='0'):
    """NATIVE PowerPoint chart (fully editable, not a picture) + an insight band.
    kind: bar | column | line | pie | doughnut. series: list of (name, values)."""
    s=head(slide(),title,kicker,kcolor=accent)
    cd=ChartData(); cd.categories=categories
    for nm,vals in series: cd.add_series(nm,vals,number_format)
    ctype={"bar":XL_CHART_TYPE.BAR_CLUSTERED,"column":XL_CHART_TYPE.COLUMN_CLUSTERED,
           "line":XL_CHART_TYPE.LINE_MARKERS,"pie":XL_CHART_TYPE.PIE,
           "doughnut":XL_CHART_TYPE.DOUGHNUT}.get(kind,XL_CHART_TYPE.COLUMN_CLUSTERED)
    ch_h=Inches(3.55) if insight else Inches(4.75)
    gf=s.shapes.add_chart(ctype,Inches(0.85),Inches(1.95),Inches(11.63),ch_h,cd)
    ch=gf.chart
    ch.has_title=False
    ch.font.size=Pt(12); ch.font.name="Arial"; ch.font.color.rgb=INK
    if kind in ("pie","doughnut") or len(series)>1:
        ch.has_legend=True; ch.legend.position=XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout=False; ch.legend.font.size=Pt(11)
    else:
        ch.has_legend=False
    # house palette per point (pie/doughnut) or per series (bar/column/line)
    try:
        if kind in ("pie","doughnut"):
            pts=ch.plots[0]
            for i,pt in enumerate(pts.points):
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb=PALETTE[i%len(PALETTE)]
        else:
            for i,sr in enumerate(ch.series):
                col=PALETTE[i%len(PALETTE)]
                if kind=="line":
                    sr.format.line.color.rgb=col; sr.format.line.width=Pt(2.5)
                else:
                    sr.format.fill.solid(); sr.format.fill.fore_color.rgb=col
    except Exception:
        pass
    try:
        pl=ch.plots[0]; pl.has_data_labels=True
        dl=pl.data_labels; dl.font.size=Pt(10); dl.font.color.rgb=INK
        dl.number_format=number_format; dl.number_format_is_linked=False
        if kind in ("pie","doughnut"): dl.position=XL_LABEL_POSITION.OUTSIDE_END
    except Exception:
        pass
    if insight:
        by=Inches(5.72)
        rect(s,Inches(0.85),by,Inches(11.63),Inches(1.1),LIGHT)
        rect(s,Inches(0.85),by,Inches(0.11),Inches(1.1),accent)
        txt(s,Inches(1.15),int(by+Inches(0.12)),Inches(11.1),Inches(0.3),
            [[("WHAT THE DATA SHOWS",11,accent,True)]])
        txt(s,Inches(1.15),int(by+Inches(0.44)),Inches(11.1),Inches(0.6),
            [[(insight,12,INK,False)]])
    footer(s); return s

def trainer_slide(kicker,name,role,rows,initials,accent=BLUE):
    """Profile-card layout: avatar badge + name/role panel on the left, labelled
    info tiles on the right. rows: list of (LABEL, value); blank value → fill-in line."""
    s=head(slide(),"About the Trainer",kicker,kcolor=accent)
    lx=Inches(0.85); lw=Inches(3.65)
    rect(s,lx,Inches(1.95),lw,Inches(4.7),LIGHT); rect(s,lx,Inches(1.95),lw,Inches(0.12),accent)
    bd=Inches(1.7); ax=int(lx+(lw-bd)/2)
    oval(s,ax,Inches(2.5),bd,bd,accent)
    txt(s,ax,Inches(2.5),bd,bd,[[(initials,44,WHITE,True)]],align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE)
    txt(s,lx+Inches(0.15),Inches(4.55),lw-Inches(0.3),Inches(0.6),[[(name,21,INK,True)]],align=PP_ALIGN.CENTER)
    txt(s,lx+Inches(0.15),Inches(5.2),lw-Inches(0.3),Inches(1.2),[[(role,13,GREY,False)]],align=PP_ALIGN.CENTER)
    rx=Inches(4.9); rw=Inches(7.6); ry=Inches(1.95); rh=Inches(4.7)
    n=len(rows); gy=Inches(0.2); th=int((rh-gy*(n-1))/n)
    for i,(label,val) in enumerate(rows):
        y=int(ry+(th+gy)*i); col=PALETTE[i%len(PALETTE)]
        rect(s,rx,y,rw,th,LIGHT); rect(s,rx,y,Inches(0.1),th,col)
        vruns=[(val,14,INK,False)] if val else [("____________________________________________",13,LINE,False)]
        txt(s,rx+Inches(0.32),y,rw-Inches(0.6),th,
            [[(label.upper(),11,col,True)],vruns],anchor=MSO_ANCHOR.MIDDLE,space=3)
    footer(s); return s
def activity_overview(tag,title,desc,build,services,kicker,objective=None,test=None):
    """Lab briefing — now a full teaching slide: the tag chip, the description, and a
    3-tile band covering objective / deliverable / toolchain, plus the success test."""
    s=head(slide(),title,kicker,kcolor=TEAL)
    rect(s,Inches(0.85),Inches(1.88),Inches(1.7),Inches(0.46),TEAL)
    txt(s,Inches(0.85),Inches(1.88),Inches(1.7),Inches(0.46),[[(tag,15,WHITE,True)]],
        align=PP_ALIGN.CENTER,anchor=MSO_ANCHOR.MIDDLE)
    if objective:
        txt(s,Inches(2.72),Inches(1.88),Inches(9.7),Inches(0.46),
            [[(objective,12,GREY,False)]],anchor=MSO_ANCHOR.MIDDLE)
    txt(s,Inches(0.85),Inches(2.5),Inches(11.63),Inches(1.15),[[(desc,17,INK,False)]])
    tiles=[(BLUE,"YOU'LL BUILD",build),(TEAL,"TOOLCHAIN",services),
           (VIOLET,"DONE WHEN",test or "The lab runs end to end without error.")]
    tw=Inches(3.71); xs=[Inches(0.85),Inches(4.81),Inches(8.77)]
    for (col,lbl,body),x in zip(tiles,xs):
        rect(s,x,Inches(3.8),tw,Inches(2.05),LIGHT); rect(s,x,Inches(3.8),tw,Inches(0.1),col)
        txt(s,x+Inches(0.24),Inches(3.98),tw-Inches(0.45),Inches(0.34),[[(lbl,11,col,True)]])
        txt(s,x+Inches(0.24),Inches(4.34),tw-Inches(0.45),Inches(1.4),[[(body,12,INK,False)]])
    footer(s); return s
def step_slide(kicker,act_title,n,total,text,cmd=""):
    s=head(slide(),act_title,kicker,TEAL)
    oval(s,Inches(0.85),Inches(2.5),Inches(1.4),Inches(1.4),TEAL)
    txt(s,Inches(0.85),Inches(2.74),Inches(1.4),Inches(0.9),[[(str(n),38,WHITE,True)]],align=PP_ALIGN.CENTER)
    txt(s,Inches(0.95),Inches(1.95),Inches(11),Inches(0.4),[[(f"STEP {n} OF {total}",13,GREY,True)]])
    txt(s,Inches(2.55),Inches(2.4),Inches(10.1),Inches(1.3),[[(text,23,INK,False)]],anchor=MSO_ANCHOR.MIDDLE)
    if cmd:
        rect(s,Inches(2.55),Inches(4.15),Inches(10.1),Inches(0.95),RGBColor(0x0B,0x12,0x20))
        txt(s,Inches(2.8),Inches(4.28),Inches(9.7),Inches(0.7),[[(cmd,13,RGBColor(0x9C,0xDC,0xFE),False)]],anchor=MSO_ANCHOR.MIDDLE)
    footer(s); return s
def test_slide(act_title,text,kicker,troubleshoot=None):
    """Verification slide — the success criterion PLUS a troubleshooting band, so it
    teaches diagnosis rather than stating one sentence."""
    s=head(slide(),act_title,kicker,TEAL)
    GREEN=RGBColor(0x12,0x7A,0x3E)
    rect(s,Inches(0.85),Inches(1.95),Inches(11.63),Inches(2.15),RGBColor(0xE8,0xF7,0xEE))
    rect(s,Inches(0.85),Inches(1.95),Inches(0.11),Inches(2.15),GREEN)
    txt(s,Inches(1.2),Inches(2.12),Inches(11),Inches(0.44),[[("✅  Expected result",17,GREEN,True)]])
    txt(s,Inches(1.2),Inches(2.62),Inches(11.0),Inches(1.35),[[(text,15,INK,False)]])
    tb=troubleshoot or [
        ("Nothing happens","Check the .env file is in the labs folder and the key has no quotes or spaces."),
        ("Auth or 401 error","Re-copy the API key from AI Studio; confirm GOOGLE_GENAI_USE_VERTEXAI=0."),
        ("ModuleNotFoundError","Run uv sync again, and prefix commands with uv run so the venv is used."),
    ]
    txt(s,Inches(0.85),Inches(4.32),Inches(11.63),Inches(0.34),
        [[("IF IT DOESN'T WORK",11,AMBER,True)]])
    tw=Inches(3.71); xs=[Inches(0.85),Inches(4.81),Inches(8.77)]
    for i,(sym,fix) in enumerate(tb[:3]):
        x=xs[i]
        rect(s,x,Inches(4.7),tw,Inches(1.72),LIGHT); rect(s,x,Inches(4.7),tw,Inches(0.09),AMBER)
        txt(s,x+Inches(0.24),Inches(4.87),tw-Inches(0.45),Inches(0.36),[[(sym,12.5,INK,True)]])
        txt(s,x+Inches(0.24),Inches(5.26),tw-Inches(0.45),Inches(1.05),[[(fix,11,GREY,False)]])
    footer(s); return s
def brk(kind,dur,color=AMBER):
    s=slide(); rect(s,0,0,SW,SH,WHITE)
    rect(s,0,0,SW,Inches(0.22),color); rect(s,0,Inches(7.28),SW,Inches(0.22),color)
    rect(s,Inches(5.4),Inches(2.35),Inches(2.53),Inches(0.1),color)
    txt(s,0,Inches(2.75),SW,Inches(1.2),[[(kind,48,INK,True)]],align=PP_ALIGN.CENTER)
    txt(s,0,Inches(4.05),SW,Inches(0.8),[[(dur,22,color,True)]],align=PP_ALIGN.CENTER); PAGE["n"]+=1

# ============================================================ BUILD
# Architecture Drawing with Revit (TGS-2021004287) — deck assembly.
# All design helpers above are the proven v2 engine; everything below is the
# course-specific content, driven by course_data + data_domain1..4 and the
# screenshots reused from the previous master deck (assets/media/).

MEDIA = os.path.join(ASSETS, "media")
def media(name):
    p = os.path.join(MEDIA, name)
    return p if os.path.exists(p) else None

try:
    from PIL import Image
except Exception:
    Image = None

def _img_size(path, maxw, maxh):
    """Fit an image inside a (maxw x maxh) EMU box, preserving aspect."""
    if Image is None:
        return maxw, maxh
    with Image.open(path) as im:
        w, h = im.size
    ar = w / h
    bw, bh = maxw, int(maxw / ar)
    if bh > maxh:
        bh = maxh; bw = int(maxh * ar)
    return int(bw), int(bh)

def pic_slide(title, img, items=None, kicker=None, caption=None, accent=BLUE):
    """Teaching slide with a real screenshot. Layout auto-adapts:
    - wide strip (aspect > 3.2): bullets on top, image full-width below
    - otherwise: bullets left, image right in a framed panel."""
    s = head(slide(), title, kicker, kcolor=accent)
    path = media(img) if isinstance(img, str) else None
    if path is None:
        bullets(s, Inches(0.85), Inches(1.95), Inches(11.6), Inches(4.9), items or [], size=17)
        footer(s); return s
    ar = 1.0
    if Image is not None:
        with Image.open(path) as im:
            ar = im.size[0] / im.size[1]
    if ar > 3.2:   # ribbon strip
        if items:
            bullets(s, Inches(0.85), Inches(1.95), Inches(11.6), Inches(2.9), items, size=16)
        bw, bh = _img_size(path, Inches(11.63), Inches(1.7))
        bx = int(Inches(0.85) + (Inches(11.63) - bw) / 2); by = Inches(5.0)
        rect(s, Inches(0.85), int(by - Inches(0.12)), Inches(11.63), int(bh + Inches(0.24)), LIGHT)
        s.shapes.add_picture(path, bx, by, width=bw, height=bh)
    elif items:
        bullets(s, Inches(0.85), Inches(1.95), Inches(5.75), Inches(4.7), items, size=15)
        px, py, pw, ph = Inches(6.9), Inches(1.95), Inches(5.58), Inches(4.72)
        rect(s, px, py, pw, ph, LIGHT)
        bw, bh = _img_size(path, int(pw - Inches(0.3)), int(ph - Inches(0.3)))
        s.shapes.add_picture(path, int(px + (pw - bw) / 2), int(py + (ph - bh) / 2), width=bw, height=bh)
    else:
        pw, ph = Inches(11.63), Inches(4.35)
        rect(s, Inches(0.85), Inches(1.95), pw, ph, LIGHT)
        bw, bh = _img_size(path, int(pw - Inches(0.4)), int(ph - Inches(0.4)))
        s.shapes.add_picture(path, int(Inches(0.85) + (pw - bw) / 2), int(Inches(1.95) + (ph - bh) / 2), width=bw, height=bh)
        if caption:
            txt(s, Inches(0.85), Inches(6.42), Inches(11.63), Inches(0.5), [[(caption, 12, GREY, False)]], align=PP_ALIGN.CENTER)
    footer(s); return s

def pic_pair(title, img1, cap1, img2, cap2, kicker=None, accent=BLUE):
    """Two screenshots side by side, each with a caption band."""
    s = head(slide(), title, kicker, kcolor=accent)
    for img, cap, x in ((img1, cap1, Inches(0.85)), (img2, cap2, Inches(6.9))):
        path = media(img)
        pw, ph = Inches(5.58), Inches(3.95)
        rect(s, x, Inches(1.95), pw, ph, LIGHT)
        if path:
            bw, bh = _img_size(path, int(pw - Inches(0.3)), int(ph - Inches(0.3)))
            s.shapes.add_picture(path, int(x + (pw - bw) / 2), int(Inches(1.95) + (ph - bh) / 2), width=bw, height=bh)
        txt(s, x, Inches(6.05), pw, Inches(0.72), [[(cap, 12.5, INK, False)]], align=PP_ALIGN.CENTER)
    footer(s); return s

def cover_revit():
    s = slide(); rect(s, 0, 0, SW, SH, WHITE)
    rect(s, 0, 0, SW, Inches(0.22), BLUE); rect(s, 0, Inches(7.28), SW, Inches(0.22), TEAL)
    org = _logo("tertiary-infotech-logo.png")
    if org: s.shapes.add_picture(org, Inches(0.85), Inches(0.7), height=Inches(1.05))
    badge = media("image22.png")
    if badge:
        bw, bh = _img_size(badge, Inches(2.3), Inches(1.9))
        s.shapes.add_picture(badge, int(Inches(12.5) - bw), Inches(0.6), width=bw, height=bh)
    else:
        rect(s, Inches(10.75), Inches(0.66), Inches(1.85), Inches(1.12), BLUE)
        txt(s, Inches(10.75), Inches(0.85), Inches(1.85), Inches(0.75), [[("REVIT", 22, WHITE, True)]], align=PP_ALIGN.CENTER)
    txt(s, Inches(0.9), Inches(2.3), Inches(12), Inches(0.6), [[("COURSE SLIDES  ·  WSQ", 16, BLUE, True)]])
    txt(s, Inches(0.9), Inches(2.85), Inches(12.0), Inches(1.9), [[(C.TITLE, 40, INK, True)]])
    rect(s, Inches(0.92), Inches(4.75), Inches(2.4), Inches(0.06), TEAL)
    txt(s, Inches(0.9), Inches(5.05), Inches(12), Inches(1.4),
        [[(f"WSQ Course Code: {C.COURSE_CODE}", 16, GREY, False)],
         [("Conducted by Tertiary Infotech Academy Pte Ltd  ·  UEN 201200696W", 14, GREY, False)]], space=6)
    txt(s, Inches(0.9), Inches(6.5), Inches(12), Inches(0.4), [[(f"Version {C.VERSION}  ·  {C.VERSION_DATE}", 12, GREY, False)]])
    txt(s, Inches(0.9), Inches(6.85), Inches(12), Inches(0.34), [[("© 2026 Tertiary Infotech Academy Pte Ltd. All rights reserved.  ·  www.tertiarycourses.com.sg", 10, GREY, False)]])

REVIT_TROUBLESHOOT = [
    ("Tool is greyed out", "Check the active view type — many tools only work in a plan, elevation or 3D view."),
    ("Warning about closed loops", "Open the sketch again and use Trim/Extend until the boundary is one closed loop."),
    ("Can't select an element", "Hover and press Tab to cycle the selection, and check the selection filters at the status bar."),
]

# ---------------- BUILD ----------------
cover_revit()

# ---------------- ADMIN ----------------
section("COURSE ADMINISTRATION", "Welcome & Housekeeping", "")
tile_grid("Digital Attendance (Mandatory)", [
 ("Three times a day", "Take the AM, PM and Assessment digital attendance — mandatory for every WSQ-funded course."),
 ("Trainer shows the QR", "The trainer or administrator displays the digital attendance QR code from the SSG portal."),
 ("Scan and submit", "Scan the QR code with your mobile phone camera and submit your attendance."),
 ("75% minimum", "A minimum of 75% attendance is required to be eligible for assessment and funding.")],
 kicker="TRAQOM · SSG DIGITAL ATTENDANCE", cols=2, size=15)
trainer_slide("YOUR TRAINER · GENERAL", "Your Trainer", "General Trainer template —\nto be completed by the trainer",
 [("Name", ""), ("Title / Designation", ""), ("Qualifications", ""),
  ("Areas of expertise", ""), ("Training & industry experience", ""), ("Contact", "")],
 initials="?", accent=GREY)
trainer_slide("YOUR TRAINER", C.TRAINER, "Principal Trainer\nTertiary Infotech Academy Pte Ltd",
 [("Role", "Principal Trainer, Tertiary Infotech Academy Pte Ltd"),
  ("Expertise", "BIM, CAD and digital design — Revit, AutoCAD, Fusion 360 and engineering software."),
  ("Delivers", "WSQ courses on architecture drawing, BIM modeling, technical drawing and product design."),
  ("Founder", "Founder and lead instructor at Tertiary Infotech / Tertiary Courses.")],
 initials="AA", accent=BLUE)
pic_slide("Let's Know Each Other", "image45.jpg", items=[
 "Your name and organisation / role.",
 "Your experience with CAD, BIM or architectural drafting (if any).",
 "What you want to design or document after this course."], kicker="ICE-BREAKER")
tile_grid("Ground Rules", [
 "Set your mobile phone to silent mode.", "Participate actively — no question is too small.",
 "Mutual respect: agree to disagree.", "One conversation at a time.",
 "Be punctual; return from breaks on time.", "75% attendance is required."],
 kicker="HOUSEKEEPING", cols=2, size=15)
pic_slide("Download Course Material", "image21.png", items=[
 "Log in to the LMS/TMS portal:  https://lms-tms.tertiaryinfotech.com",
 "Open your course under My Courses.",
 "Download the slides, Learner Guide and lab files from the Course Materials section.",
 "Keep them handy — the final assessment is open book (slides + Learner Guide).",
 "Your certificate is also issued on this portal after you are assessed Competent."],
 kicker="LMS / TMS · COURSE PORTAL", accent=TEAL)
two_col(f"Lesson Plan — {C.DAYS} Days, 8 hours/day", [
 (f"Day 1 — {C.DAY_THEMES[1]}", 0),
 ("Digital attendance (AM) · introductions", 1),
 ("Topic 1: Design Modeling in Revit (Labs 1–4)", 1),
 ("Topic 2: Part Lists for Modeling (Labs 5–8)", 1),
 ("Digital attendance (PM) · Day 1 recap", 1)],
 [(f"Day 2 — {C.DAY_THEMES[2]}", 0),
 ("Topic 3: Model Documentation (Labs 9–11)", 1),
 ("Topic 4: Design Specification (Lab 12)", 1),
 ("TRAQOM survey · assessment attendance", 1),
 ("Final Assessment: WA (SAQ) + Practical Performance", 1),
 ("Daily timing", 0),
 ("9:30am–6:30pm · 1-hour lunch · tea breaks within", 1)],
 kicker="SCHEDULE", lhead="Day 1", rhead="Day 2 & timing")
tile_grid("Skills Framework — Technical Drawing", [
 ("TSC Title", "Technical Drawing — Built Environment Skills Framework."),
 ("TSC Code", C.TSC_CODE + " — the WSQ competency this course delivers and assesses."),
 ("Abilities A1–A5", "Read, produce and standardise 2D/3D drawings, part lists, prototypes and specifications."),
 ("Knowledge K1–K5", "Symbols and conventions, drawing methods, drawing types, documentation and IT concepts.")],
 kicker="WSQ · SKILLS FRAMEWORK", cols=2, size=14)
two_col("Skills Framework TSC — Abilities & Knowledge",
 [("TSC Abilities", 0)] + [(a, 1) for a in C.ABILITIES],
 [("TSC Knowledge", 0)] + [(k, 1) for k in C.KNOWLEDGE],
 kicker=f"{C.TSC_TITLE} · {C.TSC_CODE}", lhead="A1–A5", rhead="K1–K5")
tile_grid("Learning Outcomes", [
 ("LO1 · Produce & visualise", "Produce and visualise 2D/3D technical drawings using Revit."),
 ("LO2 · Part lists", "Create part lists for modeling using Revit."),
 ("LO3 · Documentation", "Assist in design prototyping and create design documentation."),
 ("LO4 · Specification", "Produce design specification using Revit.")],
 kicker="WHAT YOU'LL ACHIEVE", cols=2, size=15)
tile_grid("Briefing for Assessment", [
 "Place phones and other materials under the table or on the floor.",
 "No photos or recording of assessment scripts.",
 "No discussion during the assessment.",
 "Use a black/blue pen for hard-copy assessments.",
 "No liquid paper or correction tape.",
 "Scripts are collected when the time is up."],
 kicker="ASSESSMENT RULES", cols=2, size=14)
tile_grid("Assessment", [
 ("Written Assessment (WA)", "Short-Answer Questions (SAQ) — 1 hour, open book."),
 ("Practical Performance (PP)", "Hands-on Revit modeling and documentation tasks — 1.5 hours, open book."),
 ("Open book", "Only the slides, Learner Guide and approved materials may be used."),
 ("Funding criteria", "Minimum 75% attendance AND assessed 'Competent'. An appeal process is available.")],
 kicker="FINAL ASSESSMENT · DAY 2", cols=2, size=14)
process_map("Assessment Flow", [
 ("TRAQOM survey", "Scan the TRAQOM QR code"),
 ("Digital attendance", "Scan the SSG assessment QR"),
 ("Sit WA then PP", "Open book"),
 ("Submit on the LMS", "Upload your answers"),
 ("Sign the record", "Assessment Summary Record")],
 kicker="ON ASSESSMENT DAY", color=BLUE,
 synthesis=("REMEMBER", "All five steps are mandatory for WSQ funding — missing the digital attendance or the TRAQOM survey can invalidate your claim."))

# ---------------- REVIT & BIM FUNDAMENTALS ----------------
section("REVIT & BIM FUNDAMENTALS", "One Model, Every Drawing", "")
tile_grid("What is Revit? What is BIM?", [
 ("Design & documentation platform", "Revit supports the design, drawings and schedules required for building information modeling (BIM)."),
 ("Information when you need it", "BIM delivers information about project design, scope, quantities and phases on demand."),
 ("One virtual building model", "Every drawing sheet, 2D and 3D view and schedule is a presentation of the same model."),
 ("Coordinated everywhere", "Revit collects information about the project and coordinates it across all other representations.")],
 kicker="THE BIG IDEA", cols=2, size=14)
big_statement("Change it once — it changes everywhere.",
 "The Revit parametric change engine automatically coordinates changes made anywhere: model views, drawing sheets, schedules, sections and plans.",
 "PARAMETRIC CHANGE ENGINE", color=BLUE)
pic_slide("The Revit User Interface", "image33.png", items=[
 "The interface is designed to simplify your workflow — a few clicks change it to suit how you work.",
 "The ribbon has 4 display settings; project views can be tiled or layered.",
 "Core parts: ribbon, Application Menu, Quick Access Toolbar, Project Browser, Properties palette, Options Bar, View Control Bar and status bar."],
 kicker="TOPIC 0 · GETTING AROUND")
pic_slide("Application Menu", "image19.png", items=[
 "Access common file actions: New, Open, Save.",
 "Manage files with advanced tools such as Export and Publish.",
 "Click the File tab (application button) at the top-left to open it."],
 kicker="USER INTERFACE")
pic_slide("Quick Access Toolbar", "image26.png", items=[
 "A customisable strip of the tools you use most often.",
 "Right-click any ribbon tool ▸ Add to Quick Access Toolbar.",
 "Drop-down at the end: show/hide tools, or move the toolbar below the ribbon."],
 kicker="USER INTERFACE")
pic_slide("Project Browser", "image34.png", items=[
 "A logical hierarchy of all views, schedules, sheets, families, groups and linked models in the project.",
 "Expand/collapse each branch to reach lower-level items.",
 "Show it via View tab ▸ Windows panel ▸ User Interface ▸ Project Browser."],
 kicker="USER INTERFACE")
pic_slide("Properties Palette", "image15.png", items=[
 "A modeless dialog to view and modify the parameters that define each element's properties.",
 "Top: the Type Selector. Below: instance properties of the selection (or the view).",
 "Open it via View tab ▸ Windows panel ▸ User Interface ▸ Properties."],
 kicker="USER INTERFACE")
pic_slide("Options Bar", "image16.png", items=[
 "Sits below the ribbon; its contents change with the current tool or selected element.",
 "Sets tool options such as Level, Height, Location Line, Chain and Offset while you draw.",
 "Right-click it to dock at the bottom of the window, above the status bar."],
 kicker="USER INTERFACE")
pic_slide("View Control Bar", "image14.png", items=[
 "Quick access to functions that affect the current view.",
 "Scale · Detail Level · Visual Style · Sun Path · Shadows · Rendering dialog.",
 "Crop View · Show/Hide Crop Region · Temporary Hide/Isolate · Reveal Hidden Elements."],
 kicker="USER INTERFACE")
tile_grid("Revit File Types", [
 ("RVT — project", "The building model: geometry, views, sheets and schedules all live here."),
 ("RTE — project template", "A starting point with preset units, levels, views and families."),
 ("RFA — loadable family", "Doors, windows, furniture, tags and title blocks loaded into projects."),
 ("DWG / DXF — CAD data", "AutoCAD drawings that can be linked or imported into the model.")],
 kicker="KNOW YOUR FILES", cols=2, size=14)

# ---------------- TOPIC EXTRAS (teaching slides with the master-deck screenshots) ----------------
def extras_topic1():
    pic_slide("Site Design", "image17.png", items=[
     "Revit provides tools to lay out a complete site plan.",
     "Start by sketching a toposurface, then add property lines, a building pad, parking and site components.",
     "Present the site as a 3D view or render it for a realistic presentation."],
     kicker="TOPIC 01 · SITE")
    tile_grid("Toposurface Toolset (Massing & Site tab)", [
     ("Toposurface", "Defines a topographical surface from points or imported data, in 3D or site-plan views."),
     ("Subregion", "An area of the toposurface with its own properties, such as a different material."),
     ("Split / Merge Surface", "Split a surface into two independent surfaces, or rejoin overlapping surfaces."),
     ("Graded Region", "Grade the terrain: Revit demolishes the original surface and creates the proposed copy."),
     ("Building Pad", "A closed-loop pad cut into the toposurface, with height offset, slope and openings."),
     ("Point elevation modes", "Absolute Elevation places points at a set height; Relative to Surface edits an existing surface.")],
     kicker="TOPIC 01 · TERRAIN", cols=2, size=13)
    two_col("Massing — Two Ways to Study a Volume",
     [("Conceptual Mass Family", 0), ("Created outside the project and loaded in", 1),
      ("Reusable across projects and design options", 1), ("Best for often-used building volumes", 1)],
     [("In-Place Mass", 0), ("Created inside the current project", 1),
      ("Specific to this project's context — not reusable", 1),
      ("Generate floors, roofs, curtain systems and walls from the mass", 1)],
     kicker="TOPIC 01 · MASSING", lhead="Family-based", rhead="In-place")
    tile_grid("What Materials Define", [
     ("Graphics", "Shading colour, surface pattern and cut pattern in non-rendered views."),
     ("Appearance", "The photorealistic look used by the Realistic style and the renderer."),
     ("Thermal & Physical", "Analytical data for energy and structural analysis."),
     ("How to apply", "By category, by family, by element parameter, or by face with the Paint tool.")],
     kicker="TOPIC 01 · MATERIALS  (Manage ▸ Settings ▸ Materials)", cols=2, size=14)
    process_map("Rendering Workflow", [
     ("Open the 3D view", "The view to render"),
     ("Render dialog", "View ▸ Graphics ▸ Render"),
     ("Quality & output", "Screen or Printer DPI"),
     ("Lighting & background", "Sun, artificial, sky"),
     ("Render & save", "Adjust exposure, export")],
     kicker="TOPIC 01 · PRESENTATION", color=TEAL,
     synthesis=("TIP", "Use the Realistic visual style for a live preview; render only when the view, materials and lighting are ready — high quality renders take time."))

def extras_topic2():
    pic_slide("Levels and Grids", None, items=[
     "Levels are the vertical datums — create one for each storey plus reference levels such as a sill level.",
     "Add levels in a section or elevation view: Architecture ▸ Datum ▸ Level.",
     "Grids organise the design — Architecture ▸ Datum ▸ Grid, with Pick Lines to snap a grid to an existing wall.",
     "Columns can be placed automatically at every selected grid intersection."],
     kicker="TOPIC 02 · DATUMS")
    pic_slide("Stacked Walls", "image28.png", items=[
     "A stacked wall is composed of 2 or more subwalls stacked on top of each other.",
     "Subwalls can have different thicknesses at different heights.",
     "All subwalls are attached and their geometry is joined."],
     kicker="TOPIC 02 · WALLS")
    tile_grid("Basic Wall Placement Options", [
     ("Level", "The base constraint — in 3D views you can choose any level, including non-storey levels."),
     ("Height", "The top constraint level, or an Unconnected height value."),
     ("Location Line", "Which vertical plane follows your cursor: centerline, core, or a face."),
     ("Chain", "Draw a connected series of wall segments end to end."),
     ("Offset", "Place the wall's location line at a distance from the cursor or picked line."),
     ("Join Status", "Allow butt joins where walls meet, or Disallow to keep them separate.")],
     kicker="TOPIC 02 · OPTIONS BAR", cols=2, size=13)
    pic_slide("Curtain Walls", "image27.png", items=[
     "A curtain wall is placed like any wall — just pick a curtain wall type in the Type Selector.",
     "After placement, divide the wall with curtain grids, then place mullions on the grid lines.",
     "Select a panel (Tab to cycle), then swap its type — including doors and walls embedded in panels.",
     "Architecture ▸ Build ▸ Curtain Grid · Add/Remove Segments to customise the layout."],
     kicker="TOPIC 02 · WALLS")
    pic_pair("Roof by Footprint", "image39.png", "Sketch: a closed loop with slope-defining lines (△ marker)",
     "image46.png", "Result: the finished footprint roof in 3D",
     kicker="TOPIC 02 · ROOFS  (Architecture ▸ Build ▸ Roof ▸ Roof by Footprint)")
    pic_pair("Roof by Extrusion", "image37.png", "Sketch the profile as an open loop in an elevation view",
     "image30.png", "The profile extrudes into the roof; attach walls afterwards",
     kicker="TOPIC 02 · ROOFS  (Architecture ▸ Build ▸ Roof ▸ Roof by Extrusion)")
    tile_grid("Ceilings, Floors and Openings", [
     ("Ceiling", "In a ceiling plan: Automatic Ceiling fills walls that form a closed loop, or sketch the boundary."),
     ("Floor", "Pick walls or sketch a closed-loop profile; extra closed loops inside become openings."),
     ("Opening — By Face / Vertical", "Cut perpendicular to a roof/floor/ceiling face, or vertically to a level."),
     ("Shaft opening", "Cuts through the entire height — every floor, roof and ceiling it crosses, on all levels."),
     ("Dormer opening", "Join the dormer roof to the main roof, then pick the boundary edges to cut the opening."),
     ("Stairs", "Assemble runs, landings, supports and railings in stair assembly edit mode — plan or 3D.")],
     kicker="TOPIC 02 · HORIZONTAL ELEMENTS", cols=2, size=13)
    pic_slide("Add Columns to Grids", "image43.png", items=[
     "Structure ▸ Structure ▸ Structural Column ▸ Multiple ▸ At Grids.",
     "Select grid lines — a column previews at every intersection.",
     "Spacebar rotates all the columns being placed; Ctrl-drag to add more intersections.",
     "Click Finish to create all the columns in one action."],
     kicker="TOPIC 02 · STRUCTURE")

def extras_topic3():
    tile_grid("Five Permanent Dimension Types", [
     ("Aligned", "Between parallel references or points — walls, faces, core, with Intersecting Grids and Openings options."),
     ("Linear", "Between points, locked to the view's horizontal/vertical axis; Spacebar aligns the axis."),
     ("Angular", "Between references sharing a common intersection — pick two non-parallel elements."),
     ("Radial", "Click an arc, then place — the radius of curved elements."),
     ("Arc Length", "Pick the radial point, then the arc ends — the length of a curved wall."),
     ("Temporary vs permanent", "Temporary dimensions appear while placing and vanish; permanent ones print on sheets.")],
     kicker="TOPIC 03 · ANNOTATE ▸ DIMENSION", cols=2, size=13)
    pic_slide("Rooms — Create, Edit, Delete", "image29.png", items=[
     "A room is a subdivision of space bounded by room-bounding elements: walls, floors, roofs and ceilings.",
     "Revit computes each room's perimeter, area and volume, updating as bounding elements move.",
     "Room separation lines subdivide open space; the Room Bounding parameter can be toggled per element.",
     "Delete rooms from a room schedule: Isolate not-placed rows, select them and Delete."],
     kicker="TOPIC 03 · ARCHITECTURE ▸ ROOM & AREA")
    pic_slide("Furniture Plans & View Duplication", "image48.png", items=[
     "Duplicate copies the model geometry only; Duplicate with Detailing also copies annotations and detail items.",
     "Duplicate as Dependent keeps the copy synchronised with the primary view — crop it to one wing or sheet area.",
     "Purpose-made views: a furniture layout half-toned on the RCP, or a furniture plan with room names on a half-toned floor plan."],
     kicker="TOPIC 03 · VIEWS FOR A PURPOSE")
    pic_slide("Callout and Section Views", "image44.png", items=[
     "A callout shows an enlarged part of the parent view — add detail there without cluttering the parent.",
     "The callout tag links to the callout view; deleting the parent view deletes the callout.",
     "Sections cut through the model: View ▸ Create ▸ Section, drag through the model, then resize the crop region.",
     "Double-click the section head (or use the Project Browser) to open the section view."],
     kicker="TOPIC 03 · VIEW ▸ CREATE")
    pic_slide("Object Styles vs Visibility/Graphics", "image38.png", items=[
     "Object Styles (Manage ▸ Settings) set project-wide line weight, colour, pattern and material per category.",
     "Visibility/Graphics (VG) overrides those settings per view; element overrides go one step further.",
     "If a category cell is blank in VG, the element displays as specified in Object Styles.",
     "This is what makes purpose-specific views possible without duplicating the model."],
     kicker="TOPIC 03 · GRAPHIC CONTROL")

def extras_topic4():
    cards3("The Three Kinds of Revit Families", [
     (BLUE, "System families", ["Walls, roofs, floors, ducts, pipes", "Predefined in Revit — not loaded from files", "Include settings: levels, grids, sheets, viewports"]),
     (TEAL, "Loadable families", ["Doors, windows, furniture, fixtures", "Symbols and title blocks", "RFA files — the most commonly created/edited"]),
     (VIOLET, "In-place families", ["Unique, one-off elements", "Created inside the project", "Reference other project geometry and resize with it"])],
     kicker="TOPIC 04 · FAMILIES")
    tile_grid("Loading and Managing Families", [
     ("Load a family", "Insert ▸ Load from Library ▸ Load Family — preview thumbnails, then Open."),
     ("Type catalog", "For large families, load only the types you need — keeps the project small and the Type Selector short."),
     ("Save a family", "File ▸ Save As ▸ Library ▸ Family, or right-click a family in the Project Browser ▸ Save."),
     ("Detail components", "2D line-based families placed in detail/drafting views — Annotate ▸ Detail Component.")],
     kicker="TOPIC 04 · RFA WORKFLOW", cols=2, size=14)
    process_map("Create a Schedule", [
     ("New schedule", "View ▸ Schedules"),
     ("Pick category", "e.g. Doors"),
     ("Choose fields", "Mark, Type, Width…"),
     ("Filter & sort", "Sorting/Grouping tab"),
     ("Format", "Headers, appearance")],
     kicker="TOPIC 04 · SCHEDULE/QUANTITIES", color=VIOLET,
     synthesis=("LIVE DATA", "A schedule is a live view of the model — edit a value in the schedule and the model changes; multi-category schedules can only include loadable families."))
    pic_slide("Drawing Sheets", "image49.png", items=[
     "A construction document set consists of sheets — View ▸ Sheet Composition ▸ Sheet.",
     "Drag views and schedules from the Project Browser onto the sheet; each becomes a viewport.",
     "Parts of a sheet: the sheet itself, project views, schedules and the title block.",
     "Print with File ▸ Print, or choose a PDF driver to issue a single PDF of selected sheets."],
     kicker="TOPIC 04 · DOCUMENT SET")
    pic_slide("Worksharing — Team on One Model", "image47.png", items=[
     "Worksharing lets multiple team members work on the same project model at the same time.",
     "Everyone shares a central model and works in a local copy, organised by worksets.",
     "Enable it via Collaborate ▸ Manage Collaboration ▸ Worksets, then Save As to create the central model.",
     "Default worksets: Shared Levels and Grids, and Workset1 — rename or add as the team needs."],
     kicker="TOPIC 04 · COLLABORATION")
    pic_slide("Link CAD, Coordinates & Project Hygiene", "image40.png", items=[
     "Link CAD keeps a live reference to a DWG; Import CAD brings the vector data in.",
     "Acquire Coordinates from a linked site model; Publish Coordinates pushes them to linked building models.",
     "Audit (File ▸ Open ▸ Audit) scans and fixes corrupt elements in the model.",
     "Transfer Project Standards copies types and settings from one project to another (Overwrite / New Only)."],
     kicker="TOPIC 04 · PROJECT MANAGEMENT")

TOPIC_EXTRAS = {1: extras_topic1, 2: extras_topic2, 3: extras_topic3, 4: extras_topic4}

# ---------------- TOPICS + ACTIVITIES ----------------
TOPIC_ACTS = {t["num"]: [a for a in ACTIVITIES if a["topic"] == t["num"]] for t in C.TOPICS}
CARD_COLORS = [BLUE, TEAL, VIOLET]
for t in C.TOPICS:
    section(f"TOPIC {t['code']}", t["title"], t["code"], t["subtitle"])
    tile_grid(f"Key Concepts — {t['title']}", t["concepts"],
              kicker=f"TSC MAPPING  {t['weighting']}", cols=2, size=13)
    acts = TOPIC_ACTS[t["num"]]
    third = (len(acts) + 2) // 3
    groups = [acts[i:i + third] for i in range(0, len(acts), third)][:3]
    while len(groups) < 3: groups.append([])
    cards = []
    for gi, g in enumerate(groups):
        cards.append((CARD_COLORS[gi],
                      (f"Lab {g[0]['num']}" if len(g) == 1 else f"Labs {g[0]['num']}–{g[-1]['num']}") if g else "—",
                      [a["title"] for a in g] if g else ["—"]))
    cards3(f"Hands-On Labs — {t['title']}", cards, kicker="WHAT YOU'LL DO")
    TOPIC_EXTRAS[t["num"]]()
    for a in acts:
        activity_overview(f"LAB {a['num']}", a["title"], a["desc"], a["build"], a["services"],
                          kicker=f"TOPIC {t['code']} · HANDS-ON",
                          objective=f"Maps to: {a['objective']}", test=a["test"])
        st = a["steps"]
        halves = [st[:len(st)//2 + len(st)%2], st[len(st)//2 + len(st)%2:]] if len(st) > 5 else [st]
        start = 1
        for hi, chunk in enumerate(halves):
            steps_slide(a["title"], chunk, kicker=f"LAB {a['num']} · PROCEDURE",
                        part=(f"Steps {start}–{start+len(chunk)-1}" if len(halves) > 1 else None), start=start)
            start += len(chunk)
        test_slide(a["title"], a["test"], kicker=f"LAB {a['num']} · VERIFY", troubleshoot=REVIT_TROUBLESHOOT)
    content(f"Recap — {t['title']}",
            ["You can now: " + a["objective"].split(" (")[0] + f"  (Lab {a['num']}: {a['title']})" for a in acts],
            kicker="TOPIC RECAP", size=16)

# ---------------- CLOSE ----------------
section("WRAP-UP", "Course Summary & Next Steps", "")
tile_grid("What You Achieved", [
 ("Design modeling", "Created projects, levels, terrain, masses, materials and photorealistic renders (Labs 1–4)."),
 ("Building elements", "Modelled walls, doors, windows, floors, roofs, stairs and railings (Labs 5–8)."),
 ("Documentation", "Dimensioned plans, created rooms, area plans, colour fills, sections and callouts (Labs 9–11)."),
 ("Specification", "Loaded families, tagged elements, built schedules and issued drawing sheets (Lab 12).")],
 kicker="LEARNING OUTCOMES DELIVERED", cols=2, size=14)
tile_grid("Practice Exam", [
 ("Practice portal", "Sharpen your readiness at  https://exams.tertiaryinfotech.com"),
 ("Timed conditions", "Attempt the matching Revit practice exam under exam timing."),
 ("Review explanations", "Study every explanation — right and wrong answers alike."),
 ("Close the loop", "Revisit any lab whose topic you miss, then re-take the practice exam.")],
 kicker="TEST YOURSELF · EXAMS.TERTIARYINFOTECH.COM", cols=2, size=14, accent=VIOLET)
tile_grid("Recommended Next Courses", [
 ("Application of BIM using Revit", "Go deeper into BIM coordination and collaboration (WSQ)."),
 ("Technical Drawing with AutoCAD", "2D drafting and documentation with AutoCAD (WSQ)."),
 ("Product Design with Fusion 360", "Parametric product design and manufacturing (WSQ)."),
 ("AutoCAD Civil 3D", "Infrastructure design for roads, sites and utilities (WSQ)."),
 ("ACP: Revit Architectural Design", "Prepare for the Autodesk Certified Professional exam (WSQ)."),
 ("Browse all courses", "www.tertiarycourses.com.sg — WSQ-funded CAD/BIM pathway.")],
 kicker="YOUR LEARNING PATHWAY", cols=2, size=13)
tile_grid("Support & Contact", [
 ("During and after class", "We support you during the course and after it — just reach out."),
 ("Email", "enquiry@tertiaryinfotech.com"),
 ("Telephone", "+65 6100 0613"),
 ("Certificate & TRAQOM", "Complete the TRAQOM survey, then download your certificate from https://lms-tms.tertiaryinfotech.com")],
 kicker="WE'RE HERE TO HELP", cols=2, size=14)
tile_grid("Assessment", [
 ("Written Assessment (WA)", "Short-Answer Questions (SAQ) — 1 hour, open book."),
 ("Practical Performance (PP)", "Hands-on Revit tasks — 1.5 hours, open book."),
 ("Open book", "Slides, Learner Guide and approved materials only."),
 ("Submit on the LMS", "Upload your completed answers at https://lms-tms.tertiaryinfotech.com")],
 kicker="WRAP-UP", cols=2, size=15)
process_map("Assessment Flow", [
 ("TRAQOM survey", "Scan the TRAQOM QR code"),
 ("Digital attendance", "Scan the SSG assessment QR"),
 ("Sit WA then PP", "Open book"),
 ("Submit on the LMS", "Upload your answers"),
 ("Sign the record", "Assessment Summary Record")],
 kicker="ON ASSESSMENT DAY", color=BLUE,
 synthesis=("REMEMBER", "All five steps are mandatory for WSQ funding — missing the digital attendance or the TRAQOM survey can invalidate your claim."))
tile_grid("Digital Attendance (Mandatory)", [
 ("Three times a day", "Take the AM, PM and Assessment digital attendance — mandatory for every WSQ-funded course."),
 ("Trainer shows the QR", "The trainer or administrator displays the digital attendance QR code from the SSG portal."),
 ("Scan and submit", "Scan the QR code with your mobile phone camera and submit your attendance."),
 ("75% minimum", "A minimum of 75% attendance is required to be eligible for assessment and funding.")],
 kicker="TRAQOM · SSG DIGITAL ATTENDANCE", cols=2, size=15)
big_statement("Thank You!",
 "You can now model, document and specify an architectural design in Revit — from terrain to issued drawing sheets.",
 "HAPPY MODELING", color=TEAL)

# ---------------- restrained motion pass ----------------
for s in prs.slides:
    txts = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame]
    joined = " ".join(txts)
    is_div = any(k in joined for k in ("COURSE ADMINISTRATION", "REVIT & BIM FUNDAMENTALS", "WRAP-UP")) or \
             any(t["title"] in joined and f"TOPIC {t['code']}" in joined for t in C.TOPICS)
    _transition(s, "push" if is_div else "fade", speed="fast" if not is_div else "med")

OUT = os.path.join(REPO, "courseware", f"{C.SHORT_TITLE}-{C.VERSION}.pptx")
prs.save(OUT)
print(f"Saved {OUT}  ({len(prs.slides._sldIdLst)} slides)")

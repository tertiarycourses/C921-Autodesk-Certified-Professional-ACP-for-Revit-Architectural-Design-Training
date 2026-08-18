#!/usr/bin/env python3
"""Generate the Architecture Drawing with Revit Learner Guide as BOTH a Markdown mirror
(LG-*.md at repo root) and a DOCX (courseware/LG-*.docx) from one source, so they never
diverge.

House format: cover page, Document Version Control Record, auto TOC, Arial 11pt
body, one section per lab (Objective · Goal · What you'll build · Step-by-step ·
Test it), plus setup, assessment-prep and glossary. All content is driven by
course_data + the domain data files, keeping the LG 100% aligned with the slide
deck, Lesson Plan and labs.
"""
import os, sys
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

HERE=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,HERE)
import course_data as C
from data_domain1 import DOMAIN1; from data_domain2 import DOMAIN2
from data_domain3 import DOMAIN3; from data_domain4 import DOMAIN4
from data_domain5 import DOMAIN5
ACT=DOMAIN1+DOMAIN2+DOMAIN3+DOMAIN4+DOMAIN5
import prodoc
def _find_repo(start):
    env=os.environ.get("COURSE_REPO")
    if env and os.path.isdir(env): return env
    d=start
    for _ in range(8):
        d=os.path.dirname(d)
        if os.path.isdir(os.path.join(d,"courseware")) and os.path.isdir(os.path.join(d,"labs")): return d
    return os.path.dirname(os.path.dirname(HERE))
REPO=_find_repo(HERE); ASSETS=os.path.join(os.path.dirname(HERE),"assets")

def _concept_str(c):
    return f"{c[0]} — {c[1]}" if isinstance(c,tuple) else str(c)

# ---------------- block DSL (single content stream → MD + DOCX) ----------------
B=[]
def h1(t): B.append(("h1",t))
def h2(t): B.append(("h2",t))
def h3(t): B.append(("h3",t))
def p(t):  B.append(("p",t))
def bullets(xs): B.append(("bullets",[_concept_str(x) for x in xs]))
def steps(xs): B.append(("steps",xs))
def code(t): B.append(("code",t))
def note(t): B.append(("note",t))
def rule(): B.append(("rule",))
def img(path, caption): B.append(("img", path, caption))

def lab_dir(a):
    import re
    sl=re.sub(r"[^a-z0-9]+","-",a["title"].lower()).strip("-")
    return f"labs/lab-{a['num']:02d}-{sl}"

# ---------------- content ----------------
h1("Introduction")
p(f"This Learner Guide accompanies the WSQ course {C.TITLE} ({C.COURSE_CODE}), conducted by {C.ORG}. "
  "It provides step-by-step instructions for all 12 hands-on labs, organised by the four course topics, "
  f"and is aligned to the Skills Framework TSC {C.TSC_TITLE} ({C.TSC_CODE}) under the Built Environment "
  "Skills Framework — abilities A1–A5 and knowledge K1–K5.")
p("Use this guide alongside the course slides and the lab folders in the labs/ directory of the course "
  "repository. Each lab folder contains this guide's instructions as a README.md and a PDF, together with "
  "the Autodesk Revit file(s) used in that lab. The final assessment is open book: the slides, this "
  "Learner Guide and approved materials may be used.")

h1("Course Learning Outcomes")
bullets(C.LEARNING_OUTCOMES)

h1("Skills Framework Mapping")
h3("TSC Abilities (assessed in the Practical Performance)")
bullets(C.ABILITIES)
h3("TSC Knowledge (assessed in the Written Assessment)")
bullets(C.KNOWLEDGE)

h1("Before You Start — Environment Setup")
h3("What you need")
bullets([
 "Autodesk Revit (a recent release — the labs use the Architecture tools; the free 30-day trial or an education licence from autodesk.com works).",
 "A Windows PC that meets the Revit system requirements (Revit does not run natively on macOS — use Boot Camp/Parallels or a lab machine).",
 "The course lab files: download them from the LMS/TMS portal (https://lms-tms.tertiaryinfotech.com) or copy the labs/ folder from the course repository.",
 "Each lab folder contains the Revit model(s) it uses — e.g. LittleHouse.rvt, ModelCreation.rvt and the door/window/wall tag families (RFA).",
])
h3("Launch and verify Revit")
p("Start Revit from the Windows Start menu. On the Home page you should see Models (New / Open) and Families. "
  "Create a test project from the Architectural Template — if the template list is empty, install the "
  "Revit content packs or point Revit at the template folder under File Locations in the Options dialog.")
h3("Conventions used in every lab")
bullets([
 "Ribbon paths are written as Tab ▸ Panel ▸ Tool, e.g. Architecture ▸ Build ▸ Wall.",
 "Steps assume the metric architectural template unless the lab says otherwise.",
 "Save your work as <lab-number>-<your-name>.rvt inside the lab folder so the trainer can review it.",
 "If a tool is greyed out, check the active view type — many tools only work in a plan, elevation or 3D view.",
 "Press Esc twice to exit any active tool; Ctrl+Z undoes the last action.",
])

# ---------------- per-topic, per-lab ----------------
for t in C.TOPICS:
    h1(f"Topic {t['code']} — {t['title']}  ({t['weighting']})")
    p(t["subtitle"])
    h3("Key concepts")
    bullets(t["concepts"])
    for a in [x for x in ACT if x["topic"]==t["num"]]:
        h2(f"Lab {a['num']} — {a['title']}")
        p(f"Learning outcome: {a['objective']}.")
        p(f"Goal: {a['desc']}")
        h3("Workflow")
        img(f"courseware/assets/lg/lab-{a['num']:02d}.png",
            f"Lab {a['num']} workflow — {a['title']}")
        h3("What you'll build")
        p(a["build"]+f"   (Tools: {a['services']}.)")
        if a.get("files"):
            h3("Files for this lab")
            bullets([f"{f} — in {lab_dir(a)}/" for f in a["files"]])
        h3("Step-by-step")
        steps(list(a["steps"]))
        h3("Test it")
        p(a["test"])
        note(f"This lab's instructions, PDF and Revit file(s) are in {lab_dir(a)}/.")
        rule()

h1("Assessment Preparation")
bullets([
 "First pass: complete every lab in Revit, comparing your result with the Test-it check.",
 "Second pass: redo the labs from memory until the ribbon paths and workflows are automatic.",
 "Review the Key Concepts of each topic — the Written Assessment (SAQ, 60 min) tests knowledge K1–K5.",
 "The Practical Performance (90 min) tests abilities A1–A5 with hands-on Revit tasks drawn from the labs.",
 "Both assessments are open book: bring the slides and this Learner Guide.",
 f"Sharpen your readiness with the practice exams at {C.PRACTICE_EXAM_URL}.",
])

h1("Glossary")
gl=[
 ("BIM","Building Information Modeling — a single coordinated virtual building model that drives every drawing, view and schedule."),
 ("Parametric change engine","Revit's coordination mechanism: a change made anywhere updates every view, sheet and schedule."),
 ("Level","A horizontal datum plane for a storey or reference height (e.g. sill level); floor plans attach to levels."),
 ("Grid","An annotation datum used to organise the design; columns can be placed at grid intersections."),
 ("Toposurface","A topographical surface defined by points or imported data, used for site modeling."),
 ("Building pad","A flat pad sketched on a toposurface that cuts the terrain to level ground for the building."),
 ("Mass","A conceptual volume (family-based or in-place) used for early design studies; can generate walls, floors and roofs."),
 ("Family","A group of elements with a common set of properties: system families, loadable families (RFA) and in-place families."),
 ("Type / Instance","A type defines shared parameters for all its elements; an instance carries the parameters of one placed element."),
 ("Curtain wall","A wall type made of panels, curtain grids and mullions."),
 ("Callout view","An enlarged view of part of a parent view, linked by the callout tag."),
 ("Section view","A view that cuts through the model along a drawn section line."),
 ("Dependent view","A duplicate view that stays synchronised with its primary view — used to split a large plan across sheets."),
 ("Room","A subdivision of space bounded by room-bounding elements; Revit computes its perimeter, area and volume."),
 ("Schedule","A live tabular view of model data (e.g. a door schedule) created with Schedule/Quantities."),
 ("Sheet","A drawing sheet with a title block; placed views become viewports and form the construction document set."),
 ("Workset","A subdivision of a workshared project that lets team members edit a central model simultaneously."),
 ("RVT / RFA / RTE","Revit file types: project, loadable family and project template respectively."),
]
B.append(("dl",gl))

# ---------------- render Markdown ----------------
def _anchor(txt):
    return "".join(ch.lower() if ch.isalnum() else ("-" if ch in " -" else "") for ch in txt)

def render_md():
    out=[f"# {C.TITLE} — Learner Guide",""]
    out.append(f"**WSQ Course Code:** {C.COURSE_CODE}  |  **Conducted by:** {C.ORG} ({C.UEN.replace('UEN: ','UEN ')})  |  **Version {C.VERSION} · {C.VERSION_DATE}**")
    out.append("")
    out.append("## Contents"); out.append("")
    for kind,*rest in B:
        if kind=="h1": out.append(f"- [{rest[0]}](#{_anchor(rest[0])})")
        elif kind=="h2": out.append(f"  - [{rest[0]}](#{_anchor(rest[0])})")
    out.append("")
    for kind,*rest in B:
        if kind=="h1": out+=["",f"## {rest[0]}",""]
        elif kind=="h2": out+=["",f"### {rest[0]}",""]
        elif kind=="h3": out+=[f"**{rest[0]}**",""]
        elif kind=="p": out+=[rest[0],""]
        elif kind=="bullets": out+=[f"- {x}" for x in rest[0]]+[""]
        elif kind=="steps":
            for i,(instr,cmd) in enumerate(rest[0],1):
                out.append(f"{i}. {instr}")
                if cmd: out+=["",f"   > `{cmd}`",""]
            out.append("")
        elif kind=="code": out+=["```",rest[0],"```",""]
        elif kind=="img": out+=[f"![{rest[1]}]({rest[0]})","",f"*{rest[1]}*",""]
        elif kind=="note": out+=[f"> **Note:** {rest[0]}",""]
        elif kind=="rule": out+=["---",""]
        elif kind=="dl":
            for term,defn in rest[0]: out.append(f"- **{term}** — {defn}")
            out.append("")
    return "\n".join(out)

MD_OUT=os.path.join(REPO,f"LG-{C.SHORT_TITLE}.md")
with open(MD_OUT,"w") as f: f.write(render_md())
print("Saved",MD_OUT)

# ---------------- render DOCX ----------------
BRAND=RGBColor(0x1F,0x6F,0xEB); DARK=RGBColor(0x11,0x18,0x27); GREY=RGBColor(0x55,0x5B,0x66)
INKCODE=RGBColor(0x0B,0x30,0x60)
doc=Document()
normal=doc.styles["Normal"]; normal.font.name="Arial"; normal.font.size=Pt(11)
prodoc.style_headings(doc)
prodoc.add_cover_page(doc,"LEARNER GUIDE",C.TITLE,C.VERSION.lstrip("v"),
                      org_logo=os.path.join(ASSETS,"tertiary-infotech-logo.png"),
                      course_logo=None, course_code=C.COURSE_CODE)
prodoc.add_version_control(doc,[
 ("11","16 July 2020","Legacy master deck and materials (Architecture Drawing with Revit).",C.TRAINER),
 (C.VERSION.lstrip("v"),C.VERSION_DATE,"Full regeneration in the single-source pipeline: 12 step-by-step labs with reusable Revit models (LittleHouse.rvt, ModelCreation.rvt, tag families), Skills Framework mapping section, environment setup, assessment preparation and glossary.",C.TRAINER),
])
prodoc.add_toc(doc)

def code_para(text):
    for line in text.split("\n"):
        para=doc.add_paragraph()
        r=para.add_run(line); r.font.name="Consolas"; r.font.size=Pt(9.5); r.font.color.rgb=INKCODE

for kind,*rest in B:
    if kind=="h1": doc.add_heading(rest[0],level=1)
    elif kind=="h2": doc.add_heading(rest[0],level=2)
    elif kind=="h3":
        para=doc.add_paragraph(); r=para.add_run(rest[0]); r.bold=True; r.font.size=Pt(11); r.font.color.rgb=BRAND
    elif kind=="p": doc.add_paragraph(rest[0])
    elif kind=="bullets":
        for x in rest[0]: doc.add_paragraph(x,style="List Bullet")
    elif kind=="steps":
        # manual numbering (restarts at 1 for every lab — Word list styles would
        # otherwise chain all labs into one 1..N sequence)
        from docx.shared import Inches as _In
        for i,(instr,cmd) in enumerate(rest[0],1):
            para=doc.add_paragraph()
            pf=para.paragraph_format
            pf.left_indent=_In(0.35); pf.first_line_indent=_In(-0.35); pf.space_after=Pt(3)
            rr=para.add_run(f"{i}."); rr.bold=True
            para.add_run("  "+instr)
            if cmd:
                cpar=doc.add_paragraph(); cpf=cpar.paragraph_format
                cpf.left_indent=_In(0.5); cpf.space_after=Pt(6)
                cr=cpar.add_run(cmd); cr.font.name="Consolas"; cr.font.size=Pt(9.5); cr.font.color.rgb=INKCODE
    elif kind=="img":
        path=os.path.join(REPO,rest[0])
        if os.path.exists(path):
            from docx.shared import Inches as _In
            try:
                from PIL import Image as _Img
                with _Img.open(path) as im: ar=im.size[0]/im.size[1]
            except Exception: ar=2.0
            w=min(5.8, 2.2*ar) if ar<3.2 else 6.0
            kw={"width":_In(w)}
            para=doc.add_paragraph(); para.alignment=WD_ALIGN_PARAGRAPH.CENTER
            para.add_run().add_picture(path,**kw)
            cap=doc.add_paragraph(); cap.alignment=WD_ALIGN_PARAGRAPH.CENTER
            cr=cap.add_run(rest[1]); cr.italic=True; cr.font.size=Pt(9); cr.font.color.rgb=GREY
    elif kind=="code": code_para(rest[0])
    elif kind=="note":
        para=doc.add_paragraph(); r=para.add_run("Note: "); r.bold=True; r.font.color.rgb=BRAND
        para.add_run(rest[0]).font.size=Pt(10)
    elif kind=="rule": doc.add_paragraph("")
    elif kind=="dl":
        for term,defn in rest[0]:
            para=doc.add_paragraph(style="List Bullet")
            r=para.add_run(term+" — "); r.bold=True; para.add_run(defn)

prodoc.add_page_numbers(doc)
prodoc.enable_update_fields(doc)
DOCX_OUT=os.path.join(REPO,"courseware",f"LG-{C.SHORT_TITLE}.docx")
doc.save(DOCX_OUT)
print("Saved",DOCX_OUT)

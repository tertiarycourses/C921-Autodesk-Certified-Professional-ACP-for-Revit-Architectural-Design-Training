#!/usr/bin/env python3
"""Generate the labs/ tree from the single source (course_data + data_domainN).

Each lab gets its OWN folder  labs/lab-NN-slug/  containing:
  - README.md            step-by-step instruction (Markdown)
  - Lab-NN-<slug>.docx   the same instruction as a formatted document
  - Lab-NN-<slug>.pdf    rendered from the DOCX by LibreOffice (run after this script)
  - the Autodesk Revit file(s) the lab uses (copied from labs/_assets)

labs/README.md is the index. Everything is derived from the data files so the
labs can never drift from the deck / LP / LG.
"""
import os, re, shutil, subprocess, sys
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import course_data as C
from data_domain1 import DOMAIN1; from data_domain2 import DOMAIN2
from data_domain3 import DOMAIN3; from data_domain4 import DOMAIN4
from data_domain5 import DOMAIN5
ACT = DOMAIN1 + DOMAIN2 + DOMAIN3 + DOMAIN4 + DOMAIN5

def _find_repo(start):
    env = os.environ.get("COURSE_REPO")
    if env and os.path.isdir(env): return env
    d = start
    for _ in range(8):
        d = os.path.dirname(d)
        if os.path.isdir(os.path.join(d, "courseware")) and os.path.isdir(os.path.join(d, "labs")):
            return d
    return os.path.dirname(os.path.dirname(HERE))
REPO = _find_repo(HERE)
LABS = os.path.join(REPO, "labs")
ASSETS = os.path.join(LABS, "_assets")

BRAND = RGBColor(0x1F, 0x6F, 0xEB); GREY = RGBColor(0x55, 0x5B, 0x66)
TEALC = RGBColor(0x0E, 0x7A, 0x53)

def slug(t):
    s = re.sub(r"[^a-z0-9]+", "-", t.lower()).strip("-")
    return re.sub(r"-{2,}", "-", s)

TOPICS = {t["num"]: t for t in C.TOPICS}

index = [f"# {C.TITLE} — Hands-On Labs", "",
         f"**WSQ Course Code:** {C.COURSE_CODE} · **{C.ORG}** ({C.UEN}) · Version {C.VERSION}", "",
         "Each lab folder contains the Autodesk Revit file(s) used, a `README.md` "
         "instruction and the same instruction as a PDF. Work through the labs in order — "
         "they follow the course topics.", "",
         "| Lab | Topic | Title | Revit file(s) |", "|---|---|---|---|"]

for a in ACT:
    sl = slug(a["title"]); dirname = f"lab-{a['num']:02d}-{sl}"
    ldir = os.path.join(LABS, dirname); os.makedirs(ldir, exist_ok=True)
    t = TOPICS[a["topic"]]
    files = a.get("files", [])
    for f in files:
        src = os.path.join(ASSETS, f)
        if os.path.exists(src): shutil.copy2(src, os.path.join(ldir, f))
    # ---------- README.md ----------
    md = [f"# Lab {a['num']} — {a['title']}", "",
          f"**Course:** {C.TITLE} ({C.COURSE_CODE}) · **Topic {t['code']}: {t['title']}**", "",
          f"**Learning outcome:** {a['objective']}", "",
          "## Goal", "", a["desc"], "",
          "## You'll build", "", f"{a['build']}", "",
          f"**Tools:** {a['services']}", ""]
    if files:
        md += ["## Files in this lab", ""]
        md += [f"- `{f}` — open in Autodesk Revit" for f in files] + [""]
    md += ["## Step-by-step", ""]
    for i, (instr, cmd) in enumerate(a["steps"], 1):
        md.append(f"{i}. {instr}")
        if cmd: md += ["", f"   > `{cmd}`", ""]
    md += ["", "## Test it", "", a["test"], "",
           "---", f"*© 2026 {C.ORG}. Sample Revit models © their respective authors (MIT licence — see labs/_assets).*", ""]
    with open(os.path.join(ldir, "README.md"), "w") as f:
        f.write("\n".join(md))
    # ---------- DOCX (→ PDF later) ----------
    doc = Document()
    n = doc.styles["Normal"]; n.font.name = "Arial"; n.font.size = Pt(11)
    h = doc.add_paragraph(); r = h.add_run(f"Lab {a['num']} — {a['title']}")
    r.font.size = Pt(20); r.bold = True; r.font.color.rgb = BRAND
    sub = doc.add_paragraph()
    r = sub.add_run(f"{C.TITLE} ({C.COURSE_CODE}) · Topic {t['code']}: {t['title']} · {C.ORG}")
    r.font.size = Pt(9.5); r.font.color.rgb = GREY
    def H2(x):
        p = doc.add_paragraph(); rr = p.add_run(x); rr.bold = True
        rr.font.size = Pt(13); rr.font.color.rgb = BRAND; p.space_before = Pt(10)
    H2("Goal"); doc.add_paragraph(a["desc"])
    H2("You'll build"); doc.add_paragraph(a["build"])
    p = doc.add_paragraph(); p.add_run("Tools: ").bold = True; p.add_run(a["services"])
    if files:
        H2("Files in this lab")
        for f in files: doc.add_paragraph(f + "  (open in Autodesk Revit)", style="List Bullet")
    H2("Step-by-step")
    for i, (instr, cmd) in enumerate(a["steps"], 1):
        p = doc.add_paragraph(style="List Number"); p.add_run(instr)
        if cmd:
            cp = doc.add_paragraph(); rr = cp.add_run("      " + cmd)
            rr.font.name = "Consolas"; rr.font.size = Pt(9.5); rr.font.color.rgb = TEALC
    H2("Test it"); doc.add_paragraph(a["test"])
    f = doc.add_paragraph(); r = f.add_run(f"© 2026 {C.ORG} · {C.UEN}")
    r.font.size = Pt(8.5); r.font.color.rgb = GREY
    doc.save(os.path.join(ldir, f"Lab-{a['num']:02d}-{sl}.docx"))
    index.append(f"| {a['num']:02d} | {t['code']} {t['title']} | [{a['title']}]({dirname}/README.md) | {', '.join(files) if files else '—'} |")

supplement = getattr(C, "SUPPLEMENTARY_PRACTICE", None)
if supplement:
    index += ["", "## Supplementary practice", "",
              f"[{supplement['title']}]({supplement['path']}) provides {supplement['summary']} "
              f"{supplement['delivery']}"]

index += ["", "## Attribution", "",
          "Sample Revit models and tag families are reused from these MIT-licensed repositories:", "",
          "- [ADN-DevTech/RevitTrainingMaterial](https://github.com/ADN-DevTech/RevitTrainingMaterial) — `LittleHouse.rvt`, `ModelCreation.rvt`",
          "- [PacktPublishing/Autodesk-Revit---beginner-to-an-intermediate-level](https://github.com/PacktPublishing/Autodesk-Revit---beginner-to-an-intermediate-level) — door/window/wall tag families",
          "- [chuongmep/RevitAPI_EveryDay](https://github.com/chuongmep/RevitAPI_EveryDay) — further Revit API practice, for learners who want to automate Revit",
          "", "Licence texts are in `labs/_assets/`.", ""]
with open(os.path.join(LABS, "README.md"), "w") as f:
    f.write("\n".join(index))
print(f"Generated {len(ACT)} lab folders under {LABS}")

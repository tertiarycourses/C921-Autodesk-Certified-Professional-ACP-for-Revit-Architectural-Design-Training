# Architecture Drawing with Revit

**WSQ Course Code:** TGS-2021004287 · **Tertiary Infotech Academy Pte Ltd** (UEN 201200696W)

Courseware repository for the 2-day WSQ course *Architecture Drawing with Revit*, aligned to
the Skills Framework TSC **Technical Drawing (BEV-TDR-3005-1.1-1)** under the Built
Environment Skills Framework.

📚 Course page: <https://www.tertiarycourses.com.sg/wsq-architecture-drawing-with-revit.html>

## What's here

| Path | Contents |
|---|---|
| `courseware/` | **Architecture Drawing with Revit-v12.pptx** (123-slide trainer deck) + PDF, **LP-Architecture Drawing with Revit.docx/pdf** (Lesson Plan), **LG-Architecture Drawing with Revit.docx/pdf** (Learner Guide) |
| `LG-Architecture Drawing with Revit.md` | Markdown mirror of the Learner Guide |
| `labs/` | 12 hands-on labs — one folder per lab, each with `README.md`, a PDF instruction and the Autodesk Revit file(s) used |
| `.claude/` | The single-source build pipeline (`course_data.py` + `data_domain1..4.py` drive the deck, LP, LG and labs) |

## Course outline

| Topic | TSC mapping | Labs |
|---|---|---|
| 1 · Design Modeling in Revit | A1, A2 · K1, K2 | 1–4 (project & levels, terrain & pad, massing & materials, rendering) |
| 2 · Part Lists for Modeling in Revit | A3 · K3 | 5–8 (walls, doors & windows, floor & roof, stairs & railings) |
| 3 · Model Documentation | A4 · K4 | 9–11 (dimensions, rooms & color fill, section & callout views) |
| 4 · Design Specification | A5 · K5 | 12 (families, tags, schedule & drawing sheets) |

**Learning outcomes:** produce and visualise 2D/3D technical drawings (LO1), create part
lists for modeling (LO2), assist in design prototyping and create design documentation
(LO3), and produce design specification (LO4) — all using Autodesk Revit.

**Assessment:** Written Assessment (SAQ, 60 min, K1–K5) + Practical Performance (90 min,
A1–A5), open book. Assessment papers are confidential and are not in this repository.

## Labs

Each lab folder is self-contained: open the Revit file(s), follow `README.md` (or the PDF).
See [labs/README.md](labs/README.md) for the full index.

Sample Revit models and tag families are reused from these MIT-licensed repositories:
[ADN-DevTech/RevitTrainingMaterial](https://github.com/ADN-DevTech/RevitTrainingMaterial),
[PacktPublishing/Autodesk-Revit---beginner-to-an-intermediate-level](https://github.com/PacktPublishing/Autodesk-Revit---beginner-to-an-intermediate-level),
with [chuongmep/RevitAPI_EveryDay](https://github.com/chuongmep/RevitAPI_EveryDay) as
further reading for Revit API automation. Licence texts are in `labs/_assets/`.

## Rebuilding the courseware

```bash
# one command: PPT + LP + LG as DOCX + PDF, with page-numbered TOCs
bash .claude/skills/courseware-build/build/build_courseware.sh

# labs (folders, README.md, DOCX/PDF instructions)
python3 .claude/skills/courseware-build/build/generate_labs.py
```

All artifacts are generated from one content module
(`.claude/skills/courseware-build/build/course_data.py` + `data_domain1..4.py`), so the
deck, Lesson Plan, Learner Guide and labs can never drift apart.

---
© 2026 Tertiary Infotech Academy Pte Ltd. All rights reserved. · <https://www.tertiarycourses.com.sg>

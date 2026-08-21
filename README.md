# Architecture Drawing with Revit

Build coordinated architectural models, drawings, schedules, and construction-document sheets through a practical WSQ Revit workflow.

| Course detail | Information |
|---|---|
| Course code | `TGS-2021004287` |
| Programme | WSQ |
| Duration | 2 days / 16 hours |
| Skills Framework | Technical Drawing (`BEV-TDR-3005-1.1-1`) |
| Registration | [View course details and register](https://www.tertiarycourses.com.sg/wsq-architecture-drawing-with-revit.html) |
| Funding | Up to 70% course-fee subsidy for eligible learners/employers. Eligibility, funding period, attendance, assessment, and other terms apply; check the registration page for current details. |

## About the course

This beginner-friendly course develops practical Building Information Modeling skills in Autodesk Revit. Learners create and visualise architectural elements, coordinate model information across views, produce live schedules, and assemble professional drawing sheets. The courseware is aligned to the Skills Framework Technical Drawing TSC and its assessed abilities A1-A5 and knowledge K1-K5.

## Learning outcomes

By the end of the course, learners will be able to:

- produce and visualise 2D and 3D technical drawings using Revit;
- create part lists for modelling using Revit;
- assist in design prototyping and create design documentation; and
- produce design specifications using Revit.

## Topics covered

| Topic | TSC mapping | Main coverage |
|---|---|---|
| 1. Design Modeling in Revit | A1, A2; K1, K2 | BIM, interface, site design, massing, materials, and rendering |
| 2. Part Lists for Modeling in Revit | A3; K3 | Levels, grids, walls, doors, windows, floors, roofs, stairs, railings, and components |
| 3. Model Documentation | A4; K4 | Dimensions, rooms, area plans, colour fills, sections, callouts, and dependent views |
| 4. Design Specification | A5; K5 | Families, tags, schedules, sheets, linked references, worksharing, and project management |

## Labs

The 12 core labs are self-contained and aligned to the Learner Guide and assessments:

1. [Create a Project and Add Levels](labs/lab-01-create-a-project-and-add-levels/README.md)
2. [Create a Terrain and Building Pad](labs/lab-02-create-a-terrain-and-building-pad/README.md)
3. [Create an In-Place Mass and Apply Materials](labs/lab-03-create-an-in-place-mass-and-apply-materials/README.md)
4. [Render a Photorealistic View](labs/lab-04-render-a-photorealistic-view/README.md)
5. [Create Walls](labs/lab-05-create-walls/README.md)
6. [Place Doors and Windows](labs/lab-06-place-doors-and-windows/README.md)
7. [Create a Floor and a Roof by Footprint](labs/lab-07-create-a-floor-and-a-roof-by-footprint/README.md)
8. [Create Stairs and Railings](labs/lab-08-create-stairs-and-railings/README.md)
9. [Add Dimensions to the Model](labs/lab-09-add-dimensions-to-the-model/README.md)
10. [Create Rooms, an Area Plan and a Color Fill Legend](labs/lab-10-create-rooms-an-area-plan-and-a-color-fill-legend/README.md)
11. [Create Section, Callout and Dependent Views](labs/lab-11-create-section-callout-and-dependent-views/README.md)
12. [Families, Tags, a Schedule and Drawing Sheets](labs/lab-12-families-tags-a-schedule-and-drawing-sheets/README.md)

An optional [Revit 2025 Practice Set](labs/revit-2025-practice-set/README.md) adds staged checkpoints for levels, walls, dimensions, doors, components, kitchens, lights, schedules, images, and linked references. Its 658 MB binary asset pack is distributed through the learner Drive Labs folder; the public repository contains the instructions and integrity manifest only.

## Public package contents

| Path | Contents |
|---|---|
| `courseware/` | Version 12 trainer slides (PPTX/PDF), Learner Guide (DOCX/PDF), and Lesson Plan (DOCX/PDF) |
| `LG-Architecture Drawing with Revit.md` | Markdown mirror of the Learner Guide |
| `labs/` | Core lab instructions, PDFs, reusable Revit models/families, and supplementary practice documentation |
| `.claude/skills/courseware-build/` | Single-source build data and deterministic generators for the aligned artifacts |

## Assessment

The course uses an open-book Written Assessment (short-answer questions) and Practical Performance assessment. Learner question papers and trainer answer keys are deliberately excluded from this public repository and are distributed only through the controlled course-delivery workflow.

## Distribution boundary

This public repository contains learner-facing courseware, core lab resources, and build sources. It excludes credentials, local environment files, assessments and answer keys, legacy/reference source material, and large user-supplied practice binaries. Those private or delivery-only assets must not be added to public commits.

## Rebuilding the courseware

```bash
bash .claude/skills/courseware-build/build/build_courseware.sh
python3 .claude/skills/courseware-build/build/generate_labs.py
```

All core artifacts are driven by `.claude/skills/courseware-build/build/course_data.py` and `data_domain1.py` through `data_domain4.py` so the deck, Lesson Plan, Learner Guide, and assessed labs stay aligned.

## Provider

Developed and delivered by [Tertiary Infotech Academy Pte Ltd](https://www.tertiarycourses.com.sg/) (UEN 201200696W).

---
© 2026 Tertiary Infotech Academy Pte Ltd. All rights reserved.

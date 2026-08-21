"""
SINGLE SOURCE OF TRUTH — WSQ Architecture Drawing with Revit (TGS-2021004287).

Every artifact (PPT, LP, LG, LG.md, labs index) is generated from this file plus
data_domain1..4.py so they stay 100% aligned. The course material is aligned to
the Skills Framework TSC "Technical Drawing" (BEV-TDR-3005-1.1-1) abilities
A1–A5 and knowledge K1–K5 so learners who take the course can pass the WSQ
assessment (WA SAQ + PP).
"""

# ------------------------------------------------------------------ metadata
TITLE        = "Architecture Drawing with Revit"
SHORT_TITLE  = "Architecture Drawing with Revit"   # used in output filenames
COURSE_CODE  = "TGS-2021004287"
VERSION      = "v12"
VERSION_DATE = "18 August 2026"
ORG          = "Tertiary Infotech Academy Pte Ltd"
UEN          = "UEN: 201200696W"
TRAINER      = "Dr Alfred Ang"
DAYS         = 2

# ------------------------------------------------------------------ skills framework
TSC_TITLE = "Technical Drawing"
TSC_CODE  = "BEV-TDR-3005-1.1-1"
ABILITIES = [
    "A1: Read and visualise technical drawings and specifications according to briefs",
    "A2: Produce two-dimensional (2D) and three-dimensional (3D) technical drawings and specifications based on input from stakeholders",
    "A3: Create part lists for new designs to facilitate technical drawing and specifications",
    "A4: Assist with the development and construction of new designs' prototypes",
    "A5: Produce drawings and specifications that conform to the requirements of relevant standards for discipline-specific uses",
]
KNOWLEDGE = [
    "K1: Symbols, standards and conventions used in technical drawings and specifications within one's field and region",
    "K2: Methods of technical drawing by instruments and digital systems",
    "K3: Types of technical drawings and specifications",
    "K4: Fundamentals of design documentation",
    "K5: Concepts of information technology (IT) to facilitate the usage of technical drawing software",
]

# ------------------------------------------------------------------ outcomes
LEARNING_OUTCOMES = [
    "LO1: Produce and visualise 2D/3D technical drawings using Revit",
    "LO2: Create part lists for modeling using Revit",
    "LO3: Assist in design prototyping and create design documentation",
    "LO4: Produce design specification using Revit",
]

# ------------------------------------------------------------------ topics (= skills domains)
TOPICS = [
    dict(num=1, code="01",
         title="Design Modeling in Revit",
         subtitle="BIM & the Revit platform · User interface · Site design & toposurfaces · Massing · Materials · Rendering",
         weighting="A1, A2 · K1, K2",
         concepts=[
            ("BIM platform", "Revit supports design, drawings and schedules for building information modeling — every sheet, view and schedule presents the same virtual building model."),
            ("Parametric change engine", "A change made anywhere — model views, sheets, schedules, sections, plans — is coordinated automatically everywhere else."),
            ("Revit user interface", "Ribbon, Application Menu, Quick Access Toolbar, Project Browser, Properties palette, Options Bar and View Control Bar."),
            ("Site design", "Sketch a toposurface, then add property lines, a building pad, parking and site components; present it in 3D or rendered views."),
            ("Massing studies", "Conceptual mass families and in-place masses let you study volumes, zoning and floor-area ratio before detailed modeling."),
            ("Materials & rendering", "Materials control graphics, appearance, thermal and physical data; the Render tool produces photorealistic images of the model."),
         ]),
    dict(num=2, code="02",
         title="Part Lists for Modeling in Revit",
         subtitle="Levels & grids · Stacked, basic and curtain walls · Doors & windows · Roofs · Ceilings · Floors & openings · Stairs · Columns",
         weighting="A3 · K3",
         concepts=[
            ("Levels & grids", "Levels are datums for each storey or reference height; grids are annotation elements that organise the design — add columns at grid intersections."),
            ("Wall types", "Basic walls, stacked walls (two or more subwalls of different thickness) and curtain walls with grids, panels and mullions."),
            ("Doors & windows", "Hosted components that automatically cut their opening; press Spacebar to flip the swing before placement."),
            ("Roofs & ceilings", "Create roofs by footprint, extrusion, sloped glazing or from a mass; place ceilings automatically inside walls or by sketch."),
            ("Floors & openings", "Sketch floor boundaries as closed loops; cut openings By Face, Vertical, or through the full height with the Shaft tool."),
            ("Stairs & railings", "Assemble runs, landings, supports and railings in stair assembly edit mode, in plan or 3D views."),
         ]),
    dict(num=3, code="03",
         title="Model Documentation",
         subtitle="Dimensions · Rooms · Area plans · Furniture plans · Color fill legends · Dependent views · Object styles · Callout & section views",
         weighting="A4 · K4",
         concepts=[
            ("Dimensions", "Temporary dimensions appear while placing; permanent dimensions (aligned, linear, angular, radial, arc length) document the design and print on sheets."),
            ("Rooms", "Rooms are subdivisions bounded by walls, floors, roofs and ceilings; Revit computes perimeter, area and volume, and room separation lines subdivide open space."),
            ("Area plans", "Area schemes and boundary lines measure gross/rentable areas per level, created from the Room & Area panel."),
            ("Color fill legends", "Color schemes paint rooms or areas in plan views; the legend provides the key and is edited from the Scheme panel."),
            ("Views for a purpose", "Duplicate (with detailing / as dependent) to make furniture plans, callouts of wall details and building sections."),
            ("Object styles & visibility", "Object Styles set project-wide line weight, colour, pattern and material per category; Visibility/Graphics overrides them per view."),
         ]),
    dict(num=4, code="04",
         title="Design Specification",
         subtitle="System, loadable & in-place families · Type catalogs · Detail components · Schedules · Drawing sheets · Worksharing · CAD links · Project management",
         weighting="A5 · K5",
         concepts=[
            ("Three kinds of families", "System families (walls, roofs, floors), loadable families (doors, windows, furniture, title blocks — RFA files) and in-place families for one-off elements."),
            ("Type catalogs", "Load only the family types you need to keep the project small and the Type Selector short."),
            ("Schedules", "Schedule/Quantities lists building components; choose fields, filter, sort, group and format — the schedule is live model data."),
            ("Drawing sheets", "A construction document set is composed of sheets; each placed view becomes a viewport with a title block, then print or export to PDF."),
            ("Worksharing", "Team members share a central model and work simultaneously in local copies organised by worksets."),
            ("Link & import CAD", "Link or import DWG/DXF data, acquire or publish shared coordinates, audit the model and transfer project standards."),
         ]),
]

# ------------------------------------------------------------------ day themes (8 training hours/day)
DAY_THEMES = {
    1: "Design Modeling & Building Elements",
    2: "Documentation, Specification & Assessment",
}

# ------------------------------------------------------------------ assessment
ASSESSMENT = dict(
    written="Written Assessment (WA) — Short-Answer Questions (SAQ), 1 hour, open book.",
    practical="Practical Performance (PP) — hands-on Revit modeling and documentation tasks, 1.5 hours, open book.",
    note="A minimum of 75% attendance is required to be eligible for assessment and funding.",
)

# ------------------------------------------------------------------ links
PRACTICE_EXAM_URL = "https://exams.tertiaryinfotech.com"
LMS_URL = "https://lms-tms.tertiaryinfotech.com"
RECOMMENDED = [
    "WSQ - Application of BIM using Revit",
    "WSQ - Technical Drawing with AutoCAD",
    "WSQ - Product Design with Fusion 360",
    "WSQ - AutoCAD Civil 3D for Infrastructure Design",
    "WSQ - Autodesk Certified Professional (ACP) for Revit Architectural Design",
]

# Optional learner practice that supplements, but does not renumber or replace,
# the 12 assessment-aligned labs.
SUPPLEMENTARY_PRACTICE = dict(
    title="Revit 2025 Practice Set",
    path="revit-2025-practice-set/README.md",
    summary=(
        "Ten staged project checkpoints for additional practice with levels, walls, "
        "dimensions, doors, components, kitchens, lights, schedules, images, and linked "
        "references. This optional pack reinforces Labs 1, 4, 5, 6, 9, and 12 and does "
        "not replace assessed lab evidence."
    ),
    delivery=(
        "The 658 MB binary pack is supplied through the learner Drive Labs folder; "
        "GitHub contains its instructions and checksum manifest only."
    ),
)

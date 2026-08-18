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

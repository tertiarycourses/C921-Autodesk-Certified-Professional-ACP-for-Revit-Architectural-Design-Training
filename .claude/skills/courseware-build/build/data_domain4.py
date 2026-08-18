"""Topic 4 — Design Specification (A5 · K5). Lab 12."""

DOMAIN4 = [
    dict(
        num=12, topic=4,
        title="Families, Tags, a Schedule and Drawing Sheets",
        objective="produce design specification using Revit (LO4 · A5)",
        desc="Load the door, window and wall tag families supplied in the lab folder, tag the model, build a door schedule, then compose a titled drawing sheet with plan, section and schedule — the deliverable construction document.",
        build="A construction-document sheet with title block carrying the plan, a section, tags and a live door schedule.",
        services="Revit · Load Family · Tag by Category · Schedule/Quantities · Sheet",
        files=["LittleHouse.rvt", "Door Tag FR.rfa", "Window Tag.rfa", "Wall tag.rfa"],
        steps=[
            ("Load the three tag families supplied in this lab's folder.",
             "Insert ▸ Load from Library ▸ Load Family ▸ select the 3 RFA files"),
            ("Tag the doors, windows and walls in the entry-level plan.",
             "Annotate ▸ Tag ▸ Tag by Category ▸ click each element"),
            ("Create a door schedule and choose its fields.",
             "View ▸ Create ▸ Schedules ▸ Schedule/Quantities ▸ Doors ▸ add Mark, Type, Width, Height"),
            ("Sort the schedule by Mark and format the headers.",
             "Schedule Properties ▸ Sorting/Grouping ▸ Mark ▸ Formatting"),
            ("Create a sheet from a title block and rename it.",
             "View ▸ Sheet Composition ▸ Sheet ▸ A1 metric ▸ rename A101 - Plans"),
            ("Drag the plan, the section and the schedule onto the sheet and arrange the viewports.",
             "Drag views from the Project Browser onto the sheet"),
            ("Print or export the sheet to PDF as the issued document.",
             "File ▸ Print ▸ PDF driver ▸ Selected views/sheets ▸ OK"),
        ],
        test="Sheet A101 shows the plan, section and door schedule inside the title block; the schedule updates live when a door type changes, and the exported PDF matches the sheet.",
    ),
]

"""Illustrative synthetic input only. Run in a new working directory."""
from pathlib import Path
import json
from pptx import Presentation


def save(name,obj):
    Path(name).write_text(json.dumps(obj,ensure_ascii=False,indent=2),encoding="utf8")


if any(Path(f).exists() for f in ("demo.pptx","case.json","source.txt","plan.json")):
    raise SystemExit("Use a new demo directory")
Presentation().save("demo.pptx")
Path("source.txt").write_text("""Fictional bench note for a software demonstration.
Method. A fixed load was read once per scale on one bench. The reference was 50 g.
Table A. Scale A read 53 g and scale B read 51 g.
Limits. No repeatability or drift test was run.""",encoding="utf8")
save("case.json",{"case_id":"synthetic-scale-demo","output_contract":{"required":["summary","slides","sources"]}})
method = dict(source="S1",page=1,locator="Method",supports="single reading per scale, reference",
              quote="A fixed load was read once per scale on one bench. The reference was 50 g.")
measurement = dict(source="S1",page=1,locator="Table A",supports="readings and ordering against reference",
                   quote="Scale A read 53 g and scale B read 51 g.")
limit = dict(source="S1",page=1,locator="Limits",supports="no precision or drift inference",
             quote="No repeatability or drift test was run.")
title1 = "How close was each scale to 50 g?"
title2 = "Scale B read closer to the reference"
save("plan.json",dict(base="demo.pptx",thesis=title2,constraints=dict(count=2,seconds=50,audience="lab group"),
    fields=dict(summary="Single readings favor B for this load only."),uncertainty=["No replicate measurements."],
    changes=["Built from the example template. Table A was transcribed into editable cells."],
    slides=[
     dict(layout=2,title=title1,claim="One load gives a single check per scale.",seconds=20,
          notes="Hold the load constant so the readings have a common reference. Which reading is closer?",
          evidence=[method],items=[
          dict(slot=0,text=title1,pt=30,bold=True),
          dict(slot=1,box=[36,165,648,220],text="One fixed load on the same bench\nOne reading per scale",pt=25,gap=15),
          dict(box=[42,460,630,24],text="Illustrative data   /   Bench note, Method",pt=14,color="accent1")]),
     dict(layout=2,title=title2,claim="For this load only, B was closer.",seconds=30,
          notes="Compare each reading with the reference. One observation cannot tell us which scale is more repeatable. Repeated measurements would address that separate question.",
          evidence=[method,measurement,limit],items=[
          dict(slot=0,text=title2,pt=30,bold=True),
          dict(slot=1,rows=[["Scale","Reading","Reference"],["A","53 g","50 g"],["B","51 g","50 g"]],
               box=[42,135,636,150],pt=19),
          dict(box=[42,325,630,87],text="A single reading cannot establish repeatability or drift.",pt=22),
          dict(box=[42,460,630,24],text="Illustrative data   /   Bench note, Method, Table A and Limits",pt=14,color="accent1")])
    ]))

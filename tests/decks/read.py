"""Compares what pptx-blood reads from decks with python-pptx: `python -I read.py LIST FOLDER`.

LIST has the path of a deck on each line, and FOLDER has what `checks deck read` wrote for it, as 0.json, 1.json and so on. Where a file
offers two forms of a shape, python-pptx passes over both, so this gives it the one that PowerPoint shows.
"""

import json
import os
import sys

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.shapes.shapetree import SlideShapeFactory

MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
SHAPES = {qn(f"p:{name}") for name in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp", "contentPart")}


def elements(tree):
    for child in tree:
        if child.tag == MC + "AlternateContent":
            child = next((x for x in child if x.tag == MC + "Choice"), None)
            if child is None:
                continue
            yield from (x for x in child if x.tag in SHAPES)
        elif child.tag in SHAPES:
            yield child


def words(frame):
    lines = []
    for paragraph in frame.paragraphs:
        pieces = [x for x in paragraph._p if x.tag in (qn("a:r"), qn("a:br"), qn("a:fld")) and x.get("type") != "slidenum"]
        lines.append("".join("\v" if x.tag == qn("a:br") else x.text for x in pieces))
    return "\n".join(lines)


def described(element, parent, tally):
    shape = SlideShapeFactory(element, parent)
    out = {"name": shape.name, "text": "", "rows": [], "series": [], "categories": None}
    if shape.has_text_frame and element.tag == qn("p:sp"):
        out["text"] = words(shape.text_frame) if element.find(qn("p:txBody")) is not None else ""
        tally["texts"] += out["text"] != ""
    if getattr(shape, "has_table", False) and shape.has_table:
        out["rows"] = [[words(cell.text_frame) for cell in row.cells] for row in shape.table.rows]
        tally["cells"] += sum(map(len, out["rows"]))
    if getattr(shape, "has_chart", False) and shape.has_chart:
        try:
            plots = list(shape.chart.plots)
            series = [] if any(type(p).__name__ in ("XyPlot", "BubblePlot") for p in plots) else [(s.name, list(s.values)) for p in plots for s in p.series]
        except (ValueError, NotImplementedError):
            # A kind of chart that python-pptx doesn't know, such as an area in three dimensions.
            series = []
            tally["charts that python-pptx doesn't know"] += 1
        if series:
            out["series"] = series
            out["categories"] = [str(c) for c in plots[0].categories] if len(plots[0].categories) else None
            tally["charts"] += 1
            tally["chart values"] += sum(v is not None for _, values in out["series"] for v in values)
    out["inside"] = [described(x, shape.shapes, tally) for x in elements(element)] if element.tag == qn("p:grpSp") else []
    return out


def differences(theirs, ours, at):
    if len(theirs) != len(ours):
        yield f"{at}: {len(theirs)} shapes, and we read {len(ours)}"
        return
    for i, (a, b) in enumerate(zip(theirs, ours)):
        here = f"{at} shape {i + 1} ({a['name']!r})"
        for key in ("name", "text", "rows"):
            if a[key] != b[key]:
                yield f"{here}: {key} {a[key]!r}, and we read {b[key]!r}"
        if a["series"]:
            # python-pptx stops a series behind its last value, and we give one value for each category.
            mine = [(s["name"], s["values"]) for s in b["series"]]
            short = [(name, values[: len(v)] if all(x is None for x in values[len(v) :]) else values) for (name, values), (_, v) in zip(mine, a["series"])]
            if short != a["series"]:
                yield f"{here}: series {a['series']!r}, and we read {mine!r}"
            if a["categories"] is not None and b["categories"][: len(a["categories"])] != a["categories"]:
                yield f"{here}: categories {a['categories']!r}, and we read {b['categories']!r}"
        yield from differences(a["inside"], b["inside"], here)


def main():
    files, folder = open(sys.argv[1]).read().split("\n")[:-1], sys.argv[2]
    tally = dict.fromkeys(["decks compared", "decks that python-pptx refuses", "decks that we refuse", "slides", "notes", "texts", "cells", "charts", "chart values", "charts that python-pptx doesn't know"], 0)
    wrong = []
    for i, file in enumerate(files):
        name = os.path.basename(file)
        ours = json.load(open(f"{folder}/{i}.json")) if os.path.exists(f"{folder}/{i}.json") else None
        try:
            deck = Presentation(file)
            slides = list(deck.slides)
        except Exception as error:
            tally["decks that python-pptx refuses"] += 1
            tally["decks that we refuse"] += ours is None
            continue
        if ours is None:
            tally["decks that we refuse"] += 1
            wrong.append(f"{name}: only python-pptx reads it")
            continue
        tally["decks compared"] += 1
        if len(slides) != len(ours["slides"]):
            wrong.append(f"{name}: {len(slides)} slides, and we read {len(ours['slides'])}")
            continue
        for n, (slide, mine) in enumerate(zip(slides, ours["slides"])):
            at = f"{name} slide {n + 1}"
            tally["slides"] += 1
            theirs = [described(x, slide.shapes, tally) for x in elements(slide.shapes._spTree)]
            wrong.extend(differences(theirs, mine["shapes"], at))
            frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
            notes = None if frame is None or slide.notes_slide.notes_placeholder._element.find(qn("p:txBody")) is None else words(frame)
            tally["notes"] += notes is not None
            if notes != mine.get("notes"):
                wrong.append(f"{at}: notes {notes!r}, and we read {mine.get('notes')!r}")
            if slide.slide_layout.name != mine["layout"]:
                wrong.append(f"{at}: layout {slide.slide_layout.name!r}, and we read {mine['layout']!r}")
    for line in wrong:
        print(line[:600])
    print(json.dumps({**tally, "differences": len(wrong)}))
    return 1 if wrong else 0


if __name__ == "__main__":
    sys.exit(main())

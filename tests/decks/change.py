"""Reads changed decks with python-pptx: `python -I change.py FOLDER CHANGE...`, after sweep.ts has written them there.

It checks that python-pptx opens each one that it could open before, and that it finds what was changed.
"""

import json
import os
import sys

from pptx import Presentation

SECTIONS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
MORPH = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"


def walk(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == 6:
            yield from walk(shape.shapes)


def texts(slide):
    found = []
    for x in walk(slide.shapes):
        if x.has_text_frame:
            found.append(x.text_frame.text)
        if getattr(x, "has_table", False) and x.has_table:
            found += [cell.text for row in x.table.rows for cell in row.cells]
    return found


def notes(slide):
    return slide.notes_slide.notes_text_frame.text if slide.has_notes_slide and slide.notes_slide.notes_text_frame else None


def charts(slide):
    return [x.chart.part.partname for x in walk(slide.shapes) if getattr(x, "has_chart", False) and x.has_chart]


def pictures(slide):
    return [x.image.sha1 if x._element.blip_rId else None for x in walk(slide.shapes) if x.shape_type == 13]


def check(change, old, new, r):
    done = r["change"]
    before, after = list(old.slides), list(new.slides)
    at = done["slide"]
    for slide in after:
        texts(slide), notes(slide)
    if change == "delete":
        assert len(after) == len(before) - 1
        assert [texts(s) for s in after] == [texts(s) for i, s in enumerate(before) if i != at], "other slides"
        return
    if change == "copy":
        assert len(after) == len(before) + 1
        first, copy = after[at], after[at + 1]
        assert texts(first) == texts(copy) == texts(before[at]), "words"
        assert notes(first) == notes(copy), "notes"
        assert not set(charts(first)) & set(charts(copy)), "a shared chart"
        if first.has_notes_slide:
            assert first.notes_slide.part is not copy.notes_slide.part, "shared notes"
            assert copy.notes_slide.part.part_related_by("http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide") is copy.part, "the notes lead to the first slide"
        assert first.slide_layout.name == copy.slide_layout.name
        return
    if change == "move":
        assert [texts(s) for s in after] == [texts(before[at])] + [texts(s) for i, s in enumerate(before) if i != at]
        return
    if change == "add":
        assert len(after) == len(before) + 1
        got = [p.text_frame.text for p in after[-1].placeholders if p.has_text_frame and p.text_frame.text]
        assert len(got) == done["count"] and all(g.startswith("Filled & <") and g.endswith("\nSecond line") for g in got), got
        assert after[-1].slide_layout.name == done["note"][:-1]
        return
    if change == "mix":
        assert len(after) == done["count"]
        return
    if change.startswith(("take", "adapt")):
        source = list(Presentation(done["from"]).slides)
        if change.endswith("half"):
            source = source[::2]
        assert at == len(before) and len(after) == at + len(source) == at + done["count"], "the number of slides"
        assert [texts(s) for s in after] == [texts(s) for s in before + source], "words"
        assert [notes(s) for s in after] == [notes(s) for s in before + source], "notes"
        assert [[x.name for x in walk(s.shapes)] for s in after[at:]] == [[x.name for x in walk(s.shapes)] for s in source], "shapes"
        assert [pictures(s) for s in after[at:]] == [pictures(s) for s in source], "pictures"
        own = [x for s in after for x in charts(s)]
        assert len(set(own)) >= len({x for s in before for x in charts(s)}) + sum(len(set(charts(s))) for s in source), "a shared chart"
        if change.startswith("take"):
            assert [s.slide_layout.name for s in after[at:]] == [s.slide_layout.name for s in source], "layouts"
        else:
            last = (before[-1].slide_layout.slide_master if before else old.slide_masters[0]).part.partname
            assert all(s.slide_layout.slide_master.part.partname == last for s in after[at:]), "the master here"
        for slide in after[at:]:
            if slide.has_notes_slide:
                assert slide.notes_slide.part.part_related_by("http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide") is slide.part, "the notes lead elsewhere"
        return
    assert len(after) == len(before)
    if change in ("numbers", "grow", "shrink"):
        assert [texts(s) for s in after] == [texts(s) for s in before], "words"
        assert [charts(s) for s in after] == [charts(s) for s in before], "charts"
        return
    if change in ("shapes", "charts", "remove", "section"):
        assert [texts(s) for i, s in enumerate(after) if i != at] == [texts(s) for i, s in enumerate(before) if i != at], "other slides"
        was, now = list(before[at].shapes), list(after[at].shapes)
    if change == "shapes":
        new = now[len(was) :]
        assert [x.name for x in now[: len(was)]] == [x.name for x in was] and len(new) == done["count"], "the shapes before"
        assert [x.name for x in new] == ["New words", "New form", "New line", "New photo", "New table", "New group"]
        assert new[0].text_frame.text == new[1].text_frame.text == new[5].shapes[0].text_frame.text == "New & <shape>\nSecond line"
        assert len(new[3].image.blob) == len(new[5].shapes[1].image.blob) == 70 and new[4].table.cell(0, 1).text == "New cell" and new[4].table.first_row
        assert (new[2].left, new[2].width, new[5].shapes[1].rotation) == (2000000, 1800000, 30), "places"
        assert len({x.shape_id for x in walk(new)}) == 8 and not {x.shape_id for x in walk(new)} & {x.shape_id for x in walk(was)}, "numbers"
        return
    if change == "charts":
        new = now[len(was) :]
        assert len(new) == done["count"] == 8 and all(x.has_chart for x in new), "eight charts"
        for i, x in enumerate(new):
            plot = x.chart.plots[0]
            north, south = ("North & <1>", [3, None, -2]), ("South", [1.25, 4, 5])
            assert [str(c) for c in plot.categories] == ["Jan", "Feb & <2>", "2026"], "categories"
            assert [(s.name, list(s.values)) for s in plot.series] == ([south] if i == 7 else [north, south]), "series"
            assert x.chart.part.chart_workbook.xlsx_part is not None, "workbook"
        return
    if change == "remove":
        gone = [x.name for x in was]
        for x in now:
            gone.remove(x.name)
        if not gone:
            return "unseen"
        assert gone == [done["shape"]] and done["note"] == "remove ", gone
        return
    if change == "section":
        sections = list(new.part._element.iter(f"{{{SECTIONS}}}section"))
        mine = [s for s in sections if s.get("name") == done["note"]]
        first = [x.get("id") for x in mine[0].iter(f"{{{SECTIONS}}}sldId")]
        assert len(mine) == 1 and first[0] == str(after[at].slide_id) and len({s.get("id") for s in sections}) == len(sections), "section"
        return
    slide = after[at]
    shapes = [x for x in walk(slide.shapes) if x.name == done["shape"]]
    if done["shape"] and not any(x.name == done["shape"] for x in walk(before[at].shapes)):
        return "unseen"
    if change in ("text", "twice"):
        assert done["note"] in [x.text_frame.text for x in shapes if x.has_text_frame], "words"
    elif change == "cell":
        assert done["note"] in [x.table.cell(0, 0).text for x in shapes if getattr(x, "has_table", False) and x.has_table], "cell"
    elif change == "fill":
        old_texts, new_texts = texts(before[at]), texts(slide)
        count = sum(t.count("FILLED") for t in new_texts) - sum(t.count("FILLED") for t in old_texts)
        # python-pptx gives no text of a second form of a shape here.
        assert 0 < count <= done["count"], f"{count} of {done['count']}"
    elif change == "picture":
        assert 70 in [len(x.image.blob) for x in shapes if x.shape_type == 13 or hasattr(x, "image")], "picture"
    elif change == "notes":
        assert notes(slide) == "Changed & <checked>\nSecond line", "notes"
    elif change == "next":
        assert any(x.tag == f"{{{MORPH}}}morph" for x in slide._element.iter() if isinstance(x.tag, str)), "morph"


def main():
    failed = 0
    for change in sys.argv[2:]:
        right = wrong = unseen = closed = 0
        for r in json.load(open(os.path.join(sys.argv[1], f"{change}.json"))):
            try:
                old = Presentation(r["file"])
                len(old.slides)
                if r["change"]["from"]:
                    for slide in Presentation(r["change"]["from"]).slides:
                        texts(slide), notes(slide), pictures(slide)
            except Exception:
                closed += 1
                continue
            try:
                if check(change, old, Presentation(os.path.join(sys.argv[1], change, f"{r['n']}.pptx")), r) == "unseen":
                    unseen += 1
                else:
                    right += 1
            except Exception as why:
                wrong += 1
                print(f"{change} {r['n']} {os.path.basename(r['file'])}: {type(why).__name__} {str(why)[:200]}")
        failed += wrong
        print(json.dumps({"change": change, "right": right, "wrong": wrong, "python-pptx doesn't see the shape": unseen, "python-pptx can't open the original": closed}))
    return 1 if failed else 0


sys.exit(main())

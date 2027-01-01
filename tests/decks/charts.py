"""Compares what each chart shows with the workbook behind it: `python -I charts.py DECK...`. Prints a line of JSON for each deck.

A chart remembers the numbers that it shows, and names the cells that they come from. openpyxl reads those cells. python-pptx finds the charts.
"""

import io
import json
import re
import sys

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries
from pptx import Presentation
from pptx.oxml.ns import qn


def value(cell):
    v = cell.value
    return None if v is None or v == "" else v


def is_same(shown, there):
    if shown is None or there is None:
        return shown in (None, "") and there is None
    try:
        return abs(float(shown) - float(there)) <= 1e-9 * max(1, abs(float(there)))
    except (TypeError, ValueError):
        return str(shown) == str(there)


def faults_of(part):
    book = None
    blob = None
    data = part._element.find(qn("c:externalData"))
    if data is not None:
        relation = part.rels.get(data.get(qn("r:id")))
        if relation is not None and not relation.is_external:
            blob = relation.target_part.blob
    if blob is None or not blob.startswith(b"PK"):
        return None
    book = load_workbook(io.BytesIO(blob), data_only=True)
    formulas = load_workbook(io.BytesIO(blob))
    out = []
    for kind in ("strRef", "numRef"):
        for ref in part._element.iter(qn(f"c:{kind}")):
            formula = ref.findtext(qn("c:f")) or ""
            cache = ref.find(qn("c:strCache" if kind == "strRef" else "c:numCache"))
            found = re.fullmatch(r"(?:'((?:[^']|'')+)'|([^'!(),]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)", formula)
            if cache is None or found is None:
                continue
            name = re.sub(r"^\[[^\]]*\]", "", (found[1] or found[2]).replace("''", "'"))
            if name not in book.sheetnames:
                out.append(f"{formula}: no such sheet")
                continue
            left, top, right, bottom = range_boundaries(found[3].replace("$", ""))
            cells = [book[name].cell(r, c) for r in range(top, bottom + 1) for c in range(left, right + 1)]
            count = cache.find(qn("c:ptCount"))
            if count is not None and int(count.get("val")) != len(cells):
                out.append(f"{formula}: {count.get('val')} points for {len(cells)} cells")
            points = {int(p.get("idx")): p.findtext(qn("c:v")) for p in cache.iter(qn("c:pt"))}
            for i, cell in enumerate(cells):
                written = formulas[name][cell.coordinate].value
                if isinstance(written, str) and written.startswith("=") and cell.value is None:
                    continue
                if not is_same(points.get(i), value(cell)):
                    out.append(f"{formula}: {cell.coordinate} has {value(cell)!r}, and the chart shows {points.get(i)!r}")
    return out


for path in sys.argv[1:]:
    answer = {"file": path, "charts": 0, "books": 0, "faults": []}
    try:
        package = Presentation(path).part.package
        for part in package.iter_parts():
            if part.content_type == "application/vnd.openxmlformats-officedocument.drawingml.chart+xml":
                answer["charts"] += 1
                found = faults_of(part)
                if found is not None:
                    answer["books"] += 1
                    answer["faults"] += [f"{part.partname} {x}" for x in found]
    except Exception as error:  # A deck or a workbook that this program can't read says nothing about the package.
        answer["error"] = f"{type(error).__name__}: {error}"[:200]
    print(json.dumps(answer, ensure_ascii=False))

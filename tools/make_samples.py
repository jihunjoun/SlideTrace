"""Create the synthetic sample files in samples/synthetic.

The files are built with python-pptx and the creation identifiers are then
written into the XML by this script, following the behaviour that was
observed for PowerPoint. They were NOT produced by PowerPoint and must not be
used as experimental data. They exist so that the tool can be tried and
tested without access to PowerPoint.

    pip install python-pptx
    python tools/make_samples.py
"""

import datetime
import os
import random
import re
import shutil
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
A16 = "http://schemas.microsoft.com/office/drawing/2014/main"
PREFIX = {P14: "p14", A16: "a16"}
rng = random.Random(20261123)


def new_slide_id():
    return rng.randrange(1, 2 ** 32)


def new_guid():
    h = "%032X" % rng.getrandbits(128)
    return "{%s-%s-%s-%s-%s}" % (h[:8], h[8:12], h[12:16], h[16:20], h[20:])


def _ext(parent, ns, uri, child_ns, child, attr, value):
    ext_lst = etree.SubElement(parent, "{%s}extLst" % ns)
    ext = etree.SubElement(ext_lst, "{%s}ext" % ns, uri=uri)
    etree.SubElement(ext, "{%s}%s" % (child_ns, child), nsmap={PREFIX[child_ns]: child_ns}).set(
        attr, str(value))


def stamp_slide(slide, value):
    c_sld = slide._element.find("{%s}cSld" % P)
    _ext(c_sld, P, "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}", P14, "creationId", "val", value)


def stamp_shape(shape, guid):
    c_nv_pr = next(shape._element.iter("{%s}cNvPr" % P))
    _ext(c_nv_pr, A, "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}", A16, "creationId", "id", guid)


def stamp_table(frame, row_ids, col_ids):
    for col, value in zip(frame._element.iter("{%s}gridCol" % A), col_ids):
        _ext(col, A, "{9D8B030D-6E8A-4147-A177-3AD203B41FA5}", A16, "colId", "val", value)
    for row, value in zip(frame._element.iter("{%s}tr" % A), row_ids):
        _ext(row, A, "{9D8B030D-6E8A-4147-A177-3AD203B41FA5}", A16, "rowId", "val", value)


class Deck:
    def __init__(self, with_ids=True):
        self.prs = Presentation()
        self.with_ids = with_ids

    def _finish(self, slide, slide_id, guids):
        if not self.with_ids:
            return
        stamp_slide(slide, slide_id)
        for shape, guid in zip(slide.shapes, guids):
            stamp_shape(shape, guid)

    def title(self, ids, title, subtitle):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[0])
        s.shapes.title.text, s.placeholders[1].text = title, subtitle
        self._finish(s, ids["slide"], ids["objects"])

    def bullets(self, ids, title, lines, extra_shape=None):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[1])
        s.shapes.title.text = title
        s.placeholders[1].text = "\n".join(lines)
        if extra_shape:
            box = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(6.6), Inches(3.6), Inches(2.4), Inches(2.0))
            box.text = extra_shape
        self._finish(s, ids["slide"], ids["objects"])

    def table(self, ids, title, cells):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[5])
        s.shapes.title.text = title
        frame = s.shapes.add_table(len(cells), len(cells[0]), Inches(0.8), Inches(2.0), Inches(8.4), Inches(3.6))
        for r, row in enumerate(cells):
            for c, text in enumerate(row):
                frame.table.cell(r, c).text = text
        self._finish(s, ids["slide"], ids["objects"])
        if self.with_ids:
            stamp_table(frame, ids["rows"], ids["cols"])

    def shapes(self, ids, title, labels):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[5])
        s.shapes.title.text = title
        kinds = (MSO_SHAPE.ROUNDED_RECTANGLE, MSO_SHAPE.OVAL, MSO_SHAPE.RIGHT_ARROW)
        for n, label in enumerate(labels):
            sh = s.shapes.add_shape(kinds[n % 3], Inches(0.7 + 2.95 * n), Inches(2.6), Inches(2.6), Inches(2.2))
            sh.text = label
        self._finish(s, ids["slide"], ids["objects"])

    def save(self, path):
        core = self.prs.core_properties
        core.author = core.last_modified_by = "SlideTrace sample generator"
        core.created = core.modified = datetime.datetime(2026, 11, 23, 12, 0, 0)
        core.title = ""
        self.prs.save(path)
        # python-pptx copies the application name of its template; state the real producer instead.
        tmp = path + ".tmp"
        with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
            for item in src.infolist():
                data = src.read(item.filename)
                if item.filename == "docProps/app.xml":
                    data = re.sub(rb"<Application>.*?</Application>",
                                  b"<Application>python-pptx (SlideTrace sample generator)</Application>", data)
                dst.writestr(item, data)
        shutil.move(tmp, path)


def ids(objects, rows=0, cols=0):
    return {"slide": new_slide_id(), "objects": [new_guid() for _ in range(objects)],
            "rows": [new_slide_id() for _ in range(rows)], "cols": [new_slide_id() for _ in range(cols)]}


def main():
    out = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "samples", "synthetic")
    os.makedirs(out, exist_ok=True)
    budget = [["Item", "2025", "2026"], ["Staff", "410", "455"], ["Equipment", "120", "98"], ["Travel", "35", "41"]]

    o_title, o_plan, o_budget, o_team = ids(2), ids(2), ids(2, 4, 3), ids(4)
    d = Deck()
    d.title(o_title, "Project Aurora", "Internal planning deck")
    d.bullets(o_plan, "Plan for 2026", ["Finish the pilot in March", "Hire two engineers", "Launch in September"])
    d.table(o_budget, "Budget", budget)
    d.shapes(o_team, "Team structure", ["Research", "Engineering", "Operations"])
    d.save(os.path.join(out, "01_original.pptx"))

    # Slides 2 and 4 of the original pasted into another deck. Slide 2 is unchanged, slide 4 was edited
    # afterwards (text changed, one shape added). Slide and object identifiers are kept.
    d = Deck()
    d.title(ids(2), "Competitor briefing", "Prepared by another author")
    d.bullets(o_plan, "Plan for 2026", ["Finish the pilot in March", "Hire two engineers", "Launch in September"])
    d.bullets(ids(2), "Market overview", ["Three vendors", "Prices are falling"])
    edited = dict(o_team, objects=o_team["objects"] + [new_guid()])
    d.shapes(edited, "Our team", ["Research", "Engineering", "Sales"])
    d.prs.slides[3].shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.2), Inches(5.3), Inches(3.6), Inches(1.0)).text = "New unit"
    stamp_shape(d.prs.slides[3].shapes[-1], new_guid())
    d.save(os.path.join(out, "02_slides_pasted_and_edited.pptx"))

    # Only the table was copied. The table receives a new object identifier, but the row and column
    # identifiers are kept. One row was edited.
    d = Deck()
    d.title(ids(2), "Finance summary", "Quarterly review")
    changed = [row[:] for row in budget]
    changed[2][2] = "150"
    d.table(dict(ids(2), rows=o_budget["rows"], cols=o_budget["cols"]), "Costs", changed)
    d.save(os.path.join(out, "03_table_copied_alone.pptx"))

    # Only the shapes were copied. Every shape receives a new identifier, so nothing links this file
    # to the original. This is the limit of the method.
    d = Deck()
    d.title(ids(2), "Organisation", "Draft")
    d.shapes(ids(4), "Team structure", ["Research", "Engineering", "Operations"])
    d.save(os.path.join(out, "04_shapes_copied_alone.pptx"))

    # The same content after an application removed every creation identifier.
    d = Deck(with_ids=False)
    d.title(o_title, "Project Aurora", "Internal planning deck")
    d.bullets(o_plan, "Plan for 2026", ["Finish the pilot in March", "Hire two engineers", "Launch in September"])
    d.save(os.path.join(out, "05_identifiers_removed.pptx"))

    # An unrelated deck.
    d = Deck()
    d.title(ids(2), "Welcome", "New employee orientation")
    d.bullets(ids(3), "Agenda", ["Introductions", "Office tour", "Accounts and equipment"], extra_shape="Day 1")
    d.save(os.path.join(out, "06_unrelated.pptx"))
    print("wrote", out)


if __name__ == "__main__":
    main()

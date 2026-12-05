"""Tests that build small PPTX packages in memory, so no sample files are needed."""

import io
import os
import sys
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from slidetrace import compare_files, parse_pptx  # noqa: E402
from slidetrace.report import export_all, load_files  # noqa: E402

NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" '
      'xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main"')


def cnvpr(n, name, guid):
    ext = ('<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">'
           '<a16:creationId id="%s"/></a:ext></a:extLst>' % guid) if guid else ""
    return '<p:cNvPr id="%d" name="%s">%s</p:cNvPr>' % (n, name, ext)


def shape(n, name, guid, text="hello"):
    return ('<p:sp><p:nvSpPr>%s<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>'
            '<p:txBody><a:bodyPr/><a:p><a:r><a:t>%s</a:t></a:r></a:p></p:txBody></p:sp>' % (cnvpr(n, name, guid), text))


def group(n, name, guid, inner):
    return '<p:grpSp><p:nvGrpSpPr>%s<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>%s</p:grpSp>' % (
        cnvpr(n, name, guid), inner)


def table(n, name, guid, rows, cols):
    def ext(tag, v):
        return ('<a:extLst><a:ext uri="{9D8B030D-6E8A-4147-A177-3AD203B41FA5}"><a16:%s val="%d"/></a:ext></a:extLst>'
                % (tag, v))
    grid = "".join('<a:gridCol w="100">%s</a:gridCol>' % ext("colId", c) for c in cols)
    trs = "".join('<a:tr h="100"><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc>%s</a:tr>' % ext("rowId", r)
                  for r in rows)
    return ('<p:graphicFrame><p:nvGraphicFramePr>%s<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            '<a:tbl><a:tblGrid>%s</a:tblGrid>%s</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
            % (cnvpr(n, name, guid), grid, trs))


def ink(n, guid):
    pic = '<p:pic><p:nvPicPr>%s<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill/><p:spPr/></p:pic>' % cnvpr(n, "Ink", guid)
    return ('<mc:AlternateContent><mc:Choice Requires="p14"><p:contentPart><p14:nvContentPartPr>%s'
            '<p14:cNvContentPartPr/><p:nvPr/></p14:nvContentPartPr></p:contentPart></mc:Choice>'
            '<mc:Fallback>%s</mc:Fallback></mc:AlternateContent>' % (cnvpr(n, "Ink", guid), pic))


def slide(creation_id, body):
    ext = ('<p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId val="%d"/></p:ext>'
           '</p:extLst>' % creation_id) if creation_id else ""
    return ('<?xml version="1.0" encoding="UTF-8"?><p:sld %s><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
            '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>%s</p:spTree>%s</p:cSld></p:sld>' % (NS, body, ext))


def make(path, slides, order=None, app="Microsoft Office PowerPoint", app_props=True):
    order = order or list(range(1, len(slides) + 1))
    ids = "".join('<p:sldId id="%d" r:id="rId%d"/>' % (256 + k, n) for k, n in enumerate(order))
    rels = "".join('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                   'relationships/slide" Target="slides/slide%d.xml"/>' % (n, n) for n in order)
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("ppt/presentation.xml", '<p:presentation %s><p:sldIdLst>%s</p:sldIdLst></p:presentation>' % (NS, ids))
        z.writestr("ppt/_rels/presentation.xml.rels",
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s'
                   '</Relationships>' % rels)
        if app_props:
            z.writestr("docProps/app.xml", '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/'
                       'extended-properties"><Application>%s</Application><AppVersion>16.0000</AppVersion>'
                       '</Properties>' % app)
        for n, xml in enumerate(slides, 1):
            z.writestr("ppt/slides/slide%d.xml" % n, xml)
    return str(path)


G1, G2, G3, G4, G5 = ("{%08X-0000-4000-8000-000000000000}" % n for n in range(1, 6))
ROWS, COLS = [3111111111, 3222222222], [4111111111, 4222222222]


def test_parse_reads_identifiers_groups_and_order(tmp_path):
    body = shape(2, "Title 1", G1) + group(3, "Group 3", G2, shape(4, "Oval 4", G3)) + table(5, "Table 5", G4, ROWS, COLS)
    f = parse_pptx(make(tmp_path / "a.pptx", [slide(111, shape(2, "x", G5)), slide(222, body)], order=[2, 1]))
    assert not f.error
    assert [s.creation_id for s in f.slides] == ["222", "111"]      # order follows presentation.xml
    assert [s.sld_id for s in f.slides] == ["256", "257"]
    objs = f.slides[0].objects
    assert [(o.kind, o.creation_id, o.depth) for o in objs] == [
        ("shape", G1, 0), ("group", G2, 0), ("shape", G3, 1), ("table", G4, 0)]
    assert objs[3].row_ids == [str(r) for r in ROWS] and objs[3].col_ids == [str(c) for c in COLS]
    assert f.application == "Microsoft Office PowerPoint"


def test_ink_is_counted_once(tmp_path):
    f = parse_pptx(make(tmp_path / "ink.pptx", [slide(5, ink(2, G1))]))
    assert [o.creation_id for o in f.slides[0].objects] == [G1]
    assert not compare_files([f]).duplicates


def test_slide_match_survives_edit_and_is_reported_once(tmp_path):
    a = make(tmp_path / "a.pptx", [slide(111, shape(2, "T", G1, "original")), slide(999, shape(2, "U", G2))])
    b = make(tmp_path / "b.pptx", [slide(555, shape(2, "V", G3)), slide(111, shape(2, "T", G1, "edited"))])
    c = make(tmp_path / "c.pptx", [slide(777, shape(2, "W", G4))])
    result = compare_files(load_files([a, b, c]))
    slides = [m for m in result.matches if m.kind == "slide"]
    assert len(slides) == 1
    m = slides[0]
    assert (m.identifier, m.file_a, m.slide_a, m.file_b, m.slide_b) == ("111", "a.pptx", "slide 1", "b.pptx", "slide 2")
    assert "differ" in m.detail
    inner = [m for m in result.matches if m.kind == "object"]
    assert len(inner) == 1 and inner[0].inside_slide_match
    assert [(p.file_a, p.file_b, p.slides) for p in result.pairs] == [("a.pptx", "b.pptx", 1)]


def test_table_copied_alone_matches_on_row_and_column_ids(tmp_path):
    a = make(tmp_path / "a.pptx", [slide(1, table(2, "Table", G1, ROWS, COLS))])
    b = make(tmp_path / "b.pptx", [slide(2, table(2, "Table", G2, ROWS, COLS))])   # new a16, same row/col ids
    result = compare_files(load_files([a, b]))
    assert [m.kind for m in result.matches] == ["table"]
    assert result.pairs[0].tables == 1 and result.pairs[0].slides == 0


def test_small_default_table_ids_do_not_match(tmp_path):
    a = make(tmp_path / "a.pptx", [slide(1, table(2, "Table", G1, [10000, 10001], [20000, 20001]))])
    b = make(tmp_path / "b.pptx", [slide(2, table(2, "Table", G2, [10000, 10001], [20000, 20001]))])
    assert not compare_files(load_files([a, b])).matches


def test_duplicate_identifier_inside_one_file(tmp_path):
    a = make(tmp_path / "a.pptx", [slide(42, shape(2, "A", G1)), slide(42, shape(2, "B", G2))])
    result = compare_files(load_files([a]))
    assert [(d.kind, d.identifier) for d in result.duplicates] == [("slide", "42")]


def test_file_without_identifiers_and_broken_file(tmp_path):
    plain = make(tmp_path / "plain.pptx", [slide(0, shape(2, "Google Shape;12;p1", ""))], app_props=False)
    broken = tmp_path / "broken.pptx"
    broken.write_bytes(b"this is not a zip file")
    files = load_files([plain, str(broken)])
    assert files[0].slides_with_id == 0 and files[0].objects_with_id == 0 and not files[0].has_app_props
    assert files[0].google_style_names == 1
    assert files[1].error
    assert not compare_files(files).matches


def test_export_writes_all_reports(tmp_path):
    a = make(tmp_path / "a.pptx", [slide(111, shape(2, "T", G1))])
    b = make(tmp_path / "b.pptx", [slide(111, shape(2, "T", G1))])
    out = tmp_path / "out"
    written = export_all(compare_files(load_files([a, b])), str(out))
    assert sorted(os.path.basename(p) for p in written) == [
        "duplicates.csv", "files.csv", "graph.svg", "inventory.csv", "matches.csv", "report.html", "results.json"]
    assert "111" in (out / "matches.csv").read_text(encoding="utf-8-sig")


def test_geometry_and_slide_links(tmp_path):
    from slidetrace.compare import pair_links
    from slidetrace.visual import PairDiagram
    a = parse_pptx(make(tmp_path / "a.pptx", [slide(111, shape(2, "T", G1)), slide(1, table(2, "Table", G2, ROWS, COLS))]))
    b = parse_pptx(make(tmp_path / "b.pptx", [slide(2, table(2, "Table", G3, ROWS, COLS)), slide(111, shape(2, "T", G1))]))
    links = {(k.a, k.b): k for k in pair_links(a, b)}
    assert links[(0, 1)].kind == "slide" and links[(0, 1)].identical
    assert links[(1, 0)].kind == "table"
    diagram = PairDiagram(a, b)
    assert diagram.hit(*[v + 5 for v in diagram.rects[("b", 1)][:2]]) == ("b", 1)
    assert diagram.svg().startswith("<svg") and "p14:creationId 111" in diagram.svg()


def test_table_duplicated_inside_one_file_is_reported(tmp_path):
    a = make(tmp_path / "a.pptx", [slide(1, table(2, "Table", G1, ROWS, COLS)), slide(2, table(2, "Table", G2, ROWS, COLS))])
    result = compare_files(load_files([a]))
    assert [d.kind for d in result.duplicates] == ["table"] and not result.matches


def test_template_identifier_is_listed_but_not_counted(tmp_path):
    from slidetrace.compare import KNOWN_TEMPLATE_SLIDE_IDS, pair_links
    fixed = int(next(iter(KNOWN_TEMPLATE_SLIDE_IDS)))
    a = make(tmp_path / "a.pptx", [slide(fixed, shape(2, "Title 1", ""))])
    b = make(tmp_path / "b.pptx", [slide(fixed, shape(2, "Title 1", "")), slide(777, shape(2, "X", G1))])
    files = load_files([a, b])
    result = compare_files(files)
    assert [(m.kind, m.template) for m in result.matches] == [("slide", True)]
    assert "TEMPLATE IDENTIFIER" in result.matches[0].detail
    assert not result.pairs                      # the two files are not reported as related
    assert [k.kind for k in pair_links(files[0], files[1])] == ["template"]

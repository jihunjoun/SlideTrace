"""Write the results of an analysis to CSV, JSON and SVG files."""

from __future__ import annotations

import csv
import json
import os
from dataclasses import asdict
from datetime import datetime, timezone
from typing import Dict, List, Tuple
from xml.sax.saxutils import escape

from . import __version__
from .compare import Comparison
from .parser import PptxFile
from .visual import PairDiagram, graph_layout, graph_svg  # noqa: F401


def load_files(paths: List[str], progress=None) -> List[PptxFile]:
    """Parse the given files and give each a display name that is unique."""
    from .parser import parse_pptx

    files = []
    for n, path in enumerate(paths, 1):
        files.append(parse_pptx(path))
        if progress:
            progress(n, len(paths))
    counts: Dict[str, int] = {}
    for f in files:
        counts[f.name] = counts.get(f.name, 0) + 1
    for f in files:
        if counts[f.name] > 1:  # same file name in different folders
            f.name = os.path.join(os.path.basename(os.path.dirname(os.path.abspath(f.path))), f.name)
    return files


def expand_paths(inputs: List[str]) -> List[str]:
    """Turn a mix of files and folders into a sorted list of .pptx files."""
    out: List[str] = []
    for item in inputs:
        if os.path.isdir(item):
            for root, _dirs, names in os.walk(item):
                out += [os.path.join(root, n) for n in names
                        if n.lower().endswith((".pptx", ".ppsx", ".potx")) and not n.startswith("~$")]
        else:
            out.append(item)
    seen, unique = set(), []
    for p in sorted(out):
        key = os.path.normcase(os.path.abspath(p))
        if key not in seen:
            seen.add(key)
            unique.append(p)
    return unique


FILE_COLUMNS = ["file", "path", "sha256", "size", "slides", "objects", "slides_with_p14", "objects_with_a16",
                "application", "app_version", "created", "modified", "last_modified_by", "revision",
                "indicators", "error"]
INVENTORY_COLUMNS = ["file", "slide", "slide_part", "sldId", "p14_creationId", "slide_sha256", "object", "kind",
                     "shape_id", "a16_creationId", "p14_modId", "placeholder", "group_depth", "row_ids", "col_ids",
                     "text"]
MATCH_COLUMNS = ["kind", "identifier", "file_a", "slide_a", "item_a", "file_b", "slide_b", "item_b", "detail",
                 "inside_slide_match", "template_identifier"]


def file_rows(files: List[PptxFile]) -> List[list]:
    return [[f.name, f.path, f.sha256, f.size, len(f.slides), f.object_count, f.slides_with_id, f.objects_with_id,
             f.application, f.app_version, f.created, f.modified, f.last_modified_by, f.revision,
             "; ".join(f.indicators), f.error] for f in files]


def inventory_rows(files: List[PptxFile]) -> List[list]:
    rows = []
    for f in files:
        for s in f.slides:
            head = [f.name, s.position, s.part, s.sld_id, s.creation_id, s.sha256]
            if not s.objects:
                rows.append(head + [""] * 10)
            for o in s.objects:
                rows.append(head + [o.name, o.kind, o.shape_id, o.creation_id, o.mod_id, o.placeholder, o.depth,
                                    " ".join(o.row_ids), " ".join(o.col_ids), o.text])
    return rows


def match_rows(result: Comparison) -> List[list]:
    return [[m.kind, m.identifier, m.file_a, m.slide_a, m.item_a, m.file_b, m.slide_b, m.item_b, m.detail,
             "yes" if m.inside_slide_match else "no", "yes" if m.template else "no"] for m in result.matches]


def _write_csv(path: str, header: List[str], rows: List[list]) -> None:
    # utf-8-sig so that Excel opens non-ASCII file names correctly
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(header)
        writer.writerows(rows)


def _html_table(header: List[str], rows: List[list], mono=()) -> str:
    out = ["<table><thead><tr>%s</tr></thead><tbody>" % "".join("<th>%s</th>" % escape(h) for h in header)]
    for row in rows:
        out.append("<tr>%s</tr>" % "".join(
            '<td%s>%s</td>' % (' class="mono"' if i in mono else "", escape(str(v))) for i, v in enumerate(row)))
    out.append("</tbody></table>")
    return "\n".join(out)


def html_report(result: Comparison, max_pairs: int = 30) -> str:
    """A single self-contained HTML page with the files, the matches and the diagrams."""
    by_name = {f.name: f for f in result.files}
    shown = [m for m in result.matches if not (m.kind != "slide" and m.inside_slide_match)]
    counts = {k: sum(1 for m in shown if m.kind == k and not m.template) for k in ("slide", "table", "object")}
    parts = ["""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>SlideTrace report</title><style>
body{font-family:Segoe UI,Helvetica Neue,Arial,sans-serif;color:#1f2933;margin:32px auto;max-width:1100px;padding:0 20px;line-height:1.45}
h1{font-size:24px;margin:0 0 4px}h2{font-size:17px;margin:34px 0 10px;border-bottom:1px solid #d9dee5;padding-bottom:6px}
h3{font-size:14px;margin:22px 0 6px}.muted{color:#6b7785;font-size:13px}
table{border-collapse:collapse;width:100%;font-size:12.5px}th{text-align:left;background:#f1f3f6;padding:6px 8px;border-bottom:1px solid #c5ccd6}
td{padding:5px 8px;border-bottom:1px solid #e6e9ee;vertical-align:top}.mono{font-family:Consolas,Menlo,monospace;font-size:11.5px;word-break:break-all}
.cards{display:flex;gap:12px;flex-wrap:wrap;margin:16px 0}.card{border:1px solid #d9dee5;border-radius:8px;padding:10px 16px;min-width:120px}
.card b{display:block;font-size:24px}.fig{border:1px solid #d9dee5;border-radius:8px;overflow:auto;margin:8px 0}svg{display:block;max-width:100%;height:auto}
</style></head><body>"""]
    parts.append("<h1>SlideTrace report</h1><div class='muted'>SlideTrace %s &middot; generated %s UTC</div>"
                 % (__version__, datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")))
    parts.append("<div class='cards'>" + "".join(
        "<div class='card'><b>%d</b>%s</div>" % (n, label) for n, label in (
            (len(result.files), "files"), (counts["slide"], "shared slides"), (counts["table"], "shared tables"),
            (counts["object"], "shared objects outside shared slides"),
            (len(result.duplicates), "identifiers repeated in one file"))) + "</div>")
    parts.append("<div class='muted'>A shared identifier indicates a common origin. It does not indicate which "
                 "file is the source. Input files were opened read-only.</div>")
    parts.append("<h2>Files</h2>" + _html_table(
        ["File", "SHA-256", "Slides", "With p14", "Objects", "With a16", "Application", "Modified", "Last modified by",
         "Observations"],
        [[f.name, f.sha256, len(f.slides), f.slides_with_id, f.object_count, f.objects_with_id,
          ("%s %s" % (f.application, f.app_version)).strip(), f.modified, f.last_modified_by,
          f.error or "; ".join(f.indicators[2:])] for f in result.files], mono=(1,)))
    parts.append("<h2>Relationships between files</h2><div class='fig'>%s</div>" % graph_svg(result))
    if result.pairs:
        parts.append(_html_table(["File A", "File B", "Slides", "Tables", "Objects outside shared slides"],
                                 [[p.file_a, p.file_b, p.slides, p.tables, p.objects] for p in result.pairs]))
    if result.pairs:
        parts.append("<h2>Slide correspondence</h2>")
        for p in result.pairs[:max_pairs]:
            parts.append("<h3>%s and %s</h3><div class='fig'>%s</div>" % (
                escape(p.file_a), escape(p.file_b), PairDiagram(by_name[p.file_a], by_name[p.file_b]).svg()))
        if len(result.pairs) > max_pairs:
            parts.append("<div class='muted'>%d further pairs are listed in matches.csv.</div>"
                         % (len(result.pairs) - max_pairs))
    parts.append("<h2>Shared identifiers</h2>")
    parts.append(_html_table(["Kind", "Identifier", "File A", "Slide", "Item", "File B", "Slide", "Item", "Detail"],
                             [[m.kind, m.identifier, m.file_a, m.slide_a, m.item_a, m.file_b, m.slide_b, m.item_b,
                               m.detail] for m in shown], mono=(1,)) if shown else "<div class='muted'>None.</div>")
    hidden = len(result.matches) - len(shown)
    if hidden:
        parts.append("<div class='muted'>%d object matches inside shared slides are omitted here and listed in "
                     "matches.csv.</div>" % hidden)
    if result.duplicates:
        parts.append("<h2>Identifiers repeated inside one file</h2>" + _html_table(
            ["Kind", "Identifier", "File", "Places"],
            [[d.kind, d.identifier, d.file, d.places] for d in result.duplicates], mono=(1,)))
    parts.append("</body></html>")
    return "\n".join(parts)


def export_all(result: Comparison, out_dir: str) -> List[str]:
    """Write the CSV files, results.json, graph.svg and report.html."""
    os.makedirs(out_dir, exist_ok=True)
    written = []

    def target(name: str) -> str:
        path = os.path.join(out_dir, name)
        written.append(path)
        return path

    _write_csv(target("files.csv"), FILE_COLUMNS, file_rows(result.files))
    _write_csv(target("inventory.csv"), INVENTORY_COLUMNS, inventory_rows(result.files))
    _write_csv(target("matches.csv"), MATCH_COLUMNS, match_rows(result))
    _write_csv(target("duplicates.csv"), ["kind", "identifier", "file", "places"],
               [[d.kind, d.identifier, d.file, d.places] for d in result.duplicates])
    doc = {
        "tool": "SlideTrace",
        "version": __version__,
        "generated_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "files": [dict(asdict(f), indicators=f.indicators) for f in result.files],
        "matches": [asdict(m) for m in result.matches],
        "duplicates": [asdict(d) for d in result.duplicates],
        "pairs": [dict(asdict(p), label=p.label) for p in result.pairs],
    }
    with open(target("results.json"), "w", encoding="utf-8") as fh:
        json.dump(doc, fh, ensure_ascii=False, indent=2)
    with open(target("graph.svg"), "w", encoding="utf-8") as fh:
        fh.write(graph_svg(result))
    with open(target("report.html"), "w", encoding="utf-8") as fh:
        fh.write(html_report(result))
    return written

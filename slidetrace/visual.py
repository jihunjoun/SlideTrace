"""Diagrams as SVG text.

The same SVG is shown in the graphical interface, written into the HTML
report and saved as a figure, so all three always agree.
"""

from __future__ import annotations

import math
from typing import Dict, List, Optional, Tuple
from xml.sax.saxutils import escape

from .compare import Comparison, Link, is_shared, object_ids, pair_links, table_ids
from .parser import PptxFile, Slide

FONT = "Segoe UI, Helvetica Neue, Arial, sans-serif"
INK = "#1f2933"
MUTED = "#6b7785"
LINE = "#c5ccd6"
PAPER = "#ffffff"
COLORS = {
    "identical": "#1f9d6b",   # same slide, byte-identical part
    "modified": "#d9822b",    # same slide identifier, content differs
    "table": "#7a5bd0",       # table row/column identifiers only
    "object": "#2f7dd1",      # object identifiers only
    "template": "#9aa5b1",    # identifier fixed in a template, not evidence of a relation
}
LEGEND = [("identical", "Same slide, identical content"), ("modified", "Same slide, content differs"),
          ("table", "Table rows and columns shared"), ("object", "Objects shared"),
          ("template", "Template identifier, not evidence of a relation")]


def link_color(link: Link) -> str:
    if link.kind == "slide":
        return COLORS["identical" if link.identical else "modified"]
    return COLORS[link.kind]


def _clip(text: str, width: float, size: float) -> str:
    limit = max(int(width / (size * 0.56)), 0)
    if len(text) <= limit:
        return text
    return text[:max(limit - 1, 0)] + "…" if limit > 1 else ""


def _text(x, y, text, size=11, fill=INK, anchor="start", weight="normal"):
    return ('<text x="%.1f" y="%.1f" font-size="%s" fill="%s" text-anchor="%s" font-weight="%s">%s</text>'
            % (x, y, size, fill, anchor, weight, escape(text)))


def slide_svg(f: PptxFile, slide: Slide, x: float, y: float, w: float, shared=None, border=LINE,
              border_width=1.0) -> Tuple[str, float]:
    """Draw a schematic of one slide: the outline of every object at its position."""
    h = w * f.slide_height / f.slide_width
    k = w / f.slide_width
    out = ['<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" rx="3" fill="%s" stroke="%s" stroke-width="%.1f"/>'
           % (x, y, w, h, PAPER, border, border_width)]
    for o in slide.objects:
        if not o.box:
            continue
        bx, by = x + o.box[0] * k, y + o.box[1] * k
        bw, bh = max(o.box[2] * k, 2.0), max(o.box[3] * k, 2.0)
        bx, by = max(bx, x), max(by, y)
        bw, bh = min(bw, x + w - bx), min(bh, y + h - by)
        if bw <= 0 or bh <= 0:
            continue
        hit = bool(shared and shared(o))
        fill, stroke = ("#dbe9fb", "#2f7dd1") if hit else ("#f1f3f6", "#b8c0cb")
        if o.kind == "group":
            out.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="none" stroke="%s" '
                       'stroke-dasharray="3 2"/>' % (bx, by, bw, bh, stroke))
            continue
        out.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" rx="1.5" fill="%s" stroke="%s"/>'
                   % (bx, by, bw, bh, fill, stroke))
        if o.kind == "table":
            rows, cols = max(len(o.row_ids), 1), max(len(o.col_ids), 1)
            for r in range(1, rows):
                yy = by + bh * r / rows
                out.append('<line x1="%.1f" y1="%.1f" x2="%.1f" y2="%.1f" stroke="%s" stroke-width="0.6"/>'
                           % (bx, yy, bx + bw, yy, stroke))
            for c in range(1, cols):
                xx = bx + bw * c / cols
                out.append('<line x1="%.1f" y1="%.1f" x2="%.1f" y2="%.1f" stroke="%s" stroke-width="0.6"/>'
                           % (xx, by, xx, by + bh, stroke))
            continue
        if o.kind == "picture":
            out.append('<line x1="%.1f" y1="%.1f" x2="%.1f" y2="%.1f" stroke="%s" stroke-width="0.6"/>'
                       % (bx, by, bx + bw, by + bh, stroke))
            out.append('<line x1="%.1f" y1="%.1f" x2="%.1f" y2="%.1f" stroke="%s" stroke-width="0.6"/>'
                       % (bx, by + bh, bx + bw, by, stroke))
            continue
        size = 8 if o.placeholder in ("title", "ctrTitle") else 7
        label = _clip(o.text or o.name, bw - 6, size)
        if label and bh >= size + 3:
            out.append(_text(bx + 4, by + min(bh / 2 + size / 2 - 1, size + 4), label, size,
                             "#17406d" if hit else "#4a5563"))
    return "\n".join(out), h


class PairDiagram:
    """Slides of two files side by side with a line for every shared identifier."""

    WIDTH = 860
    THUMB = 250
    LEFT = 64
    TOP = 62
    GAP = 34

    def __init__(self, fa: PptxFile, fb: PptxFile, selected: Optional[Tuple[str, int]] = None):
        self.fa, self.fb, self.selected = fa, fb, selected
        self.links = pair_links(fa, fb)
        self.rects: Dict[Tuple[str, int], Tuple[float, float, float, float]] = {}
        self.height = 0.0
        self._layout()

    def _layout(self):
        bottom = self.TOP
        for side, f, x in (("a", self.fa, self.LEFT), ("b", self.fb, self.WIDTH - self.LEFT - self.THUMB)):
            y = self.TOP
            h = self.THUMB * f.slide_height / f.slide_width
            for i in range(len(f.slides)):
                self.rects[(side, i)] = (x, y, self.THUMB, h)
                y += h + self.GAP
            bottom = max(bottom, y)
        self.height = bottom + 34

    def hit(self, x: float, y: float) -> Optional[Tuple[str, int]]:
        for key, (rx, ry, rw, rh) in self.rects.items():
            if rx <= x <= rx + rw and ry <= y <= ry + rh:
                return key
        return None

    def svg(self) -> str:
        w, h = self.WIDTH, self.height
        out = ['<svg xmlns="http://www.w3.org/2000/svg" width="%d" height="%d" viewBox="0 0 %d %d" '
               'font-family="%s">' % (w, h, w, h, FONT), '<rect width="%d" height="%d" fill="#f7f8fa"/>' % (w, h)]
        ids = {"a": (object_ids(self.fb), table_ids(self.fb)), "b": (object_ids(self.fa), table_ids(self.fa))}
        best: Dict[Tuple[str, int], Link] = {}
        for link in self.links:  # a slide takes the colour of its strongest link
            for key in (("a", link.a), ("b", link.b)):
                if key not in best or (link.kind == "slide" and best[key].kind != "slide"):
                    best[key] = link
        # lines first so that the slides are drawn on top of them
        for link in self.links:
            ax, ay, aw, ah = self.rects[("a", link.a)]
            bx, by, _bw, bh = self.rects[("b", link.b)]
            x1, y1, x2, y2 = ax + aw, ay + ah / 2, bx, by + bh / 2
            mid = (x1 + x2) / 2
            dash = ' stroke-dasharray="6 4"' if link.kind != "slide" else ""
            out.append('<path d="M%.1f %.1f C%.1f %.1f %.1f %.1f %.1f %.1f" fill="none" stroke="%s" '
                       'stroke-width="2.4"%s/>' % (x1, y1, mid, y1, mid, y2, x2, y2, link_color(link), dash))
            for cx, cy in ((x1, y1), (x2, y2)):
                out.append('<circle cx="%.1f" cy="%.1f" r="4" fill="%s"/>' % (cx, cy, link_color(link)))
        for side, f in (("a", self.fa), ("b", self.fb)):
            x = self.rects[(side, 0)][0] if f.slides else (self.LEFT if side == "a" else w - self.LEFT - self.THUMB)
            out.append(_text(x, 26, _clip(f.name, self.THUMB + 40, 14), 14, INK, "start", "bold"))
            out.append(_text(x, 44, "%d slide%s  ·  %s" % (len(f.slides), "" if len(f.slides) == 1 else "s",
                                                               f.application or "application not stated"), 11, MUTED))
            other_objects, other_tables = ids[side]
            for i, s in enumerate(f.slides):
                rx, ry, rw, rh = self.rects[(side, i)]
                link = best.get((side, i))
                border, bw = (link_color(link), 2.2) if link else (LINE, 1.0)
                if self.selected == (side, i):
                    out.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" rx="6" fill="none" '
                               'stroke="%s" stroke-width="2" stroke-dasharray="2 3"/>'
                               % (rx - 6, ry - 6, rw + 12, rh + 26, INK))
                body, _h = slide_svg(f, s, rx, ry, rw, lambda o: is_shared(o, other_objects, other_tables),
                                     border, bw)
                out.append(body)
                num_x = rx - 12 if side == "a" else rx + rw + 12
                out.append(_text(num_x, ry + 16, str(s.position or "?"), 13, MUTED, "end" if side == "a" else "start",
                                 "bold"))
                caption = "p14:creationId " + s.creation_id if s.creation_id else "no p14:creationId"
                out.append(_text(rx, ry + rh + 14, caption, 10, INK if link else MUTED))
        if not self.links:
            out.append(_text(w / 2, self.TOP + 60, "No shared", 12, MUTED, "middle"))
            out.append(_text(w / 2, self.TOP + 76, "identifiers", 12, MUTED, "middle"))
        # legend
        used = []
        for link in self.links:
            key = ("identical" if link.identical else "modified") if link.kind == "slide" else link.kind
            if key not in used:
                used.append(key)
        lx = self.LEFT
        for key, label in LEGEND:
            if key not in used:
                continue
            dash = ' stroke-dasharray="6 4"' if key in ("table", "object", "template") else ""
            out.append('<line x1="%.1f" y1="%.1f" x2="%.1f" y2="%.1f" stroke="%s" stroke-width="2.4"%s/>'
                       % (lx, h - 16, lx + 26, h - 16, COLORS[key], dash))
            out.append(_text(lx + 32, h - 12, label, 10.5, MUTED))
            lx += 46 + len(label) * 5.9
        out.append("</svg>")
        return "\n".join(out)


def graph_layout(result: Comparison, width: int = 760, height: int = 520):
    """Place the files on a circle. Files without any match are listed, not drawn."""
    names: List[str] = []
    for p in result.pairs:
        for n in (p.file_a, p.file_b):
            if n not in names:
                names.append(n)
    cx, cy = width / 2, height / 2
    radius = min(width / 2 - 150, height / 2 - 60)
    pos = {}
    for k, n in enumerate(names):
        angle = 2 * math.pi * k / max(len(names), 1) - math.pi / 2
        if len(names) == 2:
            angle += math.pi / 2  # two files: side by side
        pos[n] = (cx + radius * math.cos(angle), cy + radius * math.sin(angle))
    return pos, result.pairs


def graph_svg(result: Comparison, width: int = 760, height: int = 520) -> str:
    pos, pairs = graph_layout(result, width, height)
    out = ['<svg xmlns="http://www.w3.org/2000/svg" width="%d" height="%d" viewBox="0 0 %d %d" font-family="%s">'
           % (width, height, width, height, FONT), '<rect width="%d" height="%d" fill="%s"/>' % (width, height, PAPER)]
    if not pos:
        out.append(_text(width / 2, height / 2, "No identifiers are shared between the files", 13, MUTED, "middle"))
    for p in pairs:
        (x1, y1), (x2, y2) = pos[p.file_a], pos[p.file_b]
        color = "#486581"
        out.append('<line x1="%.1f" y1="%.1f" x2="%.1f" y2="%.1f" stroke="%s" stroke-opacity="0.55" '
                   'stroke-width="%.1f"/>' % (x1, y1, x2, y2, color, min(1.5 + p.total * 0.7, 7)))
    many = len(pairs) > 6
    for p in pairs:
        (x1, y1), (x2, y2) = pos[p.file_a], pos[p.file_b]
        t = 0.5 if not many else 0.3
        mx, my = x1 + (x2 - x1) * t, y1 + (y2 - y1) * t
        label = p.label if not many else str(p.total)
        tw = len(label) * 6.2 + 12
        out.append('<rect x="%.1f" y="%.1f" width="%.1f" height="18" rx="9" fill="%s" stroke="%s"/>'
                   % (mx - tw / 2, my - 9, tw, PAPER, LINE))
        out.append(_text(mx, my + 4, label, 10.5, INK, "middle"))
    for name, (x, y) in pos.items():
        out.append('<circle cx="%.1f" cy="%.1f" r="11" fill="#243b53"/>' % (x, y))
        right = x >= width / 2 - 1
        room = (width - x - 26) if right else (x - 26)
        out.append(_text(x + (18 if right else -18), y + 4, _clip(name, room, 12.5), 12, INK,
                         "start" if right else "end", "bold"))
    if many:
        out.append(_text(12, height - 12, "Numbers give the count of shared slides, tables and objects.", 10, MUTED))
    out.append("</svg>")
    return "\n".join(out)

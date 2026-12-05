"""Find slides, objects and tables that share creation identifiers across files."""

from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass, field
from itertools import combinations
from typing import Dict, List, Tuple

from .parser import PptxFile, Slide, SlideObject

# Row and column identifiers below this value are treated as defaults written
# by a generator (e.g. 10000, 20000) rather than random values, and are ignored.
MIN_RANDOM_TABLE_ID = 1_000_000
# Slide identifiers that are fixed in a template supplied with the software. Every file created from
# the template carries the value, so a match on it does not relate two files.
KNOWN_TEMPLATE_SLIDE_IDS = {
    "109857222": "first slide of the blank presentation of PowerPoint for the web",
}
# A table match needs at least this many shared row/column identifiers.
MIN_SHARED_TABLE_IDS = 2


@dataclass
class Match:
    kind: str  # "slide", "object" or "table"
    identifier: str
    file_a: str
    slide_a: str
    item_a: str
    file_b: str
    slide_b: str
    item_b: str
    detail: str = ""
    # object match whose slides are themselves matched by p14:creationId
    inside_slide_match: bool = False
    # slide match on an identifier that is fixed in a template (see KNOWN_TEMPLATE_SLIDE_IDS);
    # it is listed but not counted as a relation between the two files
    template: bool = False


@dataclass
class Duplicate:
    """An identifier that occurs more than once inside one file."""

    kind: str
    identifier: str
    file: str
    places: str


@dataclass
class PairSummary:
    file_a: str
    file_b: str
    slides: int = 0
    objects: int = 0  # object matches outside matched slides
    tables: int = 0

    @property
    def total(self) -> int:
        return self.slides + self.objects + self.tables

    @property
    def label(self) -> str:
        parts = []
        for n, word in ((self.slides, "slide"), (self.objects, "object"), (self.tables, "table")):
            if n:
                parts.append("%d %s%s" % (n, word, "" if n == 1 else "s"))
        return ", ".join(parts)


@dataclass
class Comparison:
    files: List[PptxFile]
    matches: List[Match] = field(default_factory=list)
    duplicates: List[Duplicate] = field(default_factory=list)
    pairs: List[PairSummary] = field(default_factory=list)


def _random_ids(values: List[str]) -> set:
    out = set()
    for v in values:
        try:
            if int(v) >= MIN_RANDOM_TABLE_ID:
                out.add(v)
        except ValueError:
            continue
    return out


def _obj_label(o: SlideObject) -> str:
    return "%s (%s)" % (o.name or "unnamed", o.kind)


def _natural(text):
    """Sort key that puts 'slide 2' before 'slide 10'."""
    return [int(t) if t.isdigit() else t for t in re.split(r'(\d+)', text)]


def compare_files(files: List[PptxFile]) -> Comparison:
    """Compare every file with every other file.

    Identifiers are matched by exact equality. Equal values show that the
    slides or objects share an origin; they do not show which file is the
    source.
    """
    result = Comparison(files=files)
    ok = [(i, f) for i, f in enumerate(files) if not f.error]

    slide_idx: Dict[str, List[Tuple[int, Slide]]] = defaultdict(list)
    obj_idx: Dict[str, List[Tuple[int, Slide, SlideObject]]] = defaultdict(list)
    tables: List[Tuple[int, Slide, SlideObject, set, set]] = []
    for i, f in ok:
        for s in f.slides:
            if s.creation_id:
                slide_idx[s.creation_id].append((i, s))
            for o in s.objects:
                if o.creation_id:
                    obj_idx[o.creation_id].append((i, s, o))
                rows, cols = _random_ids(o.row_ids), _random_ids(o.col_ids)
                if rows or cols:
                    tables.append((i, s, o, rows, cols))

    pair: Dict[Tuple[int, int], PairSummary] = {}

    def summary(i: int, j: int) -> PairSummary:
        key = (i, j)
        if key not in pair:
            pair[key] = PairSummary(files[i].name, files[j].name)
        return pair[key]

    # ---- slides -----------------------------------------------------------
    matched_slides = set()  # (file index, part, file index, part)
    for cid, occ in sorted(slide_idx.items()):
        for (i, sa), (j, sb) in combinations(occ, 2):
            if i == j:
                continue
            ids_a = {o.creation_id for o in sa.objects if o.creation_id}
            ids_b = {o.creation_id for o in sb.objects if o.creation_id}
            shared = len(ids_a & ids_b)
            detail = "%d of %d / %d objects shared; slide part %s" % (
                shared, len(ids_a), len(ids_b), "identical" if sa.sha256 == sb.sha256 else "differs")
            is_template = cid in KNOWN_TEMPLATE_SLIDE_IDS
            if is_template:
                detail += "; TEMPLATE IDENTIFIER (%s), not evidence of a relation" % KNOWN_TEMPLATE_SLIDE_IDS[cid]
            result.matches.append(Match("slide", cid, files[i].name, sa.label, "", files[j].name, sb.label, "", detail,
                                        template=is_template))
            matched_slides.add((i, sa.part, j, sb.part))
            if not is_template:
                summary(i, j).slides += 1
        by_file: Dict[int, List[Slide]] = defaultdict(list)
        for i, s in occ:
            by_file[i].append(s)
        for i, group in by_file.items():
            if len(group) > 1:
                result.duplicates.append(Duplicate("slide", cid, files[i].name, ", ".join(s.label for s in group)))

    # ---- objects ----------------------------------------------------------
    for cid, occ in sorted(obj_idx.items()):
        for (i, sa, oa), (j, sb, ob) in combinations(occ, 2):
            if i == j:
                continue
            inside = (i, sa.part, j, sb.part) in matched_slides
            result.matches.append(Match("object", cid, files[i].name, sa.label, _obj_label(oa),
                                        files[j].name, sb.label, _obj_label(ob),
                                        "", inside))
            if not inside:
                summary(i, j).objects += 1
        by_file2: Dict[int, List[str]] = defaultdict(list)
        for i, s, o in occ:
            by_file2[i].append("%s: %s" % (s.label, _obj_label(o)))
        for i, places in by_file2.items():
            if len(places) > 1:
                result.duplicates.append(Duplicate("object", cid, files[i].name, "; ".join(places)))

    # ---- tables -----------------------------------------------------------
    for (i, sa, oa, ra, ca), (j, sb, ob, rb, cb) in combinations(tables, 2):
        rows, cols = ra & rb, ca & cb
        if len(rows) + len(cols) < MIN_SHARED_TABLE_IDS:
            continue
        if i == j:  # the same row and column identifiers in two tables of one file
            ident = ", ".join(sorted(rows | cols, key=int)[:4]) + (" ..." if len(rows | cols) > 4 else "")
            result.duplicates.append(Duplicate("table", ident, files[i].name, "%s: %s; %s: %s" % (
                sa.label, _obj_label(oa), sb.label, _obj_label(ob))))
            continue
        detail = "%d of %d / %d row IDs and %d of %d / %d column IDs shared" % (
            len(rows), len(ra), len(rb), len(cols), len(ca), len(cb))
        ident = ", ".join(sorted(rows | cols, key=int)[:4]) + (" ..." if len(rows | cols) > 4 else "")
        result.matches.append(Match("table", ident, files[i].name, sa.label, _obj_label(oa),
                                    files[j].name, sb.label, _obj_label(ob), detail,
                                    (i, sa.part, j, sb.part) in matched_slides))
        if (i, sa.part, j, sb.part) not in matched_slides:
            summary(i, j).tables += 1

    result.pairs = sorted((p for p in pair.values() if p.total), key=lambda p: (-p.total, p.file_a, p.file_b))
    order = {"slide": 0, "table": 1, "object": 2}
    result.matches.sort(key=lambda m: (order[m.kind], m.file_a, m.file_b, _natural(m.slide_a), m.identifier))
    return result


# ---- links between the slides of two files (used by the diagrams) ----------
@dataclass
class Link:
    a: int  # index of the slide in file A
    b: int  # index of the slide in file B
    kind: str  # "slide", "template", "table" or "object"
    identical: bool = False  # slide parts are byte-identical
    shared: int = 0  # number of shared object identifiers
    label: str = ""


def table_ids(f: PptxFile) -> set:
    """All row and column identifiers of a file that are treated as random."""
    out = set()
    for s in f.slides:
        for o in s.objects:
            out |= _random_ids(o.row_ids) | _random_ids(o.col_ids)
    return out


def object_ids(f: PptxFile) -> set:
    return {o.creation_id for s in f.slides for o in s.objects if o.creation_id}


def is_shared(o: SlideObject, other_objects: set, other_tables: set) -> bool:
    """True if the object, or the rows and columns of the table, also occur in the other file."""
    if o.creation_id and o.creation_id in other_objects:
        return True
    return len((_random_ids(o.row_ids) | _random_ids(o.col_ids)) & other_tables) >= MIN_SHARED_TABLE_IDS


def pair_links(fa: PptxFile, fb: PptxFile) -> List[Link]:
    """One link for every pair of slides that share an identifier."""
    links: List[Link] = []
    for i, sa in enumerate(fa.slides):
        ids_a = {o.creation_id for o in sa.objects if o.creation_id}
        for j, sb in enumerate(fb.slides):
            shared = len(ids_a & {o.creation_id for o in sb.objects if o.creation_id})
            if sa.creation_id and sa.creation_id == sb.creation_id:
                same = sa.sha256 == sb.sha256
                if sa.creation_id in KNOWN_TEMPLATE_SLIDE_IDS:  # equal only because both files came from the template
                    links.append(Link(i, j, "template", same, shared, "template identifier"))
                else:
                    links.append(Link(i, j, "slide", same, shared, "identical" if same else "same slide, content differs"))
                continue
            tables = 0
            for oa in sa.objects:
                ta = _random_ids(oa.row_ids) | _random_ids(oa.col_ids)
                if ta and any(len(ta & (_random_ids(ob.row_ids) | _random_ids(ob.col_ids))) >= MIN_SHARED_TABLE_IDS
                              for ob in sb.objects):
                    tables += 1
            if tables:
                links.append(Link(i, j, "table", False, shared, "table" if tables == 1 else "%d tables" % tables))
            elif shared:
                links.append(Link(i, j, "object", False, shared, "%d object%s" % (shared, "" if shared == 1 else "s")))
    return links

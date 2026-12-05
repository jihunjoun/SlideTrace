"""Read creation identifiers from a PPTX file.

The package is read directly from the ZIP container. Nothing is extracted to
disk and the input file is never modified.
"""

from __future__ import annotations

import hashlib
import posixpath
import re
import zipfile
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "a16": "http://schemas.microsoft.com/office/drawing/2014/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
}

# Elements of a shape tree that represent an object on the slide.
OBJECT_TAGS = {
    "sp": "shape",
    "pic": "picture",
    "graphicFrame": "graphic frame",
    "cxnSp": "connector",
    "grpSp": "group",
    "contentPart": "content part",
}

GRAPHIC_KINDS = {
    "http://schemas.openxmlformats.org/drawingml/2006/table": "table",
    "http://schemas.openxmlformats.org/drawingml/2006/chart": "chart",
    "http://schemas.openxmlformats.org/drawingml/2006/diagram": "diagram",
    "http://schemas.openxmlformats.org/presentationml/2006/ole": "embedded object",
}

GOOGLE_NAME = re.compile(r"^Google Shape;\d+;")


def _q(prefix: str, name: str) -> str:
    return "{%s}%s" % (NS[prefix], name)


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


@dataclass
class SlideObject:
    """One object (shape, picture, table, ...) on a slide."""

    kind: str
    name: str = ""
    shape_id: str = ""
    creation_id: str = ""  # a16:creationId (GUID), upper case, with braces
    mod_id: str = ""  # p14:modId
    placeholder: str = ""
    text: str = ""
    depth: int = 0  # nesting level inside groups
    row_ids: List[str] = field(default_factory=list)  # a16:rowId of a table
    col_ids: List[str] = field(default_factory=list)  # a16:colId of a table
    # position and size on the slide in EMU (x, y, width, height); None if unknown
    box: Optional[Tuple[int, int, int, int]] = None
    ph_idx: str = ""


@dataclass
class Slide:
    part: str  # e.g. ppt/slides/slide3.xml
    position: int  # 1-based position in the presentation, 0 if not listed
    sld_id: str = ""  # p:sldId/@id in presentation.xml
    creation_id: str = ""  # p14:creationId
    sha256: str = ""  # hash of the slide part
    objects: List[SlideObject] = field(default_factory=list)
    error: str = ""

    @property
    def label(self) -> str:
        return "slide %d" % self.position if self.position else posixpath.basename(self.part)


@dataclass
class PptxFile:
    path: str
    name: str
    size: int = 0
    sha256: str = ""
    application: str = ""
    app_version: str = ""
    created: str = ""
    modified: str = ""
    last_modified_by: str = ""
    revision: str = ""
    has_app_props: bool = False
    has_custom_props: bool = False
    slide_width: int = 12192000  # EMU, from p:sldSz
    slide_height: int = 6858000
    slides: List[Slide] = field(default_factory=list)
    error: str = ""

    # ---- counts used for the producer indicators -------------------------
    @property
    def object_count(self) -> int:
        return sum(len(s.objects) for s in self.slides)

    @property
    def slides_with_id(self) -> int:
        return sum(1 for s in self.slides if s.creation_id)

    @property
    def objects_with_id(self) -> int:
        return sum(1 for s in self.slides for o in s.objects if o.creation_id)

    @property
    def google_style_names(self) -> int:
        return sum(1 for s in self.slides for o in s.objects if GOOGLE_NAME.match(o.name))

    @property
    def indicators(self) -> List[str]:
        """Observations about which software may have written the file.

        These are descriptions of what is present in the package. They are
        limited to the applications examined in the accompanying study and are
        not a determination of the producing software.
        """
        out: List[str] = []
        if self.error:
            return out
        n_s, n_o = len(self.slides), self.object_count
        out.append("p14:creationId on %d of %d slides" % (self.slides_with_id, n_s))
        out.append("a16:creationId on %d of %d objects" % (self.objects_with_id, n_o))
        if self.google_style_names:
            out.append("%d object names in the form 'Google Shape;n;pn' (Google Slides)" % self.google_style_names)
        if not self.has_app_props:
            out.append("docProps/app.xml is absent")
        if self.has_custom_props:
            out.append("docProps/custom.xml is present")
        if n_s and self.slides_with_id == n_s and n_o and self.objects_with_id == 0:
            out.append("slide identifiers without object identifiers (pattern observed for HanShow 2024)")
        if any(s.creation_id == "109857222" for s in self.slides):
            out.append("contains the fixed slide identifier 109857222 of the PowerPoint for the web blank presentation")
        if n_s and self.slides_with_id == 0 and self.objects_with_id == 0:
            out.append("no creation identifiers in the file")
        return out


def _attr_id(parent: Optional[ET.Element], path: str, attr: str) -> str:
    if parent is None:
        return ""
    el = parent.find(path, NS)
    return (el.get(attr) or "").strip() if el is not None else ""


def _int(value: Optional[str], default: int = 0) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _xfrm(el: ET.Element) -> Optional[ET.Element]:
    """Return the transform element of an object, wherever its type keeps it."""
    for child in el:
        local = _local(child.tag)
        if local == "xfrm":
            return child
        if local in ("spPr", "grpSpPr"):
            return child.find("a:xfrm", NS)
    return None


def _raw_box(xfrm: Optional[ET.Element]) -> Optional[Tuple[int, int, int, int]]:
    if xfrm is None:
        return None
    off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    return _int(off.get("x")), _int(off.get("y")), _int(ext.get("cx")), _int(ext.get("cy"))


# A transform maps coordinates inside a group to slide coordinates: (scale x, scale y, shift x, shift y)
IDENTITY = (1.0, 1.0, 0.0, 0.0)


def _apply(tf, box):
    sx, sy, tx, ty = tf
    x, y, w, h = box
    return int(tx + x * sx), int(ty + y * sy), int(w * sx), int(h * sy)


def _child_transform(tf, xfrm: Optional[ET.Element]):
    box = _raw_box(xfrm)
    if box is None:
        return tf
    ch_off, ch_ext = xfrm.find("a:chOff", NS), xfrm.find("a:chExt", NS)
    if ch_off is None or ch_ext is None:
        return tf
    cw, ch = _int(ch_ext.get("cx")), _int(ch_ext.get("cy"))
    if cw <= 0 or ch <= 0:
        return tf
    gx, gy = box[2] / cw, box[3] / ch
    sx, sy, tx, ty = tf
    return (sx * gx, sy * gy,
            tx + sx * (box[0] - _int(ch_off.get("x")) * gx),
            ty + sy * (box[1] - _int(ch_off.get("y")) * gy))


def _parse_object(el: ET.Element, kind: str, depth: int, tf=IDENTITY) -> SlideObject:
    obj = SlideObject(kind=kind, depth=depth)
    raw = _raw_box(_xfrm(el))
    if raw is not None:
        obj.box = _apply(tf, raw)
    nv = next((c for c in el if _local(c.tag).startswith("nv") and _local(c.tag).endswith("Pr")), None)
    if nv is not None:
        c_nv_pr = next((c for c in nv if _local(c.tag) == "cNvPr"), None)
        if c_nv_pr is not None:
            obj.name = c_nv_pr.get("name", "")
            obj.shape_id = c_nv_pr.get("id", "")
            obj.creation_id = _attr_id(c_nv_pr, "a:extLst/a:ext/a16:creationId", "id").upper()
        nv_pr = next((c for c in nv if _local(c.tag) == "nvPr"), None)
        if nv_pr is not None:
            obj.mod_id = _attr_id(nv_pr, "p:extLst/p:ext/p14:modId", "val")
            ph = nv_pr.find("p:ph", NS)
            if ph is not None:
                obj.placeholder = ph.get("type", "body")
                obj.ph_idx = ph.get("idx", "")
    if _local(el.tag) == "graphicFrame":
        data = el.find("a:graphic/a:graphicData", NS)
        if data is not None:
            obj.kind = GRAPHIC_KINDS.get(data.get("uri", ""), "graphic frame")
        obj.row_ids = [e.get("val", "") for e in el.iter(_q("a16", "rowId")) if e.get("val")]
        obj.col_ids = [e.get("val", "") for e in el.iter(_q("a16", "colId")) if e.get("val")]
    if _local(el.tag) != "grpSp":
        # Runs of one paragraph are joined without a space: an application may split a word into runs.
        paragraphs = ("".join(t.text or "" for t in p.iter(_q("a", "t"))).strip() for p in el.iter(_q("a", "p")))
        obj.text = " ".join(p for p in paragraphs if p)[:80]
    return obj


def _walk_tree(tree: ET.Element, depth: int, out: List[SlideObject], tf=IDENTITY) -> None:
    for child in tree:
        local = _local(child.tag)
        if child.tag == _q("mc", "AlternateContent"):
            # Read the preferred representation only. The fallback repeats the
            # same object and would otherwise be counted twice.
            choice = child.find("mc:Choice", NS)
            if choice is not None:
                _walk_tree(choice, depth, out, tf)
            continue
        if local not in OBJECT_TAGS:
            continue
        out.append(_parse_object(child, OBJECT_TAGS[local], depth, tf))
        if local == "grpSp":
            _walk_tree(child, depth + 1, out, _child_transform(tf, _xfrm(child)))


def _parse_slide(data: bytes, part: str, position: int, sld_id: str) -> Slide:
    slide = Slide(part=part, position=position, sld_id=sld_id, sha256=hashlib.sha256(data).hexdigest())
    try:
        root = ET.fromstring(data)
    except ET.ParseError as exc:
        slide.error = "XML error: %s" % exc
        return slide
    c_sld = root.find("p:cSld", NS)
    slide.creation_id = _attr_id(c_sld, "p:extLst/p:ext/p14:creationId", "val")
    tree = c_sld.find("p:spTree", NS) if c_sld is not None else None
    if tree is not None:
        _walk_tree(tree, 0, slide.objects)
    return slide


def _related_part(z: zipfile.ZipFile, names: set, part: str, kind: str) -> str:
    """Follow the first relationship of a part whose type ends with the given word."""
    rels_name = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    if rels_name not in names:
        return ""
    try:
        rels = ET.fromstring(z.read(rels_name))
    except ET.ParseError:
        return ""
    for rel in rels.findall("rel:Relationship", NS):
        if rel.get("Type", "").endswith("/" + kind) and rel.get("TargetMode") != "External":
            target = rel.get("Target", "")
            found = target.lstrip("/") if target.startswith("/") else posixpath.normpath(
                posixpath.join(posixpath.dirname(part), target))
            return found if found in names else ""
    return ""


def _placeholder_boxes(z: zipfile.ZipFile, part: str) -> List[tuple]:
    """Return [(type, idx, box)] for the placeholders of a layout or master."""
    out: List[tuple] = []
    try:
        root = ET.fromstring(z.read(part))
    except (KeyError, ET.ParseError):
        return out
    for ph in root.iter(_q("p", "ph")):
        for sp in root.iter():
            nv = sp.find("p:nvSpPr/p:nvPr", NS)
            if nv is not None and ph in list(nv):
                out.append((ph.get("type", "body"), ph.get("idx", ""), _raw_box(_xfrm(sp))))
                break
    return out


PH_ALIASES = {"ctrTitle": "title", "subTitle": "body", "obj": "body"}


class _Inherited:
    """Looks up the position of a placeholder that has none of its own.

    PowerPoint omits the transform of a placeholder when it is unchanged from
    the slide layout, so the position has to be taken from the layout or the
    slide master. It is used for drawing only.
    """

    def __init__(self, z: zipfile.ZipFile, names: set):
        self.z, self.names, self.cache = z, names, {}

    def _boxes(self, part: str) -> List[tuple]:
        if part not in self.cache:
            self.cache[part] = _placeholder_boxes(self.z, part) if part else []
        return self.cache[part]

    def fill(self, slide: "Slide") -> None:
        if all(o.box or not o.placeholder for o in slide.objects):
            return
        layout = _related_part(self.z, self.names, slide.part, "slideLayout")
        master = _related_part(self.z, self.names, layout, "slideMaster") if layout else ""
        for o in slide.objects:
            if o.box or not o.placeholder:
                continue
            kind = o.placeholder
            for typ, idx, box in self._boxes(layout):
                if (o.ph_idx and idx == o.ph_idx) or (not o.ph_idx and typ == o.placeholder):
                    kind = typ
                    o.box = box
                    break
            if o.box is None:
                wanted = {kind, PH_ALIASES.get(kind, kind)}
                for typ, _idx, box in self._boxes(master):
                    if typ in wanted and box:
                        o.box = box
                        break


def _slide_order(z: zipfile.ZipFile, names: set) -> List[tuple]:
    """Return [(part, sldId)] in presentation order."""
    order: List[tuple] = []
    try:
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
    except (KeyError, ET.ParseError):
        return order
    targets: Dict[str, str] = {}
    for rel in rels.findall("rel:Relationship", NS):
        target = rel.get("Target", "")
        part = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("ppt", target))
        targets[rel.get("Id", "")] = part
    for sld in pres.findall("p:sldIdLst/p:sldId", NS):
        part = targets.get(sld.get(_q("r", "id"), ""), "")
        if part in names:
            order.append((part, sld.get("id", "")))
    return order


def _read_properties(z: zipfile.ZipFile, names: set, f: PptxFile) -> None:
    f.has_app_props = "docProps/app.xml" in names
    f.has_custom_props = "docProps/custom.xml" in names
    try:
        if f.has_app_props:
            app = ET.fromstring(z.read("docProps/app.xml"))
            f.application = app.findtext("ep:Application", "", NS)
            f.app_version = app.findtext("ep:AppVersion", "", NS)
        if "docProps/core.xml" in names:
            core = ET.fromstring(z.read("docProps/core.xml"))
            f.created = core.findtext("dcterms:created", "", NS)
            f.modified = core.findtext("dcterms:modified", "", NS)
            f.last_modified_by = core.findtext("cp:lastModifiedBy", "", NS)
            f.revision = core.findtext("cp:revision", "", NS)
    except ET.ParseError:
        pass


def parse_pptx(path: str) -> PptxFile:
    """Parse one PPTX file. Errors are reported in the result, not raised."""
    import os

    f = PptxFile(path=path, name=os.path.basename(path))
    try:
        f.size = os.path.getsize(path)
        h = hashlib.sha256()
        with open(path, "rb") as fh:
            for block in iter(lambda: fh.read(1 << 20), b""):
                h.update(block)
        f.sha256 = h.hexdigest()
        with zipfile.ZipFile(path) as z:
            names = set(z.namelist())
            _read_properties(z, names, f)
            inherited = _Inherited(z, names)
            order = _slide_order(z, names)
            listed = {part for part, _ in order}
            extra = sorted(
                (n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n) and n not in listed),
                key=lambda n: int(re.search(r"(\d+)\.xml$", n).group(1)),
            )
            for pos, (part, sld_id) in enumerate(order, 1):
                f.slides.append(_parse_slide(z.read(part), part, pos, sld_id))
            for part in extra:  # slide parts not referenced by presentation.xml
                f.slides.append(_parse_slide(z.read(part), part, 0, ""))
            for s in f.slides:
                inherited.fill(s)
            try:
                size = ET.fromstring(z.read("ppt/presentation.xml")).find("p:sldSz", NS)
                if size is not None and _int(size.get("cx")) > 0 and _int(size.get("cy")) > 0:
                    f.slide_width, f.slide_height = _int(size.get("cx")), _int(size.get("cy"))
            except (KeyError, ET.ParseError):
                pass
            if not order and not extra:
                f.error = "No slides found (not a presentation?)"
    except zipfile.BadZipFile:
        f.error = "Not a ZIP package (encrypted or legacy .ppt file?)"
    except OSError as exc:
        f.error = str(exc)
    return f

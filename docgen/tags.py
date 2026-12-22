"""Find the <wr:...> tags in a Word part and turn each one into a marker element.

Windward's designer has stored tags in several ways. All of these are read:
  * fields:           { AUTOTEXTLIST \\t "<wr:out select='...'/>" }
  * content controls: the tag is in the control's Tag property
  * plain text:       <wr:out select='...'/> typed into the document
  * drawings:         the tag is in the alt text of a chart or picture
"""
import copy
import html
import itertools
import re

from lxml import etree

from .errors import DocgenError
from .package import MC, W, WP, XML_SPACE, w

M = "urn:docgen:marker"
MARK = f"{{{M}}}tag"          # a tag that stands between runs
DRAWING_TAG = f"{{{M}}}id"    # attribute on wp:docPr: this drawing carries a tag
CONTROL = f"{{{M}}}control"   # attribute on w:p: a control tag was here
OUTPUT = f"{{{M}}}output"     # attribute on w:p: an out tag was here

ATTRS = r"(?:\s+[\w:.-]+\s*=\s*(?:'[^']*'|\"[^\"]*\"))*"
TAG_RE = re.compile(rf"<(/?)wr:(\w+)({ATTRS})\s*(/?)>")
ATTR_RE = re.compile(r"([\w:.-]+)\s*=\s*(?:'([^']*)'|\"([^\"]*)\")")
SMART = str.maketrans({"\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"', "\u00a0": " "})

OPENERS = {"foreach", "if", "switch", "link"}
SEPARATORS = {"else": "if", "case": "switch"}
BLOCKS = {w(n) for n in ("body", "tc", "txbxContent", "hdr", "ftr", "footnote", "endnote", "comment")}


class Tag:
    def __init__(self, name, attrs, closing, raw):
        self.name, self.attrs, self.closing, self.raw = name, attrs, closing, raw
        self.group = None

    def get(self, key, default=""):
        return self.attrs.get(key.lower(), default)

    @property
    def select(self):
        for key in ("select", "test", "value"):
            if key in self.attrs:
                return self.attrs[key]
        return ""

    @property
    def enabled(self):
        return self.get("enabled", "on").lower() not in ("off", "autotag-only", "false")


class Group:
    """An open tag, its else/case tags and its close tag."""

    def __init__(self, tag, marker):
        self.tag, self.open, self.seps, self.close = tag, marker, [], None
        self.rows = None  # the table, when the tags sit in different cells of one table

    @property
    def markers(self):
        return [self.open, *self.seps, self.close]


def parse_tags(text):
    out = []
    for m in TAG_RE.finditer(text.translate(SMART)):
        attrs = {k.lower(): html.unescape(a or b) for k, a, b in ATTR_RE.findall(m.group(3))}
        out.append(Tag(m.group(2).lower(), attrs, bool(m.group(1)), m.group(0)))
    return out


class Story:
    """One document part (body, header, footer, notes) prepared for processing."""

    def __init__(self, root, part, ids=None):
        self.root, self.part = root, part
        self.tags, self.groups = {}, {}
        self.ids = ids if ids is not None else itertools.count(1)
        self._drop_fallbacks()
        self._fields()
        self._content_controls()
        for p in list(root.iter(w("p"))):
            self._plain_text(p)
        self._drawings()
        self._unwrap_controls()
        self._pair()
        for group in self.groups.values():
            self._place(group)

    # -- finding tags

    def _marker(self, tag, rpr=None):
        el = etree.Element(MARK, id=str(next(self.ids)), nsmap={"wrm": M})
        self.tags[el.get("id")] = tag
        if rpr is not None:
            el.append(copy.deepcopy(rpr))
        return el

    def _drop_fallbacks(self):
        """A text box is stored twice; keep one copy when it has tags, so they run once."""
        for alt in list(self.root.iter(f"{{{MC}}}AlternateContent")):
            choice, fallback = alt.find(f"{{{MC}}}Choice"), alt.find(f"{{{MC}}}Fallback")
            if choice is not None and fallback is not None and "wr:" in etree.tostring(fallback, encoding="unicode"):
                alt.remove(fallback)

    def _fields(self):
        for simple in list(self.root.iter(w("fldSimple"))):
            tags = parse_tags(_unescape_field(simple.get(w("instr"), "")))
            if tags:
                rpr = simple.find(f"{w('r')}/{w('rPr')}")
                for tag in tags:
                    simple.addprevious(self._marker(tag, rpr))
                simple.getparent().remove(simple)

        if "wr:" not in "".join(t.text or "" for t in self.root.iter(w("instrText"))):
            return
        for run in list(self.root.iter(w("r"))):
            if run.find(w("fldChar")) is not None or run.find(w("instrText")) is not None:
                split_run(run)
        stack = []
        for run in list(self.root.iter(w("r"))):
            char = run.find(w("fldChar"))
            kind = char.get(w("fldCharType")) if char is not None else None
            if kind == "begin":
                stack.append({"runs": [], "instr": "", "result": False, "rpr": None})
            for field in stack:
                field["runs"].append(run)
            if not stack:
                continue
            top = stack[-1]
            if kind == "separate":
                top["result"] = True
            elif kind == "end":
                stack.pop()
                tags = parse_tags(_unescape_field(top["instr"]))
                if tags:
                    self._replace_field(top, tags)
            elif top["result"]:
                if top["rpr"] is None:
                    top["rpr"] = run.find(w("rPr"))
            else:
                top["instr"] += "".join(t.text or "" for t in run.iter(w("instrText")))

    def _replace_field(self, field, tags):
        begin = field["runs"][0]
        rpr = field["rpr"] if field["rpr"] is not None else begin.find(w("rPr"))
        for tag in tags:
            begin.addprevious(self._marker(tag, rpr))
        home = parent_of(begin, w("p"))
        for run in field["runs"]:
            if run.getparent() is None:
                continue
            p = parent_of(run, w("p"))
            run.getparent().remove(run)
            if p is not None and p is not home and p.getparent() is not None:
                if p.find(f".//{w('r')}") is None and p.find(f".//{MARK}") is None:
                    p.getparent().remove(p)

    def _content_controls(self):
        for sdt in list(self.root.iter(w("sdt"))):
            props = sdt.find(w("sdtPr"))
            if props is None:
                continue
            values = [el.get(w("val"), "") for el in props if el.tag in (w("tag"), w("alias"))]
            tags = next((t for t in map(parse_tags, values) if t), None)
            if not tags:
                continue
            rpr = sdt.find(f".//{w('sdtContent')}//{w('r')}/{w('rPr')}")
            markers = [self._marker(t, rpr) for t in tags]
            if sdt.getparent().tag in BLOCKS:
                p = etree.Element(w("p"))
                ppr = sdt.find(f".//{w('sdtContent')}//{w('pPr')}")
                if ppr is not None:
                    p.append(copy.deepcopy(ppr))
                p.extend(markers)
                sdt.addprevious(p)
            else:
                for marker in markers:
                    sdt.addprevious(marker)
            sdt.getparent().remove(sdt)

    def _plain_text(self, p):
        def texts():
            return [t for t in p.iter(w("t")) if parent_of(t, w("p")) is p]

        if "wr:" not in "".join(t.text or "" for t in texts()):
            return
        for run in [r for r in p.iter(w("r")) if parent_of(r, w("p")) is p]:
            split_run(run)
        nodes = texts()
        whole = "".join(t.text or "" for t in nodes)
        for m in reversed(list(TAG_RE.finditer(whole.translate(SMART)))):
            pos, hit = 0, []
            for t in nodes:
                end = pos + len(t.text or "")
                if pos < m.end() and end > m.start():
                    hit.append((t, pos))
                pos = end
            (first, first_pos), (last, last_pos) = hit[0], hit[-1]
            run = parent_of(first, w("r"))
            tail = (last.text or "")[m.end() - last_pos:]
            after = copy.deepcopy(parent_of(last, w("r")))
            head = (first.text or "")[:m.start() - first_pos]
            for t, _ in hit[1:]:
                set_text(t, "")
            set_text(first, head)
            marker = self._marker(parse_tags(m.group(0))[0], run.find(w("rPr")))
            run.addnext(marker)
            if tail:
                set_text(after.find(w("t")), tail)
                marker.addnext(after)
        for t in texts():
            run = parent_of(t, w("r"))
            if not t.text and run is not None and run.getparent() is not None:
                run.getparent().remove(run)

    def _drawings(self):
        for props in self.root.iter(f"{{{WP}}}docPr"):
            for attr in ("descr", "title"):
                tags = parse_tags(props.get(attr, ""))
                if tags:
                    number = str(next(self.ids))
                    self.tags[number] = tags[0]
                    props.set(DRAWING_TAG, number)
                    del props.attrib[attr]
                    break

    def _unwrap_controls(self):
        """Ordinary content controls that contain tags are replaced by their content."""
        for sdt in reversed(list(self.root.iter(w("sdt")))):
            if sdt.find(f".//{MARK}") is None and not any(
                    d.get(DRAWING_TAG) for d in sdt.iter(f"{{{WP}}}docPr")):
                continue
            content = sdt.find(w("sdtContent"))
            for child in list(content) if content is not None else []:
                sdt.addprevious(child)
            sdt.getparent().remove(sdt)
        for name in ("ins", "smartTag", "customXml"):
            for wrap in reversed(list(self.root.iter(w(name)))):
                if wrap.find(f".//{MARK}") is not None:
                    for child in list(wrap):
                        if not child.tag.endswith("Pr"):
                            wrap.addprevious(child)
                    wrap.getparent().remove(wrap)

    # -- pairing and placing

    def _pair(self):
        stack = []
        for marker in list(self.root.iter(MARK)):
            tag = self.tags[marker.get("id")]
            if tag.closing:
                if not stack or stack[-1].tag.name != tag.name:
                    expected = f"</wr:{stack[-1].tag.name}>" if stack else "no closing tag"
                    raise DocgenError(f"{tag.raw} doesn't match: expected {expected}")
                group = stack.pop()
                group.close = marker
                tag.group = group
                if group.tag.enabled:
                    self.groups[group.open.get("id")] = group
                    for m in group.markers:
                        self.tags[m.get("id")].group = group
                else:  # a disabled pair behaves as if the tags weren't there
                    for m in group.markers:
                        m.getparent().remove(m)
            elif tag.name in SEPARATORS:
                if not stack or stack[-1].tag.name != SEPARATORS[tag.name]:
                    raise DocgenError(f"{tag.raw} is outside its <wr:{SEPARATORS[tag.name]}>")
                stack[-1].seps.append(marker)
            elif tag.name in OPENERS:
                stack.append(Group(tag, marker))
        if stack:
            raise DocgenError(f"{stack[-1].tag.raw} has no </wr:{stack[-1].tag.name}>")

    def _place(self, group):
        """Move markers so a group's tags sit side by side in one paragraph, block or table."""
        markers = group.markers
        common = common_ancestor(markers)
        while common.tag not in BLOCKS and common.tag not in (w("p"), w("hyperlink"), w("tbl")):
            common = common.getparent()
        if common.tag == w("tbl"):
            group.rows = common
            for m in markers:
                cell = m
                while not (cell.tag == w("tc") and parent_of(cell, w("tbl")) is common):
                    cell = cell.getparent()
                self._lift(m, cell, group)
        elif common.tag in BLOCKS:
            for m in markers:
                self._lift(m, common, group)
        else:
            for m in markers:
                child = child_of(common, m)
                if child is not m:
                    (child.addnext if m is group.close else child.addprevious)(m)

    def _lift(self, marker, block, group):
        """Make the marker a direct child of a paragraph that is a direct child of block."""
        child = child_of(block, marker)
        if child.tag == w("p"):
            inner = child_of(child, marker)
            if inner is not marker:
                (inner.addnext if marker is group.close else inner.addprevious)(marker)
            return
        p = etree.Element(w("p"))
        (child.addnext if marker is group.close else child.addprevious)(p)
        p.append(marker)


# ---- helpers ------------------------------------------------------------------------------------

def _unescape_field(text):
    return re.sub(r'\\([\\"])', r"\1", text)


def parent_of(el, tag):
    el = el.getparent()
    while el is not None and el.tag != tag:
        el = el.getparent()
    return el


def child_of(ancestor, el):
    while el.getparent() is not ancestor:
        el = el.getparent()
    return el


def common_ancestor(elements):
    chain = list(elements[0].iterancestors())
    for el in elements[1:]:
        others = set(el.iterancestors())
        chain = [a for a in chain if a in others]
    return chain[0]


def split_run(run):
    """Give each child of a run its own run."""
    rpr = run.find(w("rPr"))
    children = [c for c in run if c is not rpr]
    for child in children[1:][::-1]:
        clone = etree.Element(w("r"), run.attrib)
        if rpr is not None:
            clone.append(copy.deepcopy(rpr))
        clone.append(child)
        run.addnext(clone)


def set_text(t, text):
    t.text = text
    t.set(XML_SPACE, "preserve")

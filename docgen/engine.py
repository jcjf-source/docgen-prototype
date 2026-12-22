"""Merge a Word template with data."""
import base64
import binascii
import copy
import io
import itertools
import re
from dataclasses import dataclass, field

from lxml import etree
from PIL import Image

from . import tags as T
from .charts import fill_chart
from .datasources import REF, Row, scalar
from .errors import DocgenError, Issue
from .formats import format_date, format_number, parse_format, to_date, to_number, to_text
from .formula import Formula, FormulaError, flatten, truthy
from .htmltext import html_runs
from .merge import import_blocks
from .package import A, C, PIC, R, W14, WP, Package, w

EMU_PER_TWIP = 635
EMU_PER_PIXEL = 9525
IMAGE_TYPES = {"PNG": ("png", "image/png"), "JPEG": ("jpeg", "image/jpeg"), "GIF": ("gif", "image/gif"),
               "BMP": ("bmp", "image/bmp"), "TIFF": ("tiff", "image/tiff")}
SYNTHETIC = "synthetic"  # attribute on w:tr: the row only carries a close tag
STORIES = ("/header", "/footer", "/footnotes", "/endnotes")


@dataclass
class Result:
    data: bytes
    issues: list = field(default_factory=list)
    imports: list = field(default_factory=list)


@dataclass
class Var:
    """A ${name}. items holds every value; index is the current one inside a forEach."""
    items: list
    index: int = 0
    source: object = None
    loop: bool = False


class Engine:
    """
    sources:    {name: Source}, as made by datasources.make_source
    parameters: {name: value}, available in the template as ${name}
    datasets:   {name: (source name, select)}
    loader:     callable(path) -> bytes, used by import tags; None turns file imports off
    """

    def __init__(self, sources=None, parameters=None, datasets=None, loader=None):
        self.sources = dict(sources or {})
        self.vars = {k: Var([v] if v is not None else []) for k, v in (parameters or {}).items()}
        self.loader = loader
        self.issues, self.imports, self.totals = [], [], {}
        self.depth = 0
        for name, (source, select) in (datasets or {}).items():
            src = self._source(source)
            self.vars[name] = Var(src.query(select, self.resolve), source=src)
            self.sources.setdefault(name, src)

    def render(self, template):
        """Return the merged .docx as a Result."""
        pkg = Package(template)
        self.render_package(pkg)
        return Result(pkg.save(), self.issues, self.imports)

    def render_package(self, pkg):
        self.depth += 1
        if self.depth > 10:
            raise DocgenError("templates import each other too deeply")
        outer = getattr(self, "pkg", None), getattr(self, "story", None), getattr(self, "cells", None)
        self.pkg = pkg
        ids = itertools.count(1)
        # The body runs first so that headers and footers can use its variables.
        names = [pkg.main] + [n for s in STORIES for n in pkg.related(pkg.main, s)]
        for name in dict.fromkeys(names):
            self._render_story(name, ids)
        self.pkg, self.story, self.cells = outer
        self.depth -= 1

    def _render_story(self, name, ids):
        root = self.pkg.xml(name)
        self.story = T.Story(root, name, ids)
        self.cells = []
        if not self.story.tags:
            return
        tops = [root.find(w("body"))] if name == self.pkg.main else [root]
        if name.rpartition("/")[2].startswith(("footnotes", "endnotes")):
            tops = list(root)
        for top in tops:
            self._run_container(top)
        self._finish(root)

    def _finish(self, root):
        for p in list(root.iter(w("p"))):
            control, output = p.attrib.pop(T.CONTROL, None), p.attrib.pop(T.OUTPUT, None)
            if control and not output and not has_content(p) and removable(p):
                p.getparent().remove(p)
        for tc in root.iter(w("tc")):
            if len(tc) == 0 or tc[-1].tag != w("p"):
                etree.SubElement(tc, w("p"))
        for i, props in enumerate(root.iter(f"{{{WP}}}docPr"), 1):
            props.set("id", str(i))
        etree.cleanup_namespaces(root, keep_ns_prefixes=[k for k in root.nsmap if k])

    # ---- values -----------------------------------------------------------------------------

    def _source(self, name):
        if name in self.sources:
            return self.sources[name]
        if not name and self.sources:
            return next(iter(self.sources.values()))
        if len(self.sources) == 1:
            only = next(iter(self.sources))
            if not only:  # an unnamed source answers for any name
                return self.sources[only]
        have = ", ".join(repr(n) for n in self.sources) or "none"
        raise DocgenError(f"the template uses data source '{name}', which was not supplied (supplied: {have})")

    def resolve(self, ref):
        """Values of ${ref}: name, name.path, name[1].path or @name[1] (does that row exist?)."""
        m = re.fullmatch(r"\s*(@?)([\w-]+)(?:\[(-?\d+)\])?(?:([./])(.*))?\s*", ref, re.S)
        if not m or m.group(2) not in self.vars:
            raise DocgenError(f"the variable ${{{ref}}} is not defined; pass it as a parameter")
        exists, name, offset, sep, path = m.groups()
        var = self.vars[name]
        if var.loop or offset is not None:
            i = var.index + int(offset or 0)
            items = [var.items[i]] if 0 <= i < len(var.items) else []
        else:
            items = var.items
        if exists:
            return [bool(items)]
        if sep:
            out = []
            for item in items:
                out.extend(self._child(var, item, path))
            items = out
        return items

    def _child(self, var, item, path):
        if isinstance(item, dict) and not isinstance(item, Row):
            from .datasources import JsonPath
            source = var.source
            return source.child(item, path, self.resolve) if source else JsonPath(path).find(item)
        if var.source is None:
            raise DocgenError(f"'.{path}' can't be read from a plain value")
        return var.source.child(item, path, self.resolve)

    def _formula(self, text, source=None):
        def data(select):
            return (source or self._source("")).query(select, self.resolve)

        def values(items):
            return [scalar(v) for v in items]

        return Formula(text, resolve=lambda r: values(self.resolve(r)),
                       data=lambda s: values(data(s)), totals=self.totals).evaluate()

    def _tag_source(self, tag):
        """The tag's data source, or None if the tag may not need one."""
        try:
            return self._source(tag.get("datasource"))
        except DocgenError:
            return None

    def evaluate(self, select, tag, mode=""):
        """Evaluate a select and return its list of raw values.

        '!' forces a query, '=' an equation and a single quote literal text. Without one of
        those the kind of select is worked out from its text, like Windward's designer does.
        """
        select = select.strip()
        source = self._tag_source(tag)
        if select[:1] == "=":
            return listed(self._formula(select[1:], source))
        if select[:1] == "'":
            return [REF.sub(lambda m: self._ref_text(m.group(1)), select[1:])]
        forced = select[:1] == "!"
        if forced:
            select = select[1:].strip()
        if not select:
            return []
        whole = re.fullmatch(r"\$\{([^{}]*)\}", select)
        if whole:
            return self.resolve(whole.group(1))
        below = re.fullmatch(r"\$\{([^{}/.]*)\}\s*[./](.+)", select, re.S)
        if below and self._is_node(below.group(1)) and (mode != "condition" or not re.search(r"[=<>]", below.group(2))):
            return self.resolve(f"{below.group(1)}.{below.group(2)}")
        if forced or mode == "query" or looks_like_query(select, source):
            return (source or self._source(tag.get("datasource"))).query(select, self.resolve)
        if mode == "condition" or (mode == "" and re.fullmatch(r"[\d.]+", select)):
            return listed(self._formula(select, source))
        return [REF.sub(lambda m: self._ref_text(m.group(1)), select)]

    def _is_node(self, name):
        var = self.vars.get(name)
        return bool(var and var.source and var.items and not isinstance(var.items[0], (str, int, float)))

    def _ref_text(self, ref):
        values = self.resolve(ref)
        return to_text(scalar(values[0])) if values else ""

    def condition(self, select, tag):
        values = self.evaluate(select, tag, "condition")
        if not values or values[0] is None:
            return False
        text = to_text(scalar(values[0]))
        if text.strip() == "":
            # The node is there but empty: true, unless the tag says notEmpty.
            is_element = isinstance(values[0], etree._Element) and len(values[0])
            return bool(is_element) or tag.get("notempty").lower() != "true"
        if select.strip()[:1] == "!":
            return True  # a query asks only whether something was found
        return truthy(scalar(values[0]))

    def _issue(self, kind, message, tag):
        self.issues.append(Issue(message, kind, tag.raw))

    # ---- groups: forEach, if, switch, link -----------------------------------------------------

    def _choices(self, group):
        """Yield the number of the segment to output, once per output, with variables set."""
        tag = group.tag
        if tag.name == "foreach":
            yield from self._loop(tag)
        elif tag.name == "if":
            if self.condition(tag.select, tag):
                yield 0
            elif group.seps:
                yield 1
        elif tag.name == "switch":
            default = None
            for i, sep in enumerate(group.seps, 1):
                case = self.story.tags[sep.get("id")]
                if not case.enabled:
                    continue
                if case.get("defaultcase").lower() == "true":
                    default = i
                    continue
                if self.condition(case.select, case):
                    yield i
                    return
            if default:
                yield default
        else:
            yield 0

    def _loop(self, tag):
        items = self.evaluate(tag.select, tag, "query")
        if len(items) == 1 and isinstance(items[0], list):  # a JsonPath that points at an array
            items = items[0]
        begin = whole_number(tag, "begin", 0)
        end = whole_number(tag, "end", len(items) - 1)
        step = max(whole_number(tag, "step", 1), 1)
        indexes = range(max(begin, 0), min(end + 1, len(items)), step)
        name, status = tag.get("var") or "varName1", tag.get("varstatus")
        saved = {n: self.vars.get(n) for n in (name, status) if n}
        source = self._tag_source(tag)
        ref = re.match(r"!?\s*\$\{\s*([\w-]+)", tag.select)
        if ref and ref.group(1) in self.vars:
            source = self.vars[ref.group(1)].source or source
        for count, i in enumerate(indexes, 1):
            self.vars[name] = Var(items, i, source, loop=True)
            if status:
                self.vars[status] = Var([{"index": i, "count": count, "first": count == 1,
                                          "last": count == len(indexes)}])
            yield 0
        for n, var in saved.items():
            if var is None:
                self.vars.pop(n, None)
            else:
                self.vars[n] = var

    # ---- blocks ---------------------------------------------------------------------------------

    def _run_container(self, container):
        children = list(container)
        keep = [c for c in children if c.tag in (w("tcPr"), w("sectPr"))]
        blocks = [c for c in children if c not in keep]
        for b in blocks:
            container.remove(b)
        result = self._run_blocks(blocks)
        section = next((k for k in keep if k.tag == w("sectPr")), None)
        for b in result:
            if section is not None:
                section.addprevious(b)
            else:
                container.append(b)

    def _run_blocks(self, blocks):
        """Process paragraphs and tables in document order.

        The text between two tags is treated as a stream, so a region may start and end in the
        middle of paragraphs. Where two cut paragraphs meet they are joined.
        """
        pending, out = list(blocks), []
        while pending:
            block = pending.pop(0)
            if block.tag == w("tbl"):
                out.extend(self._run_table(block))
                continue
            if block.tag != w("p"):
                out.append(block)
                continue
            before, stop, rest = self._run_paragraph(block)
            if stop is None:
                out.append(before)
            elif isinstance(stop, list):  # an imported document
                if has_content(before):
                    out.append(before)
                out.extend(stop)
                rest.attrib.pop(T.OUTPUT, None)
                pending.insert(0, mark(rest, T.CONTROL))
            else:
                segments, tail, pending = self._cut(stop, rest, pending)
                current = mark(before, T.CONTROL)
                for n, choice in enumerate(self._choices(stop)):
                    piece = self._run_blocks([clone(b) for b in segments[choice]])
                    if n and stop.tag.get("break"):
                        self._page_break(piece, stop.tag)
                    current = join(current, piece[0])
                    if len(piece) > 1:
                        out.append(current)
                        out.extend(piece[1:-1])
                        current = piece[-1]
                pending.insert(0, mark(join(current, tail), T.CONTROL))
        return out

    def _cut(self, group, rest, following):
        """Split the blocks after an open tag into its segments and what comes after the close tag."""
        segments, blocks, block = [[]], list(following), rest
        ends = {m.get("id") for m in [*group.seps, group.close]}
        while True:
            hit = next((c for c in block if c.tag == T.MARK and c.get("id") in ends), None) \
                if block.tag == w("p") else None
            if hit is None:
                segments[-1].append(block)
                block = blocks.pop(0)
                continue
            head, tail = split_paragraph(block, hit)
            segments[-1].append(mark(head, T.CONTROL))
            if hit.get("id") == group.close.get("id"):
                return segments, tail, blocks
            segments.append([])
            block = mark(tail, T.CONTROL)

    def _page_break(self, piece, tag):
        if tag.get("break") != "page":
            self._issue("Verify", f"break='{tag.get('break')}' was output as a page break", tag)
        run = etree.Element(w("r"))
        etree.SubElement(run, w("br")).set(w("type"), "page")
        ppr = piece[0].find(w("pPr"))
        piece[0].insert(0 if ppr is None else 1, run)

    # ---- paragraphs -------------------------------------------------------------------------------

    def _run_paragraph(self, p):
        """Return (done paragraph, what stopped it, unprocessed paragraph).

        It stops at an open tag whose close tag is in a later block, or at an imported document.
        """
        nodes = [c for c in p if c.tag != w("pPr")]
        for n in nodes:
            p.remove(n)
        done, stop, rest = self._run_nodes(nodes, p, blocks_allowed=True)
        p.extend(done)
        if stop is None:
            return p, None, None
        after = etree.Element(w("p"), p.attrib)
        if p.find(w("pPr")) is not None:
            after.append(copy.deepcopy(p.find(w("pPr"))))
        after.extend(rest)
        return p, stop, after

    def _run_nodes(self, nodes, p, blocks_allowed=False):
        pending, done = list(nodes), []
        while pending:
            node = pending.pop(0)
            if node.tag != T.MARK:
                self._run_inline(node, p)
                done.append(node)
                continue
            tag = self.story.tags[node.get("id")]
            group = tag.group
            if group is None:
                if not tag.enabled:
                    p.set(T.CONTROL, "1")
                    continue
                result = self._run_single(tag, node, p, blocks_allowed)
                if result and result[0].tag in (w("p"), w("tbl")):
                    return done, result, pending
                done.extend(result)
                continue
            p.set(T.CONTROL, "1")
            close = next((i for i, n in enumerate(pending) if n.get("id") == group.close.get("id") and n.tag == T.MARK), None)
            if close is None:
                if not blocks_allowed:
                    raise DocgenError(f"{tag.raw} and its close tag are in places that can't be combined")
                return done, group, pending
            inside, pending = pending[:close], pending[close + 1:]
            ids, segments = {m.get("id") for m in group.seps}, [[]]
            for n in inside:
                if n.tag == T.MARK and n.get("id") in ids:
                    segments.append([])
                else:
                    segments[-1].append(n)
            made = []
            chosen = False
            for choice in self._choices(group):
                chosen = True
                made.extend(self._run_nodes([clone(n) for n in segments[choice]], p)[0])
            if not chosen:
                self._note_false(group)
            done.extend(self._link(tag, made) if tag.name == "link" else made)
        return done, None, []

    def _note_false(self, group):
        if self.cells and group.tag.name == "if" and group.tag.get("deleterow").lower() != "false":
            self.cells[-1]["false_if"] = True

    def _run_inline(self, node, p):
        """Text boxes, tagged drawings, and tags inside links."""
        for box in [b for b in node.iter(w("txbxContent"))
                    if next(b.iterancestors(w("txbxContent")), None) is None]:
            self._run_container(box)
        for props in [d for d in node.iter(f"{{{WP}}}docPr") if d.get(T.DRAWING_TAG)]:
            tag = self.story.tags[props.attrib.pop(T.DRAWING_TAG)]
            if tag.enabled:
                self._run_drawing(tag, props.getparent())
        if any(c.tag == T.MARK for c in node):
            children = list(node)
            for c in children:
                node.remove(c)
            node.extend(self._run_nodes(children, p)[0])

    def _link(self, tag, nodes):
        url = to_text(scalar((self.evaluate(tag.select or tag.get("url"), tag) or [None])[0]))
        if not url:
            return nodes
        link = etree.Element(w("hyperlink"))
        if url.startswith("#"):
            link.set(w("anchor"), url[1:])
        elif re.match(r"(https?|mailto|ftp|tel):", url, re.I):
            link.set(f"{{{R}}}id", self.pkg.add_rel(self.story.part, R + "/hyperlink", url, external=True))
        else:
            self._issue("Verify", f"'{url}' is not a link that can be used", tag)
            return nodes
        link.extend(nodes)
        return [link]

    # ---- single tags --------------------------------------------------------------------------------

    def _run_single(self, tag, marker, p, blocks_allowed):
        rpr = marker.find(w("rPr"))
        if tag.name in ("set", "query"):
            p.set(T.CONTROL, "1")
            if tag.select:
                values = self.evaluate(tag.select, tag, "" if tag.name == "set" else "query")
                source = self._tag_source(tag)
                ref = re.match(r"!?\s*\$\{\s*([\w-]+)", tag.select)
                if ref and ref.group(1) in self.vars:
                    source = self.vars[ref.group(1)].source or source
            else:
                values, source = [], None
            self.vars[tag.get("var") or "varName1"] = Var(values, source=source)
            return []
        if tag.name == "out":
            p.set(T.OUTPUT, "1")
            return self._out(tag, rpr, blocks_allowed)
        if tag.name == "import":
            p.set(T.OUTPUT, "1")
            return self._import(tag, rpr, blocks_allowed)
        if tag.name == "bookmark":
            name = to_text(scalar((self.evaluate(tag.select or tag.get("name"), tag) or [""])[0]))
            number = str(100000 + int(marker.get("id")) * 100 + len(self.issues))
            start = etree.Element(w("bookmarkStart"))
            start.set(w("id"), number)
            start.set(w("name"), re.sub(r"\W", "_", name)[:40] or "bookmark")
            stop = etree.Element(w("bookmarkEnd"))
            stop.set(w("id"), number)
            return [start, stop]
        raise DocgenError(f"the tag <wr:{tag.name}> is not supported")

    def _shown(self, tag, values):
        display = tag.get("display", "always")
        if display.lower() in ("always", ""):
            return True
        if display.lower() == "notnull":
            return bool(values)
        if display.lower() == "notempty":
            return bool(values) and to_text(scalar(values[0])) != ""
        return truthy(self._formula(display.lstrip("="), self._tag_source(tag)))

    def _out(self, tag, rpr, blocks_allowed):
        values = self.evaluate(tag.select, tag)
        raw = values[0] if values else None
        value = scalar(raw)
        if value is None and "default" in tag.attrs:
            value = tag.get("default")
        if tag.get("var"):
            self.vars[tag.get("var")] = Var([value] if value is not None else [])
        if value is None:
            self._apply_conditions(tag, rpr)
            return []
        if not self._shown(tag, values):
            return []
        kind = tag.get("type").upper()
        if kind == "BITMAP":
            return [self._picture_run(tag, self._decode(tag, value), rpr)]
        if kind in ("BASE64_TEMPLATE", "HEX_TEMPLATE"):
            data = self._decode(tag, value) if kind.startswith("BASE64") else bytes.fromhex(to_text(value))
            return self._document(tag, data, rpr, blocks_allowed)
        if kind == "TEMPLATE":
            return self._html(to_text(value), rpr)
        if kind in ("PDF", "SVG"):
            raise DocgenError(f"out tags of type {kind} are not supported yet: {tag.raw}")
        text, color = self._format(tag, value, kind)
        rpr = self._apply_conditions(tag, rpr)
        return text_runs(text, rpr, color)

    def _format(self, tag, value, kind):
        spec = parse_format(tag.get("format"))
        pattern = spec.get("format") or tag.get("pattern")
        if kind == "NUMBER" or (not kind and pattern and spec.get("category") in ("number", "currency", "percentage")):
            n = to_number(value)
            if n is None:
                if kind == "NUMBER" and to_text(value).strip():
                    self._issue("Type", f"'{to_text(value)}' is not a number", tag)
                return to_text(value), None
            return format_number(n, pattern)
        if kind in ("DATE", "BOTH") or (not kind and spec.get("category") in ("date", "time")):
            d = to_date(value)
            if d is None and to_number(value) is not None:
                d = to_date(to_number(value))
            if d is None:
                if to_text(value).strip():
                    self._issue("Type", f"'{to_text(value)}' is not a date", tag)
                return to_text(value), None
            return format_date(d, pattern), None
        return to_text(value), None

    def _apply_conditions(self, tag, rpr):
        """condition='=test::cellcolor!!c0c0ff::true;;...': the first test that is true applies."""
        for rule in filter(None, tag.get("condition").split(";;")):
            test, _, action = rule.partition("::")
            if not truthy(self._formula(test.lstrip("="), self._tag_source(tag))):
                continue
            action, _, stop = action.partition("::")
            name, _, value = action.partition("!!")
            color = value.lstrip("#").upper()
            if name.lower() == "cellcolor" and re.fullmatch(r"[0-9A-F]{6}", color):
                if self.cells:
                    shade(self.cells[-1]["cell"], color)
            else:
                self._issue("Formatting", f"conditional format '{name}' is not supported", tag)
            if stop.lower() != "false":
                break
        return rpr

    def _html(self, text, rpr):
        if not re.search(r"<[a-zA-Z/!]|&\w+;", text):
            return text_runs(text, rpr)

        def link(url):
            return self.pkg.add_rel(self.story.part, R + "/hyperlink", url, external=True)

        return html_runs(text, rpr, link)

    # ---- imports, pictures and charts --------------------------------------------------------------

    def _import(self, tag, rpr, blocks_allowed):
        values = self.evaluate(tag.select, tag)
        if not self._shown(tag, values):
            return []
        names = [to_text(scalar(values[0]))] if values else []
        if tag.get("default"):
            names.append(tag.get("default"))
        error = None
        for name in filter(None, names):
            try:
                data = self._load(name)
            except DocgenError as exc:
                error = exc
                continue
            self.imports.append({"Type": tag.get("type").upper() or "TEMPLATE", "Tag": tag.raw, "Filename": name,
                                 "Children": []})
            kind = tag.get("type").upper()
            if kind == "BITMAP" or (not kind and re.search(r"\.(png|jpe?g|gif|bmp|tiff?)$", name, re.I)):
                return [self._picture_run(tag, data, rpr)]
            if kind == "TXT" or (not kind and name.lower().endswith(".txt")):
                return text_runs(data.decode("utf-8-sig", "replace"), rpr)
            return self._document(tag, data, rpr, blocks_allowed)
        if error:
            raise error
        return []

    def _load(self, name):
        if self.loader is None:
            raise DocgenError(f"file imports are turned off, so '{name}' was not read")
        return self.loader(name)

    def _document(self, tag, data, rpr, blocks_allowed):
        if data[:2] != b"PK":
            return self._html(data.decode("utf-8-sig", "replace"), rpr)
        child = Package(data)
        self.render_package(child)
        blocks = import_blocks(child, self.pkg, self.story.part)
        if blocks_allowed:
            return blocks or []
        self._issue("Verify", "a document imported in the middle of other tags was inserted as text", tag)
        runs = []
        for block in blocks:
            for p in block.iter(w("p")):
                runs += text_runs("".join(t.text or "" for t in p.iter(w("t"))) + "\n", rpr)
        return runs

    def _decode(self, tag, value):
        if isinstance(value, (bytes, bytearray, memoryview)):
            return bytes(value)
        try:
            return base64.b64decode("".join(to_text(value).split()), validate=True)
        except (binascii.Error, ValueError) as exc:
            raise DocgenError(f"the data for {tag.raw} is not base64") from exc

    def _add_image(self, tag, data):
        try:
            with Image.open(io.BytesIO(data)) as image:
                kind, size = image.format, image.size
                dpi = image.info.get("dpi", (96, 96))[0] or 96
                if kind not in IMAGE_TYPES:
                    buffer = io.BytesIO()
                    image.convert("RGBA").save(buffer, "PNG")
                    kind, data = "PNG", buffer.getvalue()
        except (OSError, Image.DecompressionBombError) as exc:
            raise DocgenError(f"the picture for {tag.raw} can't be read") from exc
        ext, content_type = IMAGE_TYPES[kind]
        name = self.pkg.add_part("word/media/docgen{}." + ext, data, content_type)
        rid = self.pkg.add_rel(self.story.part, R + "/image", "/" + name)
        scale = 914400 / float(dpi) if 20 <= float(dpi) <= 2400 else EMU_PER_PIXEL
        return rid, int(size[0] * scale), int(size[1] * scale)

    def _picture_run(self, tag, data, rpr):
        rid, cx, cy = self._add_image(tag, data)
        width, height = (whole_number(tag, k, 0) * EMU_PER_TWIP for k in ("width", "height"))
        mode = tag.get("image-size")
        if mode == "specified" and width and height:
            cx, cy = width, height
        elif width and mode != "specified-height":
            cx, cy = width, cy * width // cx
        elif height:
            cx, cy = cx * height // cy, height
        run = etree.fromstring(
            f'<w:r xmlns:w="{w("")[1:-1]}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}" xmlns:r="{R}"><w:drawing>'
            f'<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:docPr id="1" name="Picture"/><a:graphic><a:graphicData uri="{PIC}"><pic:pic><pic:nvPicPr>'
            f'<pic:cNvPr id="0" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{rid}"/>'
            f'<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/>'
            f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
            f'</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')
        return run

    def _run_drawing(self, tag, frame):
        """A tag in the alt text of a chart or picture."""
        if tag.name == "chart":
            self._chart(tag, frame)
        elif tag.name in ("out", "import"):
            values = self.evaluate(tag.select, tag)
            value = scalar(values[0]) if values else None
            blip = frame.find(f".//{{{A}}}blip")
            if value is None or blip is None:
                run = T.parent_of(frame, w("r"))
                if value is None and run is not None:
                    drawing = T.parent_of(frame, w("drawing"))
                    drawing.getparent().remove(drawing)
                elif blip is None:
                    self._issue("Verify", "the tagged drawing is not a picture", tag)
                return
            data = self._load(to_text(value)) if tag.name == "import" else self._decode(tag, value)
            rid, cx, cy = self._add_image(tag, data)
            blip.set(f"{{{R}}}embed", rid)
            for ext in blip.findall(f"{{{A}}}extLst"):
                blip.remove(ext)
            for crop in frame.iter(f"{{{A}}}srcRect"):
                crop.attrib.clear()
            extent = frame.find(f"{{{WP}}}extent")
            box = int(extent.get("cx")), int(extent.get("cy"))
            if tag.get("image-size") != "bitmap":  # fit inside the placeholder, keeping proportions
                ratio = min(box[0] / cx, box[1] / cy)
                cx, cy = int(cx * ratio), int(cy * ratio)
            for el in [extent, *frame.iter(f"{{{A}}}ext")]:
                if el.get("cx"):
                    el.set("cx", str(cx))
                    el.set("cy", str(cy))
        else:
            raise DocgenError(f"<wr:{tag.name}> can't be used on a drawing")

    def _chart(self, tag, frame):
        ref = frame.find(f".//{{{C}}}chart")
        if ref is None:
            self._issue("Verify", "the chart tag is not on a Word chart, so it was left as it is", tag)
            return
        if tag.get("graph1-select"):
            self._issue("Verify", "only the first graph of a combined chart was filled", tag)
        rid = f"{{{R}}}id"
        old = self.pkg.target(self.story.part, self.pkg.rel(self.story.part, ref.get(rid)))
        series = {}
        dates = tag.get("graph0-data0-type").lower() == "date"
        saved = self.vars.get("series")
        items = self.evaluate(tag.get("graph0-select"), tag, "query")
        if len(items) == 1 and isinstance(items[0], list):
            items = items[0]
        source = self._tag_source(tag)
        m = re.match(r"!?\s*\$\{\s*([\w-]+)", tag.get("graph0-select"))
        if m and m.group(1) in self.vars:
            source = self.vars[m.group(1)].source or source

        def value(key):
            values = self.evaluate(tag.get(key), tag)
            return scalar(values[0]) if values else None

        for i in range(len(items)):
            self.vars["series"] = Var(items, i, source, loop=True)
            name = to_text(value("graph0-series-select")) if "${" in tag.get("graph0-series-select") else ""
            category, amount = to_text(value("graph0-data0-select")), to_number(value("graph0-data1-select"))
            if amount is None:
                continue
            points = series.setdefault(name, {})
            points[category] = points.get(category, 0) + amount
        self.vars.pop("series", None)
        if saved:
            self.vars["series"] = saved
        if not series:
            self._issue("Select", "the chart has no data", tag)
            series = {"": {}}
        # Every chart needs its own part, because a loop outputs the same drawing many times.
        root = copy.deepcopy(self.pkg.xml(old))
        fill_chart(root, [(name, list(points.items())) for name, points in series.items()], dates)
        new = self.pkg.add_part("word/charts/docgen{}.xml", b"", self.pkg.content_type(old))
        self.pkg.trees[new] = root
        for r in self.pkg.rels(old):
            if not r.get("Type").endswith("/package"):
                target = r.get("Target") if r.get("TargetMode") == "External" else "/" + self.pkg.target(old, r)
                copied = etree.SubElement(self.pkg.rels(new), r.tag, r.attrib)
                copied.set("Target", target)
        ref.set(rid, self.pkg.add_rel(self.story.part, R + "/chart", "/" + new))

    # ---- tables -----------------------------------------------------------------------------------------

    def _run_table(self, table):
        rows = [c for c in table if c.tag in (w("tr"), w("sdt"))]
        for r in rows:
            table.remove(r)
        result = self._run_rows(rows, table)
        if not any(r.tag == w("tr") or r.tag == w("sdt") for r in result):
            return []
        table.extend(result)
        return [table]

    def _row_groups(self, row, table):
        for m in row.iter(T.MARK):
            group = self.story.tags[m.get("id")].group
            if group and group.rows is not None and m.get("id") == group.open.get("id"):
                if T.parent_of(m, w("tr")) is row:
                    return m, group
        return None, None

    def _run_rows(self, rows, table):
        pending, out = list(rows), []
        while pending:
            row = pending.pop(0)
            if row.tag != w("tr"):
                out.append(row)
                continue
            start, group = self._row_groups(row, table)
            if group is None:
                out.extend(self._run_cells(row))
                continue
            by_id = {m.get("id") for m in group.markers}
            region = [row]
            while not any(m.get("id") == group.close.get("id") for m in region[-1].iter(T.MARK)):
                region.append(pending.pop(0))
            found = {m.get("id"): (i, m) for i, r in enumerate(region) for m in r.iter(T.MARK) if m.get("id") in by_id}
            if len(region) == 1:
                out.extend(self._one_row(row, group, found, table))
            else:
                region_out, back = self._many_rows(region, group, found, table)
                out.extend(region_out)
                pending = back + pending
        return out

    def _one_row(self, row, group, found, table):
        """Open and close tag are in different cells of the same row."""
        tag, out = group.tag, []
        columns = tag.name == "foreach" and tag.get("order").lower() == "column"
        if columns:
            self._issue("Verify", "order='column' repeats the cells of this row only; other rows are not widened", tag)
            cells = [c for c in row if c.tag == w("tc")]
            a, b = (next(i for i, c in enumerate(cells) if found[m.get("id")][1] in c.iter(T.MARK))
                    for m in (group.open, group.close))
            drop_markers(found)
            at, block = row.index(cells[a]), cells[a:b + 1]
            for c in block:
                row.remove(c)
            for _ in self._choices(group):
                for c in block:
                    cell = clone(c)
                    self._run_cell(cell)
                    row.insert(at, cell)
                    at += 1
            return self._run_cells(row)
        ran = False
        for choice in self._choices(group):
            ran = True
            piece = clone(row)
            if group.seps:
                self._keep_segment(piece, group, choice)
            drop_markers({m.get("id"): (0, m) for m in piece.iter(T.MARK) if m.get("id") in found})
            out.extend(self._run_rows([piece], table))
        if not ran and tag.name in ("if", "switch") and tag.get("deleterow").lower() == "false":
            self._keep_segment(row, group, -1)
            drop_markers(found)
            out.extend(self._run_rows([row], table))
        return out

    def _keep_segment(self, row, group, choice):
        """Blank the parts of a row that belong to the branches that weren't chosen."""
        ids = {m.get("id"): i for i, m in enumerate([group.open, *group.seps])}
        close, segment = group.close.get("id"), None
        for el in list(row.iter(T.MARK, w("r"))):
            if el.get("id") in ids and el.tag == T.MARK:
                segment = ids[el.get("id")]
            elif el.tag == T.MARK and el.get("id") == close:
                segment = None
            elif segment is not None and segment != choice and el.getparent() is not None:
                el.getparent().remove(el)

    def _many_rows(self, region, group, found, table):
        """Tags in different rows. Each row goes to the branch where its first content is.

        A row such as '[:forEach] Totals' has content only after the close tag, so it is output
        once, after the region. Rows that hold nothing but tags are dropped, except the row of a
        closing forEach, which stays as a blank row unless it says deleteRow='true'.
        """
        tag = group.tag
        extra, back, segments = [], [], [[]]
        place = "before"
        for row in region:
            places, closes = [], False
            for el in list(row.iter(T.MARK, w("r"))):
                if el.tag == T.MARK and el.get("id") in found:
                    if el.get("id") == group.close.get("id"):
                        place, closes = "after", True
                        if not any(isinstance(p, int) for p in places):
                            self._move_closers(row, el, segments[-1])
                    elif el.get("id") == group.open.get("id"):
                        place = 0
                    else:
                        segments.append([])
                        place = len(segments) - 1
                elif has_content(el) or (el.tag == T.MARK and not self.story.tags[el.get("id")].closing):
                    places.append(place)
            markers = {i: f for i, f in found.items() if f[1] in row.iter(T.MARK)}
            drop_markers(markers)
            inside = [p for p in places if isinstance(p, int)]
            if len(set(inside)) > 1:
                self._issue("Verify", "one table row belongs to two branches; it was kept in the first", tag)
            if inside or not markers:
                segments[inside[0] if inside else place].append(row)
            elif "after" in places:
                back.append(row)
            elif "before" in places:
                extra.append(row)
            elif closes and tag.name == "foreach" and row.get(SYNTHETIC) is None \
                    and self._close_attr(group, "deleterow").lower() != "true":
                back.append(row)
        out = []
        for r in extra:
            out.extend(self._run_rows([r], table))
        for choice in self._choices(group):
            out.extend(self._run_rows([clone(r) for r in segments[choice]], table))
        return out, back

    def _move_closers(self, row, close, segment):
        """In '[:if][:forEach] Totals' the inner close tag must stay with the repeated rows.

        It moves to a row of its own, which is never output.
        """
        moved = []
        for el in row.iter(T.MARK):
            if el is close:
                break
            other = self.story.tags[el.get("id")].group
            if other and other.rows is not None and self.story.tags[el.get("id")].closing:
                if not any(m.get("id") == other.open.get("id") for m in row.iter(T.MARK)):
                    moved.append(el)
        if moved:
            holder = etree.Element(w("tr"))
            holder.set(SYNTHETIC, "1")
            p = etree.SubElement(etree.SubElement(holder, w("tc")), w("p"))
            for el in moved:
                T.parent_of(el, w("p")).set(T.CONTROL, "1")
                p.append(el)
            segment.append(holder)

    def _close_attr(self, group, name):
        return self.story.tags[group.close.get("id")].get(name)

    def _run_cells(self, row):
        """Process the cells of one finished row. Returns [] when a false 'if' emptied the row."""
        false_if = False
        for cell in [c for c in row if c.tag == w("tc")] + [
                c for s in row.iter(w("sdt")) if s.getparent() is row for c in s.iter(w("tc"))]:
            false_if |= self._run_cell(cell)
        if false_if and not any(has_content(p) for p in row.iter(w("p"))):
            return []
        return [row]

    def _run_cell(self, cell):
        self.cells.append({"cell": cell, "false_if": False})
        self._run_container(cell)
        return self.cells.pop()["false_if"]


# ---- helpers ------------------------------------------------------------------------------------------

def listed(value):
    if isinstance(value, (list, tuple)):
        return list(flatten(value))
    return [] if value is None else [value]


def whole_number(tag, name, default):
    text = tag.get(name)
    if not text:
        return default
    n = to_number(text)
    if n is None:
        raise DocgenError(f"{name}='{text}' is not a number: {tag.raw}")
    return int(n)


QUERIES = {"sql": re.compile(r"(select|with|exec|execute|call)\s", re.I), "json": re.compile(r"\$(\.|\[|$)"),
           "xml": re.compile(r"\.{0,2}/{1,2}[\w@*.]|\(+\s*/|[a-z-]+\(.*\)$")}


def looks_like_query(select, source):
    """Without a source, any kind of query counts, so that a missing source is reported."""
    kinds = [source.kind] if source else QUERIES
    return any(QUERIES[k].match(select) for k in kinds)


CONTENT = {w(n) for n in ("drawing", "pict", "object", "sym", "br", "tab", "fldChar", "footnoteReference",
                          "endnoteReference", "ptab", "cr")}


def has_content(p):
    for el in p.iter():
        if el.tag == w("t") and el.text or el.tag in CONTENT and T.parent_of(el, w("tabs")) is None:
            return True
    return False


def removable(p):
    """Taking the paragraph out must leave a valid document."""
    if p.find(f"{w('pPr')}/{w('sectPr')}") is not None:
        return False
    parent, before, after = p.getparent(), p.getprevious(), p.getnext()
    if parent.tag != w("body") and len(parent.findall(w("p"))) == 1:
        return False
    if after is None and before is not None and before.tag != w("p"):
        return False
    return not (before is not None and after is not None and before.tag == after.tag == w("tbl"))


def mark(p, name):
    p.set(name, "1")
    return p


def clone(el):
    """Copy an element for another output; ids that must be unique are dropped."""
    el = copy.deepcopy(el)
    el.tail = None
    for node in el.iter(w("p"), w("tr")):
        for name in ("paraId", "textId"):
            node.attrib.pop(f"{{{W14}}}{name}", None)
    return el


def split_paragraph(p, at):
    """Cut a paragraph at a marker, which is removed. Both halves keep the formatting."""
    tail = etree.Element(w("p"), p.attrib)
    if p.find(w("pPr")) is not None:
        tail.append(copy.deepcopy(p.find(w("pPr"))))
    index = p.index(at)
    tail.extend(list(p)[index + 1:])
    p.remove(at)
    return p, tail


def join(a, b):
    """Append b to a. As in Word, the paragraph mark that remains is b's, unless b is empty."""
    if b.tag != w("p"):
        raise DocgenError("a tag region begins or ends in a place that can't be joined")
    for name in (T.CONTROL, T.OUTPUT):
        if a.get(name):
            b.set(name, a.get(name))
    section = b.find(f"{w('pPr')}/{w('sectPr')}")
    if has_content(a) and not has_content(b) and b.find(T.MARK) is None and section is None:
        a.extend([c for c in b if c.tag != w("pPr")])
        for name in (T.CONTROL, T.OUTPUT):
            if b.get(name):
                a.set(name, b.get(name))
        return a
    at = 0 if b.find(w("pPr")) is None else 1
    for child in [c for c in a if c.tag != w("pPr")]:
        b.insert(at, child)
        at += 1
    return b


def drop_markers(found):
    for _, marker in found.values():
        p = T.parent_of(marker, w("p"))
        if p is not None:
            p.set(T.CONTROL, "1")
        marker.getparent().remove(marker)


def shade(cell, color):
    props = cell.find(w("tcPr"))
    if props is None:
        props = etree.Element(w("tcPr"))
        cell.insert(0, props)
    shd = props.find(w("shd"))
    if shd is None:
        shd = etree.Element(w("shd"))
        later = {w(n) for n in ("noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark")}
        follower = next((c for c in props if c.tag in later), None)
        if follower is not None:
            follower.addprevious(shd)
        else:
            props.append(shd)
    shd.attrib.clear()
    shd.set(w("val"), "clear")
    shd.set(w("color"), "auto")
    shd.set(w("fill"), color)


def text_runs(text, rpr, color=None):
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", text.replace("\r\n", "\n").replace("\r", "\n"))
    if not text:
        return []
    run = etree.Element(w("r"))
    if rpr is not None:
        run.append(copy.deepcopy(rpr))
    if color:
        props = run.find(w("rPr"))
        if props is None:
            props = etree.SubElement(run, w("rPr"))
        set_color(props, color)
    for i, line in enumerate(text.split("\n")):
        if i:
            etree.SubElement(run, w("br"))
        for j, part in enumerate(line.split("\t")):
            if j:
                etree.SubElement(run, w("tab"))
            if part:
                T.set_text(etree.SubElement(run, w("t")), part)
    return [run]


def set_color(props, color):
    from .htmltext import put_property
    put_property(props, "color", color)

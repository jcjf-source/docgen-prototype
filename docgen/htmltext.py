"""Turn the simple HTML that data often contains into Word runs."""
import copy
import re
from html.parser import HTMLParser

from lxml import etree

from .package import R, XML_SPACE, w

# Order of these elements inside w:rPr, from the schema.
ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow",
         "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
         "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
         "em", "lang", "eastAsianLayout", "specVanish", "oMath"]
STYLES = {"b": ("b", None), "strong": ("b", None), "i": ("i", None), "em": ("i", None), "u": ("u", "single"),
          "s": ("strike", None), "strike": ("strike", None), "del": ("strike", None),
          "sup": ("vertAlign", "superscript"), "sub": ("vertAlign", "subscript"),
          **{f"h{n}": ("b", None) for n in range(1, 7)}}
BLOCKS = {"p", "div", "ul", "ol", "li", "tr", "table", "h1", "h2", "h3", "h4", "h5", "h6", "blockquote"}
SKIP = {"script", "style", "head", "title"}


def put_property(rpr, name, value):
    old = rpr.find(w(name))
    if old is not None:
        rpr.remove(old)
    el = etree.Element(w(name))
    if value is not None:
        el.set(w("val"), value)
    place = ORDER.index(name)
    for i, child in enumerate(rpr):
        tag = etree.QName(child).localname
        if tag in ORDER and ORDER.index(tag) > place:
            rpr.insert(i, el)
            return
    rpr.append(el)


class _Reader(HTMLParser):
    def __init__(self, rpr, link):
        super().__init__(convert_charrefs=True)
        self.rpr, self.link = rpr, link
        self.out, self.open, self.lists = [], [], []
        self.pending_break = self.any_text = False

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == "br":
            self._run().append(etree.Element(w("br")))
            return
        if tag in ("img", "hr", "input", "meta", "link"):
            return
        if tag in BLOCKS:
            self.pending_break = self.any_text
        if tag in ("ul", "ol"):
            self.lists.append([tag, 0])
        color = re.search(r"(?<![-\w])color\s*:\s*#([0-9a-fA-F]{6})", attrs.get("style") or "")
        self.open.append((tag, attrs.get("href"), color.group(1).upper() if color else None))
        if tag == "li" and self.lists:
            self.lists[-1][1] += 1
            self._text("\u2022 " if self.lists[-1][0] == "ul" else f"{self.lists[-1][1]}. ")

    def handle_endtag(self, tag):
        for i in range(len(self.open) - 1, -1, -1):
            if self.open[i][0] == tag:
                del self.open[i:]
                break
        if tag in ("ul", "ol") and self.lists:
            self.lists.pop()
        if tag in BLOCKS:
            self.pending_break = self.any_text

    def handle_data(self, data):
        if any(t[0] in SKIP for t in self.open):
            return
        text = re.sub(r"[ \t\r\n]+", " ", data)
        if text.strip() or (text and self.any_text and not self.pending_break):
            self._text(text.lstrip() if self.pending_break or not self.any_text else text)

    def _text(self, text):
        run = self._run()
        t = etree.SubElement(run, w("t"))
        t.text = text
        t.set(XML_SPACE, "preserve")
        self.any_text = True

    def _run(self):
        run = etree.Element(w("r"))
        rpr = copy.deepcopy(self.rpr) if self.rpr is not None else etree.Element(w("rPr"))
        url = None
        for tag, href, color in self.open:
            if tag in STYLES:
                put_property(rpr, *STYLES[tag])
            if color:
                put_property(rpr, "color", color)
            if tag == "a" and re.match(r"(https?|mailto|ftp|tel):", href or "", re.I):
                url = href
                put_property(rpr, "color", "0563C1")
                put_property(rpr, "u", "single")
        if len(rpr):
            run.append(rpr)
        if self.pending_break:
            etree.SubElement(run, w("br"))
            self.pending_break = False
        if url:
            link = etree.Element(w("hyperlink"))
            link.set(f"{{{R}}}id", self.link(url))
            link.append(run)
            self.out.append(link)
        else:
            self.out.append(run)
        return run


def html_runs(text, rpr, link):
    reader = _Reader(rpr, link)
    reader.feed(re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text))
    reader.close()
    return reader.out

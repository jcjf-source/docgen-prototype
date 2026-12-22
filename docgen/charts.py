"""Fill the native Word chart that a chart tag is attached to."""
import copy

from lxml import etree

from .errors import DocgenError
from .formats import to_date, to_number, to_text
from .formula import serial
from .package import C


def c(name):
    return f"{{{C}}}{name}"


def fill_chart(root, series, dates=False):
    """series is a list of (name, [(category, value), ...]). Styling comes from the template."""
    plot = root.find(f".//{c('plotArea')}")
    kinds = [el for el in plot if el.tag.endswith("Chart")] if plot is not None else []
    kind = next((k for k in kinds if k.find(c("ser")) is not None), None)
    if kind is None:
        raise DocgenError("the chart in the template has no sample series to copy")
    prototypes = kind.findall(c("ser"))
    at = kind.index(prototypes[0])
    for k in kinds:
        for ser in k.findall(c("ser")):
            k.remove(ser)
    for i, (name, points) in enumerate(series):
        ser = copy.deepcopy(prototypes[min(i, len(prototypes) - 1)])
        if i >= len(prototypes):  # let Word pick the next theme colour
            for sp in ser.findall(c("spPr")):
                ser.remove(sp)
        for child in list(ser):
            if child.tag in (c("tx"), c("cat"), c("val"), c("xVal"), c("yVal"), c("bubbleSize"), c("extLst")):
                ser.remove(child)
        ser.find(c("idx")).set("val", str(i))
        ser.find(c("order")).set("val", str(i))
        if name:
            tx = etree.Element(c("tx"))
            _cache(tx, "strRef", f"Sheet1!${chr(66 + i % 25)}$1", [name])
            ser.find(c("order")).addnext(tx)
        scatter = kind.tag in (c("scatterChart"), c("bubbleChart"))
        cats = [p[0] for p in points]
        end = len(points) + 1
        cat = etree.Element(c("xVal" if scatter else "cat"))
        if dates and all(to_date(v) for v in cats):
            _cache(cat, "numRef", f"Sheet1!$A$2:$A${end}", [to_text(serial(to_date(v))) for v in cats], "m/d/yyyy")
        elif scatter:
            _cache(cat, "numRef", f"Sheet1!$A$2:$A${end}", [to_text(to_number(v) or 0) for v in cats])
        else:
            _cache(cat, "strRef", f"Sheet1!$A$2:$A${end}", [to_text(v) for v in cats])
        val = etree.Element(c("yVal" if scatter else "val"))
        column = chr(66 + i % 25)
        _cache(val, "numRef", f"Sheet1!${column}$2:${column}${end}", [to_text(v) for _, v in points])
        # Schema order: ... dLbls, trendline, errBars, cat, val, smooth, shape, extLst
        tail = next((el for el in ser if el.tag in (c("smooth"), c("shape"))), None)
        for el in (cat, val):
            if tail is not None:
                tail.addprevious(el)
            else:
                ser.append(el)
        kind.insert(at + i, ser)
    for external in root.findall(c("externalData")):
        root.remove(external)


def _cache(parent, kind, formula, values, number_format=None):
    ref = etree.SubElement(parent, c(kind))
    etree.SubElement(ref, c("f")).text = formula
    cache = etree.SubElement(ref, c("strCache" if kind == "strRef" else "numCache"))
    if kind == "numRef":
        etree.SubElement(cache, c("formatCode")).text = number_format or "General"
    etree.SubElement(cache, c("ptCount"), val=str(len(values)))
    for i, value in enumerate(values):
        pt = etree.SubElement(cache, c("pt"), idx=str(i))
        etree.SubElement(pt, c("v")).text = value

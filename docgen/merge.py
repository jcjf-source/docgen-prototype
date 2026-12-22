"""Copy the content of one Word document into another."""
import copy
import re

from lxml import etree

from .package import R, WORD_TYPES, w

NUMBERING_TYPE = WORD_TYPES + "numbering+xml"


def import_blocks(child, parent, story_part):
    """Return the child's body blocks, with everything they refer to added to the parent."""
    body = child.xml(child.main).find(w("body"))
    blocks = [copy.deepcopy(b) for b in body if b.tag != w("sectPr")]
    for block in blocks:  # section settings belong to the parent document
        for section in list(block.iter(w("sectPr"))):
            section.getparent().remove(section)
    holder = etree.Element("holder")
    holder.extend(blocks)
    for name in ("footnoteReference", "endnoteReference", "commentReference", "commentRangeStart", "commentRangeEnd"):
        for ref in list(holder.iter(w(name))):
            ref.getparent().remove(ref)
    numbers = _numbering(child, parent)
    _styles(child, parent, numbers)
    _renumber(holder, numbers)
    _relationships(holder, child, child.main, parent, story_part, {})
    return list(holder)


def _renumber(root, numbers):
    for el in root.iter(w("numId")):
        el.set(w("val"), numbers.get(el.get(w("val")), el.get(w("val"))))


def _styles(child, parent, numbers):
    """Add styles the parent lacks. A style that both have keeps the parent's look."""
    source = next(iter(child.related(child.main, "/styles")), None)
    target = next(iter(parent.related(parent.main, "/styles")), None)
    if not source or not target:
        return
    have = {s.get(w("styleId")) for s in parent.xml(target).iter(w("style"))}
    for style in child.xml(source).iter(w("style")):
        if style.get(w("styleId")) not in have:
            style = copy.deepcopy(style)
            style.attrib.pop(w("default"), None)
            _renumber(style, numbers)
            parent.xml(target).append(style)


def _numbering(child, parent):
    source = next(iter(child.related(child.main, "/numbering")), None)
    if not source:
        return {}
    target = next(iter(parent.related(parent.main, "/numbering")), None)
    if not target:
        target = parent.add_part("word/numbering{}.xml", b"", NUMBERING_TYPE)
        parent.trees[target] = etree.Element(w("numbering"), nsmap={"w": w("")[1:-1]})
        parent.add_rel(parent.main, R + "/numbering", "/" + target)
    root, new = parent.xml(target), child.xml(source)
    abstracts = {a.get(w("abstractNumId")): a for a in root.findall(w("abstractNum"))}
    next_abstract = max([int(k) for k in abstracts] or [-1]) + 1
    next_num = max([int(n.get(w("numId"))) for n in root.findall(w("num"))] or [0]) + 1
    renamed, numbers = {}, {}
    for abstract in new.findall(w("abstractNum")):
        abstract = copy.deepcopy(abstract)
        renamed[abstract.get(w("abstractNumId"))] = str(next_abstract)
        abstract.set(w("abstractNumId"), str(next_abstract))
        for name in ("nsid", "tmpl"):  # Word merges lists that share these
            for el in abstract.findall(w(name)):
                abstract.remove(el)
        next_abstract += 1
        first_num = root.find(w("num"))
        if first_num is not None:
            first_num.addprevious(abstract)
        else:
            root.append(abstract)
    for num in new.findall(w("num")):
        num = copy.deepcopy(num)
        numbers[num.get(w("numId"))] = str(next_num)
        num.set(w("numId"), str(next_num))
        ref = num.find(w("abstractNumId"))
        ref.set(w("val"), renamed.get(ref.get(w("val")), "0"))
        next_num += 1
        last = root.findall(w("num"))
        (last[-1].addnext(num) if last else root.append(num))
    return numbers


def _relationships(root, child, child_part, parent, parent_part, copied):
    names = {f"{{{R}}}{n}" for n in ("id", "embed", "link", "pict", "dm", "lo", "qs", "cs")}
    for el in root.iter():
        for attr in [a for a in el.attrib if a in names]:
            rel = child.rel(child_part, el.get(attr))
            if rel is None:
                continue
            kind, target = rel.get("Type"), rel.get("Target")
            if rel.get("TargetMode") == "External":
                el.set(attr, parent.add_rel(parent_part, kind, target, external=True))
            else:
                name = _copy_part(child, child.target(child_part, rel), parent, copied)
                el.set(attr, parent.add_rel(parent_part, kind, "/" + name))


def _copy_part(child, name, parent, copied):
    if name in copied:
        return copied[name]
    stem, _, ext = name.rpartition(".")
    data = etree.tostring(child.trees[name]) if name in child.trees else child.parts[name]
    new = parent.add_part(re.sub(r"[{}]", "", stem) + "_i{}." + ext, data, child.content_type(name))
    copied[name] = new
    for rel in child.rels(name):
        copy_rel = etree.SubElement(parent.rels(new), rel.tag, rel.attrib)
        if rel.get("TargetMode") != "External":
            copy_rel.set("Target", "/" + _copy_part(child, child.target(name, rel), parent, copied))
    return new

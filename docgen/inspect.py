"""Describe a template without running it: its data sources, variables and tags."""
import re

from lxml import etree

from . import tags as T
from .datasources import REF
from .engine import STORIES
from .package import Package


def template_tags(template):
    pkg = Package(template)
    found = []
    names = [pkg.main] + [n for s in STORIES for n in pkg.related(pkg.main, s)]
    for name in dict.fromkeys(names):
        root = pkg.xml(name)
        story = T.Story(root, name)
        for el in root.iter():
            number = el.get("id") if el.tag == T.MARK else el.get(T.DRAWING_TAG) if isinstance(el.tag, str) else None
            if number:
                found.append(story.tags[number])
    return found


def metrics(template):
    """Data sources used, and variables that the caller has to supply."""
    found = template_tags(template)
    sources, defined, used = [], {"series"}, []
    for tag in found:
        if "datasource" in tag.attrs and tag.get("datasource") not in sources:
            sources.append(tag.get("datasource"))
        defined.update(filter(None, (tag.get("var"), tag.get("varstatus"))))
        for value in tag.attrs.values():
            for ref in REF.findall(value):
                m = re.match(r"\s*@?([\w-]+)", ref)
                if m and m.group(1) not in used:
                    used.append(m.group(1))
    return {"TemplateType": "docx", "Datasources": sources, "Vars": [v for v in used if v not in defined]}


def tag_tree(template):
    root = etree.Element("tags")
    stack = [root]
    for tag in template_tags(template):
        if tag.closing:
            if len(stack) > 1:
                stack.pop()
            continue
        el = etree.SubElement(stack[-1], "tag", type=tag.name)
        for key, value in tag.attrs.items():
            if re.fullmatch(r"[A-Za-z_][\w.-]*", key) and key != "type":
                el.set(key, value)
            elif key == "type":
                el.set("data-type", value)
        if tag.name in T.OPENERS:
            stack.append(el)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", pretty_print=True)

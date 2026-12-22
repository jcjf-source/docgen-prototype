"""Read and write the parts of a .docx file."""
import io
import posixpath
import re
import zipfile

from lxml import etree

from .errors import DocgenError

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
MAX_UNZIPPED = 500 * 1024 * 1024

WORD_TYPES = "application/vnd.openxmlformats-officedocument.wordprocessingml."
WORD_MAIN = {
    WORD_TYPES + "template.main+xml",
    WORD_TYPES + "document.main+xml",
    "application/vnd.ms-word.document.macroEnabled.main+xml",
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
}


def w(name):
    return f"{{{W}}}{name}"


def parser():
    return etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=True)


class Package:
    def __init__(self, data):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                if sum(i.file_size for i in z.infolist()) > MAX_UNZIPPED:
                    raise DocgenError("the template is too large")
                self.parts = {i.filename: z.read(i) for i in z.infolist() if not i.is_dir()}
        except zipfile.BadZipFile as exc:
            raise DocgenError("the template is not a Word .docx file") from exc
        self.trees = {}
        self.types = self.xml("[Content_Types].xml")
        root_rels = self.rels("")
        main = next((r.get("Target") for r in root_rels if r.get("Type", "").endswith("/officeDocument")), None)
        self.main = (main or "").lstrip("/")
        if self.main not in self.parts or self.content_type(self.main) not in WORD_MAIN:
            raise DocgenError("only Word templates (.docx, .dotx, .docm) are supported")

    def xml(self, name):
        if name not in self.trees:
            try:
                self.trees[name] = etree.fromstring(self.parts[name], parser())
            except etree.XMLSyntaxError as exc:
                raise DocgenError(f"the template part {name} is damaged: {exc}") from exc
        return self.trees[name]

    def content_type(self, name):
        for el in self.types:
            if el.tag == f"{{{TYPES}}}Override" and el.get("PartName") == "/" + name:
                return el.get("ContentType")
        ext = name.rpartition(".")[2].lower()
        for el in self.types:
            if el.tag == f"{{{TYPES}}}Default" and el.get("Extension", "").lower() == ext:
                return el.get("ContentType")
        return None

    def set_type(self, name, content_type):
        for el in self.types:
            if el.get("PartName") == "/" + name:
                el.set("ContentType", content_type)
                return
        etree.SubElement(self.types, f"{{{TYPES}}}Override", PartName="/" + name, ContentType=content_type)

    @staticmethod
    def rels_name(part):
        folder, name = posixpath.split(part)
        return posixpath.join(folder, "_rels", name + ".rels")

    def rels(self, part):
        name = self.rels_name(part)
        if name not in self.parts and name not in self.trees:
            self.trees[name] = etree.Element(f"{{{RELS}}}Relationships", nsmap={None: RELS})
        return self.xml(name)

    def rel(self, part, rid):
        return next((r for r in self.rels(part) if r.get("Id") == rid), None)

    def target(self, part, rel):
        target = rel.get("Target")
        if target.startswith("/"):
            return target[1:]
        return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))

    def related(self, part, suffix):
        return [self.target(part, r) for r in self.rels(part)
                if r.get("Type", "").endswith(suffix) and r.get("TargetMode") != "External"]

    def add_rel(self, part, rel_type, target, external=False):
        rels = self.rels(part)
        for r in rels:
            if r.get("Type") == rel_type and r.get("Target") == target:
                return r.get("Id")
        used = [int(m.group(1)) for r in rels if (m := re.fullmatch(r"rId(\d+)", r.get("Id", "")))]
        rid = f"rId{max(used, default=0) + 1}"
        el = etree.SubElement(rels, f"{{{RELS}}}Relationship", Id=rid, Type=rel_type, Target=target)
        if external:
            el.set("TargetMode", "External")
        return rid

    def add_part(self, pattern, data, content_type):
        """Add a part under a free name such as word/media/image{}.png and return the name."""
        n = 1
        while pattern.format(n) in self.parts or pattern.format(n) in self.trees:
            n += 1
        name = pattern.format(n)
        self.parts[name] = data
        if self.content_type(name) != content_type:
            self.set_type(name, content_type)
        return name

    def save(self, keep_macros=False):
        main_type = self.content_type(self.main)
        if not keep_macros and main_type != WORD_TYPES + "document.main+xml":
            self.set_type(self.main, WORD_TYPES + "document.main+xml")
            self._drop_macros()
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            names = ["[Content_Types].xml"] + [n for n in {**self.parts, **self.trees} if n != "[Content_Types].xml"]
            for name in names:
                if name in self.trees:
                    data = etree.tostring(self.trees[name], xml_declaration=True, encoding="UTF-8", standalone=True)
                else:
                    data = self.parts[name]
                z.writestr(name, data)
        return out.getvalue()

    def _drop_macros(self):
        rels = self.rels(self.main)
        for r in list(rels):
            if "vbaProject" in r.get("Type", "") or "keyMapCustomizations" in r.get("Type", ""):
                name = self.target(self.main, r)
                rels.remove(r)
                for extra in [name, self.rels_name(name)] + self.related(name, "wordVbaData"):
                    self.parts.pop(extra, None)
                    self.trees.pop(extra, None)
                    for el in list(self.types):
                        if el.get("PartName") == "/" + extra:
                            self.types.remove(el)

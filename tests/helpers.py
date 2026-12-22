"""Small builders for templates, in the forms Windward's designer writes."""
import io
from xml.sax.saxutils import escape

import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from docgen import Engine, make_source


def add_field(p, tag, label="[tag]"):
    """The field form: { AUTOTEXTLIST \\t "<wr:...>" }."""
    code = escape(f' AUTOTEXTLIST  \\t "{tag}" ')
    for inner in ('<w:fldChar w:fldCharType="begin"/>', f'<w:instrText xml:space="preserve">{code}</w:instrText>',
                  '<w:fldChar w:fldCharType="separate"/>', f"<w:t>{label}</w:t>", '<w:fldChar w:fldCharType="end"/>'):
        p._p.append(parse_xml(f"<w:r {nsdecls('w')}>{inner}</w:r>"))


def fill(p, parts):
    """parts is text; anything that starts with a tag becomes a field."""
    for part in parts if isinstance(parts, (list, tuple)) else [parts]:
        if part.startswith(("<wr:", "</wr:")):
            add_field(p, part)
        else:
            p.add_run(part)


def template(*blocks):
    """Each block is a paragraph (text, or a list of parts) or a table: {'rows': [[cell, ...], ...]}."""
    d = docx.Document()
    for block in blocks:
        if isinstance(block, dict):
            rows = block["rows"]
            table = d.add_table(len(rows), len(rows[0]))
            for r, row in enumerate(rows):
                for c, cell in enumerate(row):
                    fill(table.cell(r, c).paragraphs[0], cell)
        else:
            fill(d.add_paragraph(), block)
    return save(d)


def save(d):
    out = io.BytesIO()
    d.save(out)
    return out.getvalue()


def render(data, xml=None, json=None, **kw):
    sources = {}
    if xml is not None:
        sources[""] = make_source("xml", xml.encode())
    if json is not None:
        sources[""] = make_source("json", json.encode())
    return Engine(kw.pop("sources", sources), **kw).render(data)


def lines(result):
    """Body content in order: a string per paragraph and a list of rows per table."""
    d = docx.Document(io.BytesIO(result.data))
    out = []
    for block in d.iter_inner_content():
        if hasattr(block, "rows"):
            out.append([[c.text for c in row.cells] for row in block.rows])
        else:
            out.append(block.text)
    return out

import base64
import io
import sqlite3

import docx
import pytest
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from helpers import add_field, fill, lines, render, save, template
from PIL import Image

from docgen import DocgenError, Engine, make_source

XML = """<shop><order id="1"><who>Ann</who><total>1234.5</total><day>2026-03-09</day><item>pen</item><item>ink</item></order>
<order id="2"><who>Bob</who><total>-20</total><day>2026-11-30</day><note/></order></shop>"""
JSON = '{"orders":[{"id":1,"who":"Ann","total":9.5,"items":[{"n":"pen"},{"n":"ink"}]},{"id":2,"who":"Bob","total":20,"items":[]}],"ok":false}'
LOOP = "<wr:forEach select='/shop/order' var='o'>"
END = "</wr:forEach>"


def test_out_formats_and_styles():
    t = template(["Total ", "<wr:out select='/shop/order[1]/total' type='NUMBER' format='category:currency;format:$#,##0.00;'/>"],
                 ["Day ", "<wr:out select='/shop/order[1]/day' type='DATE' format='category:date;format:MMMM d, yyyy;'/>"],
                 ["Neg ", "<wr:out select='/shop/order[2]/total' type='NUMBER' format='format:$#,##0_)~[Red]($#,##0);'/>"])
    r = render(t, xml=XML)
    assert lines(r) == ["Total $1,234.50", "Day March 9, 2026", "Neg ($20)"]
    red = docx.Document(io.BytesIO(r.data)).paragraphs[2].runs[-1]
    assert str(red.font.color.rgb) == "FF0000"


@pytest.mark.parametrize("form", ["text", "split", "control", "smart quotes"])
def test_other_tag_forms(form):
    tag = "<wr:out select='/shop/order[1]/who'/>"
    d = docx.Document()
    p = d.add_paragraph("Hi ")
    if form == "text":
        p.add_run(tag + "!")
    elif form == "split":
        for piece in (tag[:3], tag[3:20], tag[20:] + "!"):
            p.add_run(piece)
    elif form == "smart quotes":
        p.add_run(tag.replace("'/shop", "\u2018/shop").replace("'/>", "\u2019/>") + "!")
    else:
        val = tag.replace("<", "&lt;").replace(">", "&gt;")
        p._p.append(parse_xml(f'<w:sdt {nsdecls("w")}><w:sdtPr><w:tag w:val="{val}"/></w:sdtPr>'
                              f"<w:sdtContent><w:r><w:t>[who]</w:t></w:r></w:sdtContent></w:sdt>"))
        p.add_run("!")
    assert lines(render(save(d), xml=XML)) == ["Hi Ann!"]


def test_loop_inline_and_across_paragraphs():
    out = "<wr:out select='${o.who}'/>"
    assert lines(render(template(["All: ", LOOP, out, ";", END, " done"]), xml=XML)) == ["All: Ann;Bob; done"]
    assert lines(render(template([LOOP], ["Name ", out], ["--"], [END], "end"), xml=XML)) == \
        ["Name Ann", "--", "Name Bob", "--", "end"]


def test_loop_over_table_rows_with_totals():
    rows = [["Who", "Total"],
            [[LOOP, "<wr:out select='${o.who}'/>"], ["<wr:out select='${o.total}'/>"]],
            [[END, "Sum"], ["<wr:out select='=SUM(data(\"/shop/order/total\"))'/>"]]]
    assert lines(render(template({"rows": rows}), xml=XML)) == \
        [[["Who", "Total"], ["Ann", "1234.5"], ["Bob", "-20"], ["Sum", "1214.5"]]]
    same_row = [[[LOOP, "<wr:out select='${o.who}'/>"], ["x", END]]]
    assert lines(render(template({"rows": same_row}), xml=XML)) == [[["Ann", "x"], ["Bob", "x"]]]


def test_nested_loops_that_close_in_the_same_row():
    rows = [[[LOOP, "<wr:out select='${o.who}'/>"], ""],
            [["<wr:forEach select='${o.item}' var='i'>", "<wr:out select='${i}'/>"], "."],
            [[END, END, "Totals"], ""]]
    assert lines(render(template({"rows": rows}), xml=XML)) == \
        [[["Ann", ""], ["pen", "."], ["ink", "."], ["Bob", ""], ["Totals", ""]]]


def test_blank_closing_row_and_delete_row():
    rows = [[[LOOP, "<wr:out select='${o.who}'/>"]], [[END]]]
    assert lines(render(template({"rows": rows}), xml=XML)) == [[["Ann"], ["Bob"], [""]]]
    rows = [[[LOOP, "<wr:out select='${o.who}'/>"]], [["</wr:forEach deleteRow='true'>"]]]
    assert lines(render(template({"rows": rows}), xml=XML)) == [[["Ann"], ["Bob"]]]


def test_loop_around_a_table_repeats_the_table():
    t = template([LOOP], {"rows": [[["<wr:out select='${o.who}'/>"]]]}, [END])
    assert [b for b in lines(render(t, xml=XML)) if b] == [[["Ann"]], [["Bob"]]]


def test_loop_options():
    t = template(["<wr:forEach select='/shop/order' var='o' varStatus='s' begin='1'>", "<wr:out select='${s.index}/${s.count}/${s.last}'/>", END])
    assert lines(render(t, xml=XML)) == ["1/1/true"]
    t = template(["<wr:forEach select='/shop/order order by who desc' var='o' step='2'>", "<wr:out select='${o.who}'/>",
                  "+", "<wr:out select='${o[1].who}'/>", "<wr:if select='=${@o[2]}'>", "no", "</wr:if>", END])
    assert lines(render(t, xml=XML)) == ["Bob+Ann"]


@pytest.mark.parametrize("select, extra, expected", [
    ("/shop/order[1]/who", "", "yes"), ("/shop/none", "", "no"), ("=1 = 2", "", "no"), ("0", "", "no"),
    ("/shop/order[2]/note", "", "yes"), ("/shop/order[2]/note", "notEmpty='true'", "no")])
def test_if_else(select, extra, expected):
    t = template([f"<wr:if select='{select}' {extra}>"], "yes", ["<wr:else/>"], "no", ["</wr:if>"])
    assert lines(render(t, xml=XML)) == [expected]


def test_false_if_removes_its_row():
    rows = [["a", "b"], [["<wr:if select='/shop/none'>", "x"], ["y", "</wr:if>"]], ["c", "d"]]
    assert lines(render(template({"rows": rows}), xml=XML)) == [[["a", "b"], ["c", "d"]]]


@pytest.mark.parametrize("layout", ["paragraphs", "rows"])
@pytest.mark.parametrize("value, expected", [(1, "one"), (2, "two"), (9, "other")])
def test_switch(layout, value, expected):
    cells = [["<wr:switch>", "<wr:case select='${v} = 1'/>", "one"], ["<wr:case select='=${v}=2'/>", "two"],
             ["<wr:case defaultCase='true'/>", "other", "</wr:switch>"]]
    t = template(*cells) if layout == "paragraphs" else template({"rows": [[c] for c in cells]})
    result = lines(render(t, xml=XML, parameters={"v": value}))
    assert result == ([expected] if layout == "paragraphs" else [[[expected]]])


def test_json_paths_filters_and_nested_arrays():
    t = template(["<wr:forEach select='$.orders[?(@.total > 9)]' var='o'>", "<wr:out select='${o.who}'/>", ":",
                  "<wr:forEach select='${o.items}' var='i'>", "<wr:out select='${i.n}'/>", ",", END, " ", END],
                 ["<wr:query select='$.orders[?(@.id == ${n})]' var='q'/>", "<wr:out select=\"${q.who}\"/>"],
                 ["<wr:if select='$.ok'>", "ok", "<wr:else/>", "not ok", "</wr:if>"])
    assert lines(render(t, json=JSON, parameters={"n": 2})) == ["Ann:pen,ink, Bob: ", "Bob", "not ok"]


def test_running_total_with_set():
    t = template(["<wr:set select='0' var='sum'/>"], [LOOP, "<wr:set select='=${sum}+${o.total}' var='sum'/>", END],
                 ["Sum ", "<wr:out select='${sum}'/>"])
    assert lines(render(t, xml=XML)) == ["Sum 1214.5"]


def test_disabled_tags_are_ignored():
    t = template(["<wr:if select='0' enabled='off'>", "kept", "</wr:if>", "<wr:out select='/shop/order/who' enabled='autotag-only'/>"])
    assert lines(render(t, xml=XML)) == ["kept"]


def test_namespaces_use_def_for_the_default():
    t = template(["<wr:out select='/def:a/def:b'/>"])
    assert lines(render(t, xml="<a xmlns='urn:x'><b>hit</b></a>")) == ["hit"]


def test_values_cannot_change_a_query(tmp_path):
    db = tmp_path / "shop.db"
    con = sqlite3.connect(db)
    con.executescript("create table t(Name text, n int); insert into t values('Ann',1),('Bob',2);")
    con.close()
    sources = {"DB": make_source("sql", class_name="System.Data.SQLite", connection_string=f"Data Source={db}")}
    loop = "<wr:forEach select='SELECT * FROM t WHERE Name = ${who}' var='r' datasource='DB'>"
    t = template([loop, "<wr:out select='${r.name}-${r.N}'/>", END, "."])
    assert lines(render(t, sources=sources, parameters={"who": "Ann"})) == ["Ann-1."]
    assert lines(render(t, sources=sources, parameters={"who": "x' OR '1'='1"})) == ["."]
    t = template(["<wr:out select=\"SELECT count(*) FROM t WHERE Name LIKE '%${who}%' AND n % 2 = 1\" datasource='DB'/>"])
    assert lines(render(t, sources=sources, parameters={"who": "n"})) == ["1"]
    t = template(["<wr:out select='count(/shop/order[who = ${who}])'/>"])
    assert lines(render(t, xml=XML, parameters={"who": "x' or '1'='1"})) == ["0"]


def test_condition_colours_the_cell():
    tag = "<wr:out select='${v}' condition='=${v}=1::cellcolor!!c0c0ff::true;;=${v}=2::cellcolor!!ffffa0::true'/>"
    r = render(template({"rows": [[[tag]]]}), parameters={"v": 2})
    assert 'w:fill="FFFFA0"' in docx.Document(io.BytesIO(r.data)).element.xml


def png(size=(40, 20)):
    out = io.BytesIO()
    Image.new("RGB", size, "red").save(out, "PNG")
    return out.getvalue()


def test_bitmap_and_imports(tmp_path):
    child = docx.Document()
    child.add_paragraph("Item one", style="List Bullet")
    fill(child.add_paragraph(), ["Child of ", "<wr:out select='/shop/order[1]/who'/>"])
    child.add_picture(io.BytesIO(png()))
    (tmp_path / "child.docx").write_bytes(save(child))
    (tmp_path / "note.txt").write_text("a note")
    from docgen.files import folder_loader
    t = template(["<wr:out select='${pic}' type='BITMAP' width='1440'/>"], "before",
                 ["<wr:import select='child.docx'/>"], ["<wr:import select='note.txt'/>", "."])
    r = render(t, xml=XML, parameters={"pic": base64.b64encode(png()).decode()}, loader=folder_loader(tmp_path))
    d = docx.Document(io.BytesIO(r.data))
    assert [p.text for p in d.paragraphs] == ["", "before", "Item one", "Child of Ann", "", "a note."]
    assert (d.inline_shapes[0].width.inches, d.inline_shapes[0].height.inches) == (1, .5)
    assert len(d.inline_shapes) == 2 and len(r.imports) == 2
    with pytest.raises(DocgenError, match="outside"):
        render(template(["<wr:import select='&apos;../secret.txt'/>"]), xml=XML, loader=folder_loader(tmp_path))


def test_html_values():
    t = template(["<wr:out select='${h}' type='TEMPLATE'/>"])
    r = render(t, parameters={"h": "<p>One <b>bold</b></p><ul><li>x</li></ul><a href='https://example.com'>go</a><a href='javascript:x'>no</a>"})
    p = docx.Document(io.BytesIO(r.data)).paragraphs[0]
    assert p.text == "One bold\n\u2022 x\ngono"
    assert [run.text for run in p.runs if run.bold] == ["bold"]
    assert [link.address for link in p.hyperlinks] == ["https://example.com"]


def test_headers_and_text_boxes():
    d = docx.Document()
    add_field(d.sections[0].header.paragraphs[0], "<wr:out select='/shop/order[2]/who'/>")
    p = d.add_paragraph()
    box = '<w:txbxContent><w:p><w:r><w:t>&lt;wr:out select="/shop/order[1]/who"/&gt;</w:t></w:r></w:p></w:txbxContent>'
    p._p.append(parse_xml(f'<w:r {nsdecls("w")}><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox>{box}</v:textbox></v:shape></w:pict></w:r>'))
    out = docx.Document(io.BytesIO(render(save(d), xml=XML).data))
    assert out.sections[0].header.paragraphs[0].text == "Bob"
    assert "<w:t>Ann" in out.element.xml.replace(' xml:space="preserve"', "")


def test_problems_are_reported():
    with pytest.raises(DocgenError, match="has no </wr:foreach>"):
        render(template([LOOP]), xml=XML)
    with pytest.raises(DocgenError, match="not defined"):
        render(template(["<wr:out select='${missing}'/>"]), xml=XML)
    with pytest.raises(DocgenError, match="was not supplied"):
        Engine({"A": make_source("xml", b"<a/>")}).render(template(["<wr:out select='/a' datasource='B'/>"]))
    with pytest.raises(DocgenError, match="not a Word"):
        Engine().render(b"nope")
    r = render(template(["<wr:out select='/shop/order/who' type='NUMBER'/>"]), xml=XML)
    assert r.issues[0].issue_type == "Type" and lines(r) == ["Ann"]


def test_xml_entities_are_not_expanded(tmp_path):
    secret = tmp_path / "s.txt"
    secret.write_text("secret")
    xml = f"<!DOCTYPE a [<!ENTITY x SYSTEM 'file://{secret}'>]><a>[&x;]</a>"
    assert "secret" not in "".join(lines(render(template(["<wr:out select='/a'/>"]), xml=xml)))

import assert from "node:assert/strict";
import { mkdtempSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { after, test } from "node:test";

import { A, all, allW, C, child, getW, is, isW, parent, R, WP } from "../src/dom.ts";
import { DocgenError, Engine, folderLoader, makeSource } from "../src/index.ts";
import { escape, field, lines, NAMESPACES, open, paragraph, PNG, render, run, template, textOf, type Parts } from "./helpers.ts";

const XML = `<shop><order id="1"><who>Ann</who><total>1234.5</total><day>2026-03-09</day><item>pen</item><item>ink</item></order>
<order id="2"><who>Bob</who><total>-20</total><day>2026-11-30</day><note/></order></shop>`;
const JSON_DATA = '{"orders":[{"id":1,"who":"Ann","total":9.5,"items":[{"n":"pen"},{"n":"ink"}]},{"id":2,"who":"Bob","total":20,"items":[]}],"ok":false}';
const LOOP = "<wr:forEach select='/shop/order' var='o'>";
const END = "</wr:forEach>";
const WHO = "<wr:out select='${o.who}'/>";

const folder = mkdtempSync(join(tmpdir(), "docgen-test-"));
after(() => rmSync(folder, { recursive: true }));

test("out: formats and styles", async () => {
  const t = template([
    ["Total ", "<wr:out select='/shop/order[1]/total' type='NUMBER' format='category:currency;format:$#,##0.00;'/>"],
    ["Day ", "<wr:out select='/shop/order[1]/day' type='DATE' format='category:date;format:MMMM d, yyyy;'/>"],
    ["Neg ", "<wr:out select='/shop/order[2]/total' type='NUMBER' format='format:$#,##0_)~[Red]($#,##0);'/>"],
  ]);
  const r = await render(t, { xml: XML });
  assert.deepEqual(lines(r), ["Total $1,234.50", "Day March 9, 2026", "Neg ($20)"]);
  assert.deepEqual(allW(open(r.data).body, "color").map((c) => getW(c, "val")), ["FF0000"]);
});

const TAG = "<wr:out select='/shop/order[1]/who'/>";
const forms: Record<string, string> = {
  text: run(TAG + "!"),
  split: [TAG.slice(0, 3), TAG.slice(3, 20), TAG.slice(20) + "!"].map(run).join(""),
  control: `<w:sdt><w:sdtPr><w:tag w:val="${escape(TAG)}"/></w:sdtPr><w:sdtContent>${run("[who]")}</w:sdtContent></w:sdt>` + run("!"),
  "smart quotes": run(TAG.replace("'/shop", "\u2018/shop").replace("'/>", "\u2019/>") + "!"),
};
for (const [form, xml] of Object.entries(forms)) {
  test(`tags written as ${form}`, async () => {
    assert.deepEqual(lines(await render(template([{ xml: `<w:p>${run("Hi ")}${xml}</w:p>` }]), { xml: XML })), ["Hi Ann!"]);
  });
}

test("loop inline and across paragraphs", async () => {
  assert.deepEqual(lines(await render(template([["All: ", LOOP, WHO, ";", END, " done"]]), { xml: XML })), ["All: Ann;Bob; done"]);
  assert.deepEqual(lines(await render(template([[LOOP], ["Name ", WHO], ["--"], [END], "end"]), { xml: XML })),
    ["Name Ann", "--", "Name Bob", "--", "end"]);
});

test("loop over table rows with totals", async () => {
  const rows: Parts[][] = [
    ["Who", "Total"], [[LOOP, WHO], ["<wr:out select='${o.total}'/>"]],
    [[END, "Sum"], ["<wr:out select='=SUM(data(\"/shop/order/total\"))'/>"]],
  ];
  assert.deepEqual(lines(await render(template([{ rows }]), { xml: XML })), [[["Who", "Total"], ["Ann", "1234.5"], ["Bob", "-20"], ["Sum", "1214.5"]]]);
  assert.deepEqual(lines(await render(template([{ rows: [[[LOOP, WHO], ["x", END]]] }]), { xml: XML })), [[["Ann", "x"], ["Bob", "x"]]]);
});

test("nested loops that close in the same row", async () => {
  const rows: Parts[][] = [
    [[LOOP, WHO], ""], [["<wr:forEach select='${o.item}' var='i'>", "<wr:out select='${i}'/>"], "."], [[END, END, "Totals"], ""],
  ];
  assert.deepEqual(lines(await render(template([{ rows }]), { xml: XML })), [[["Ann", ""], ["pen", "."], ["ink", "."], ["Bob", ""], ["Totals", ""]]]);
});

test("the row of a closing tag stays blank unless deleteRow is set", async () => {
  assert.deepEqual(lines(await render(template([{ rows: [[[LOOP, WHO]], [[END]]] }]), { xml: XML })), [[["Ann"], ["Bob"], [""]]]);
  assert.deepEqual(lines(await render(template([{ rows: [[[LOOP, WHO]], [["</wr:forEach deleteRow='true'>"]]] }]), { xml: XML })), [[["Ann"], ["Bob"]]]);
});

test("loop around a table repeats the table", async () => {
  const made = lines(await render(template([[LOOP], { rows: [[[WHO]]] }, [END]]), { xml: XML }));
  assert.deepEqual(made.filter((b) => b.length), [[["Ann"]], [["Bob"]]]);
});

test("nested tags that open or close together in a table cell, with their partners outside it", async () => {
  const IF = "<wr:if select='${o.item}'>";
  let t = template([[LOOP], [IF], { rows: [[[WHO, "</wr:if>", END]]] }, "end"]);
  assert.deepEqual(lines(await render(t, { xml: XML })).filter((b) => b.length), [[["Ann"]], "end"]);
  t = template([{ rows: [[[LOOP, IF, WHO]]] }, ["</wr:if>", END], "end"]);
  assert.deepEqual(lines(await render(t, { xml: XML })).filter((b) => b.length), [[["Ann"]], "end"]);
  t = template([[LOOP, IF], { rows: [[[WHO, "<wr:else/>"], ["none", "</wr:if>", END]]] }]);
  assert.doesNotMatch(JSON.stringify(lines(await render(t, { xml: XML }))), /wr:/);
});

test("pairs that overlap in a table are reported", async () => {
  const across = template([["<wr:if select='1'>"], { rows: [[["x", "</wr:if>", LOOP, WHO]]] }, [END]]);
  await assert.rejects(render(across, { xml: XML }), /overlap/);
});

test("a row that ends one condition and begins the next one for the rows below", async () => {
  const rows: Parts[][] = [
    ["Phone", ["123", "<wr:if select='/a/p'>"]], ["Online", ["yes", "</wr:if>", "<wr:if select='/a/q'>"]], ["Email", ["x", "</wr:if>"]], ["Last", "z"],
  ];
  const made = async (xml: string): Promise<unknown> => (lines(await render(template([{ rows }]), { xml }))[0] as string[][]).map((r) => r[0]);
  assert.deepEqual(await made("<a><p/><q/></a>"), ["Phone", "Online", "Email", "Last"]);
  assert.deepEqual(await made("<a><q/></a>"), ["Phone", "Email", "Last"]);
  assert.deepEqual(await made("<a><p/></a>"), ["Phone", "Online", "Last"]);
  assert.deepEqual(await made("<a/>"), ["Phone", "Last"]);
});

test("paths below a record, and escaped quotes", async () => {
  const xml = "<a><i s='T'><k t='x'>1</k><k t='y'>2</k></i><i s='U'/></a>";
  const t = template([["<wr:forEach select='/a/i' var='i'>", "<wr:if select=\"${i}/k[@t='y']\">", "<wr:out select=\"${i./k[@t='y']}\"/>", "<wr:else/>", "none", "</wr:if>",
    "<wr:if select='=${i.@s} = \\'T\\''>", " is T, ", "</wr:if>", END]]);
  assert.deepEqual(lines(await render(t, { xml })), ["2 is T, none"]);
});

test("loop options", async () => {
  let t = template([["<wr:forEach select='/shop/order' var='o' varStatus='s' begin='1'>", "<wr:out select='${s.index}/${s.count}/${s.last}'/>", END]]);
  assert.deepEqual(lines(await render(t, { xml: XML })), ["1/1/true"]);
  t = template([["<wr:forEach select='/shop/order order by who desc' var='o' step='2'>", WHO,
    "+", "<wr:out select='${o[1].who}'/>", "<wr:if select='=${@o[2]}'>", "no", "</wr:if>", END]]);
  assert.deepEqual(lines(await render(t, { xml: XML })), ["Bob+Ann"]);
});

const conditions: [string, string, string][] = [
  ["/shop/order[1]/who", "", "yes"], ["/shop/none", "", "no"], ["=1 = 2", "", "no"], ["0", "", "no"],
  ["/shop/order[2]/note", "", "yes"], ["/shop/order[2]/note", "notEmpty='true'", "no"],
];
for (const [select, extra, expected] of conditions) {
  test(`if ${select} ${extra}`, async () => {
    const t = template([[`<wr:if select='${select}' ${extra}>`], "yes", ["<wr:else/>"], "no", ["</wr:if>"]]);
    assert.deepEqual(lines(await render(t, { xml: XML })), [expected]);
  });
}

test("a false if removes its row", async () => {
  const rows: Parts[][] = [["a", "b"], [["<wr:if select='/shop/none'>", "x"], ["y", "</wr:if>"]], ["c", "d"]];
  assert.deepEqual(lines(await render(template([{ rows }]), { xml: XML })), [[["a", "b"], ["c", "d"]]]);
});

for (const layout of ["paragraphs", "rows"]) {
  for (const [v, expected] of [[1, "one"], [2, "two"], [9, "other"]] as const) {
    test(`switch in ${layout}, value ${v}`, async () => {
      const cells = [
        ["<wr:switch>", "<wr:case select='${v} = 1'/>", "one"], ["<wr:case select='=${v}=2'/>", "two"],
        ["<wr:case defaultCase='true'/>", "other", "</wr:switch>"],
      ];
      const t = template(layout === "paragraphs" ? cells : [{ rows: cells.map((c) => [c]) }]);
      assert.deepEqual(lines(await render(t, { xml: XML, parameters: { v } })), layout === "paragraphs" ? [expected] : [[[expected]]]);
    });
  }
}

test("JSON paths, filters and nested arrays", async () => {
  const t = template([
    ["<wr:forEach select='$.orders[?(@.total > 9)]' var='o'>", WHO, ":",
      "<wr:forEach select='${o.items}' var='i'>", "<wr:out select='${i.n}'/>", ",", END, " ", END],
    ["<wr:query select='$.orders[?(@.id == ${n})]' var='q'/>", '<wr:out select="${q.who}"/>'],
    ["<wr:if select='$.ok'>", "ok", "<wr:else/>", "not ok", "</wr:if>"],
  ]);
  assert.deepEqual(lines(await render(t, { json: JSON_DATA, parameters: { n: 2 } })), ["Ann:pen,ink, Bob: ", "Bob", "not ok"]);
});

test("running total with set", async () => {
  const t = template([["<wr:set select='0' var='sum'/>"], [LOOP, "<wr:set select='=${sum}+${o.total}' var='sum'/>", END], ["Sum ", "<wr:out select='${sum}'/>"]]);
  assert.deepEqual(lines(await render(t, { xml: XML })), ["Sum 1214.5"]);
});

test("disabled tags are ignored", async () => {
  const t = template([["<wr:if select='0' enabled='off'>", "kept", "</wr:if>", "<wr:out select='/shop/order/who' enabled='autotag-only'/>"]]);
  assert.deepEqual(lines(await render(t, { xml: XML })), ["kept"]);
});

test("the default namespace is called def", async () => {
  assert.deepEqual(lines(await render(template([["<wr:out select='/def:a/def:b'/>"]]), { xml: "<a xmlns='urn:x'><b>hit</b></a>" })), ["hit"]);
});

test("values can't change a query", async () => {
  const db = join(folder, "shop.db");
  const connection = new DatabaseSync(db);
  connection.exec("create table t(Name text, n int); insert into t values('Ann',1),('Bob',2);");
  connection.close();
  const DB = await makeSource({ type: "sql", className: "System.Data.SQLite", connectionString: `Data Source=${db}` });
  const sql = async (t: Uint8Array, who: string) => lines(await render(t, { sources: { DB }, parameters: { who } }));
  let t = template([["<wr:forEach select='SELECT * FROM t WHERE Name = ${who}' var='r' datasource='DB'>", "<wr:out select='${r.name}-${r.N}'/>", END, "."]]);
  assert.deepEqual(await sql(t, "Ann"), ["Ann-1."]);
  assert.deepEqual(await sql(t, "x' OR '1'='1"), ["."]);
  t = template([["<wr:out select=\"SELECT count(*) FROM t WHERE Name LIKE '%${who}%' AND n % 2 = 1\" datasource='DB'/>"]]);
  assert.deepEqual(await sql(t, "n"), ["1"]);
  await DB.close?.();
  t = template([["<wr:out select='count(/shop/order[who = ${who}])'/>"]]);
  assert.deepEqual(lines(await render(t, { xml: XML, parameters: { who: "x' or '1'='1" } })), ["0"]);
});

test("a condition colours the cell", async () => {
  const tag = "<wr:out select='${v}' condition='=${v}=1::cellcolor!!c0c0ff::true;;=${v}=2::cellcolor!!ffffa0::true'/>";
  const r = await render(template([{ rows: [[[tag]]] }]), { parameters: { v: 2 } });
  assert.deepEqual(allW(open(r.data).body, "shd").map((s) => getW(s, "fill")), ["FFFFA0"]);
});

const drawing = (inside: string, alt = ""): string =>
  `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="381000" cy="190500"/><wp:docPr id="1" name="x" descr="${escape(alt)}"/>` +
  `<a:graphic><a:graphicData>${inside}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

test("pictures and imports", async () => {
  const guest = template([
    { xml: `<w:p><w:pPr><w:pStyle w:val="Note"/></w:pPr>${run("Item one")}</w:p>` }, ["Child of ", TAG], { xml: drawing('<a:blip r:embed="rId5"/>') },
  ], {
    parts: [
      { id: "rId5", type: "image", name: "media/one.png", contentType: "image/png", data: PNG },
      { id: "rId6", type: "styles", name: "styles.xml", contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
        data: `<w:styles ${NAMESPACES}><w:style w:type="paragraph" w:styleId="Note"><w:name w:val="Note"/></w:style></w:styles>` },
    ],
  });
  writeFileSync(join(folder, "child.docx"), guest);
  writeFileSync(join(folder, "note.txt"), "a note");
  symlinkSync("/etc/hostname", join(folder, "link.txt"));
  const loader = folderLoader(folder);
  const t = template([
    ["<wr:out select='${pic}' type='BITMAP' width='1440'/>"], "before", ["<wr:import select='child.docx'/>"], ["<wr:import select='note.txt'/>", "."],
  ]);
  const r = await render(t, { xml: XML, parameters: { pic: PNG.toString("base64") }, loader });
  assert.deepEqual(lines(r), ["", "before", "Item one", "Child of Ann", "", "a note."]);
  const { pkg, body } = open(r.data);
  const extents = all(body, (el) => is(el, WP, "extent")).map((el) => [el.getAttribute("cx"), el.getAttribute("cy")]);
  assert.deepEqual(extents, [["914400", "457200"], ["381000", "190500"]]);
  for (const blip of all(body, (el) => is(el, A, "blip"))) {
    assert.deepEqual(Buffer.from(pkg.bytes(pkg.target(pkg.main, pkg.rel(pkg.main, blip.getAttributeNS(R, "embed")!)!))), PNG);
  }
  assert.equal(r.imports.length, 2);
  for (const path of ["../secret.txt", "link.txt", "/etc/hostname"]) {
    await assert.rejects(render(template([[`<wr:import select='&apos;${path}'/>`]]), { xml: XML, loader }), /outside/);
  }
});

test("a chart is filled from its tag", async () => {
  const cache = (kind: string): string => `<c:${kind}><c:f>x</c:f></c:${kind}>`;
  const chart = `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:order val="0"/>` +
    `<c:cat>${cache("strRef")}</c:cat><c:val>${cache("numRef")}</c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const tag = "<wr:chart graph0-select='/shop/order' graph0-data0-select='${series.who}' graph0-data1-select='${series.total}'/>";
  const t = template([{ xml: drawing(`<c:chart xmlns:c="${C}" r:id="rId5"/>`, tag) }], {
    parts: [{ id: "rId5", type: "chart", name: "charts/chart1.xml", contentType: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", data: chart }],
  });
  const r = await render(t, { xml: XML });
  assert.deepEqual(r.issues, []);
  const { pkg, body } = open(r.data);
  const ref = all(body, (el) => is(el, C, "chart"))[0]!;
  const made = pkg.xml(pkg.target(pkg.main, pkg.rel(pkg.main, ref.getAttributeNS(R, "id")!)!));
  assert.deepEqual(all(made, (el) => is(el, C, "v") && is(parent(el), C, "pt")).map((v) => v.textContent), ["Ann", "Bob", "1234.5", "-20"]);
});

test("HTML values", async () => {
  const h = "<p>One <b>bold</b></p><ul><li>x</li></ul><a href='https://example.com'>go</a><a href='javascript:x'>no</a>";
  const r = await render(template([["<wr:out select='${h}' type='TEMPLATE'/>"]]), { parameters: { h } });
  assert.deepEqual(lines(r), ["One bold\n\u2022 x\ngono"]);
  const { pkg, body } = open(r.data);
  assert.deepEqual(allW(body, "r").filter((x) => allW(x, "b").length).map(textOf), ["bold"]);
  assert.deepEqual(allW(body, "hyperlink").map((x) => pkg.rel(pkg.main, x.getAttributeNS(R, "id")!)!.getAttribute("Target")), ["https://example.com"]);
});

test("headers and text boxes", async () => {
  const header = `<w:hdr ${NAMESPACES}>${paragraph(["<wr:out select='/shop/order[2]/who'/>"])}</w:hdr>`;
  const box = `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent>${paragraph(["Box ", TAG])}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`;
  const r = await render(template([{ xml: box }], {
    section: '<w:headerReference w:type="default" r:id="rId5"/>',
    parts: [{ id: "rId5", type: "header", name: "header1.xml", contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml", data: header }],
  }), { xml: XML });
  const { pkg, body } = open(r.data);
  assert.equal(textOf(pkg.xml("word/header1.xml")), "Bob");
  assert.equal(textOf(body), "Box Ann");
});

test("the output is clean", async () => {
  const t = template([[LOOP], { xml: `<w:p>${field(WHO)}${run(" ")}</w:p>` }, [END], { rows: [[[LOOP, WHO]], [[END, "x"]]] }]);
  const { pkg, body } = open((await render(t, { xml: XML })).data);
  assert.doesNotMatch(Buffer.from(pkg.bytes(pkg.main)).toString(), /docgen|wr:/);
  for (const cell of allW(body, "tc")) assert.ok(child(cell, "p"));
  assert.ok(isW(body.lastChild, "sectPr"));
});

test("problems are reported", async () => {
  await assert.rejects(render(template([[LOOP]]), { xml: XML }), /has no <\/wr:foreach>/);
  await assert.rejects(render(template([["<wr:out select='${missing}'/>"]]), { xml: XML }), /not defined/);
  const sources = { A: await makeSource({ type: "xml", data: "<a/>" }) };
  await assert.rejects(render(template([["<wr:out select='/a' datasource='B'/>"]]), { sources }), /was not supplied/);
  await assert.rejects(new Engine().render(Buffer.from("nope")), (e) => e instanceof DocgenError && /not a Word/.test(e.message));
  const r = await render(template([["<wr:out select='/shop/order/who' type='NUMBER'/>"]]), { xml: XML });
  assert.equal(r.issues[0]?.type, "Type");
  assert.deepEqual(lines(r), ["Ann"]);
});

test("XML entities don't read files", async () => {
  const secret = join(folder, "secret.txt");
  writeFileSync(secret, "secret");
  const xml = `<!DOCTYPE a [<!ENTITY x SYSTEM 'file://${secret}'>]><a>[&x;]</a>`;
  const text = await render(template([["<wr:out select='/a'/>"]]), { xml }).then((r) => JSON.stringify(lines(r)), String);
  assert.doesNotMatch(text, /secret\b/);
});

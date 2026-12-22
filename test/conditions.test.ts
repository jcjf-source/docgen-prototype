import assert from "node:assert/strict";
import { test } from "node:test";

import { allW, child, children, isW } from "../src/dom.ts";
import { maskedSummary } from "../src/check.ts";
import { checkTemplate } from "../src/index.ts";
import { lines, open, render, template, textOf, type Block, type Extra } from "./helpers.ts";

const SHOP = `<shop><order code="A"><total>0.00</total><gift>true</gift><paid>false</paid><item kind="x">Pen</item><note/></order>
  <order code="B"><total>12.5</total><gift>false</gift><paid>true</paid><item kind="y">Cup</item><item kind="x">Tea</item></order></shop>`;

/** What each order shows for a condition: Y or N. */
async function answers(select: string): Promise<string> {
  const t = template([["<wr:forEach select='/shop/order' var='o'>", `<wr:if select="${select}">`, "Y", "<wr:else/>", "N", "</wr:if>", "</wr:forEach>"]]);
  assert.deepEqual((await checkTemplate(t)).problems, [], select);
  const result = await render(t, { xml: SHOP });
  assert.deepEqual(result.issues, []);
  return (lines(result)[0] as string);
}

test("conditions with a test after a variable, or written as XPath", async () => {
  const expected: Record<string, string> = {
    "${o.total}[. != 0]": "NY",
    "${o.gift}[. = 'true']": "YN",
    "${o.gift}[. = 'false']": "NY",
    "${o}[paid='true']": "NY",
    "${o}[paid='false']": "YN",
    "${o.@code}[. = 'B']": "NY",
    "${o}/item[@kind='y']": "NY",
    "${o}/item = 'Tea'": "NY",
    "${o}/total > 5 and ${o}/item = 'Cup'": "NY",
    "${o.item}[2]": "NY",
    // a path asks whether something is there, whatever it says, and a variable alone asks for its value
    "${o.paid}[1]": "YY",
    "${o}/paid": "YY",
    "./gift": "YY",
    "/shop/order[1]/paid": "YY",
    "/shop/order[3]/paid": "NN",
    "${o.paid}": "NY",
    "${o}[total > 5]/item[@kind='x']": "NY",
    "count(${o}/item) = 2": "NY",
    "count(${o.item}) > 1 or ${o.gift} = 'true'": "YY",
    "string-length(${o.item}) = 3 and not(${o.note})": "NY",
    "(string-length(/shop/order[1]/total) = 4) and (string-length(/shop/order[@code='B']/total) = 4)": "YY",
    "string-length(/shop/none) != 0 and string-length(/shop/order[total=0]/total) != 0": "NN",
    "/shop/order[2]/paid = 'true' and ${o.@code} = 'A'": "YN",
    "/${o}[paid = 'true']": "NY",
    "not(/${o}/paid = 'true')": "YN",
    // relative to the record of the loop
    "./item[@kind='y']": "NY",
    "string-length(./item[1]) = 3 and ./total > 5": "NY",
    "../order[1]/gift = 'true' and ./paid = 'true'": "NY",
    // equations work as before
    "${o.total} > 5 and ${o.gift} = 'false'": "NY",
    "=LEN(${o.total}) = 4": "YY",
  };
  for (const [select, answer] of Object.entries(expected)) assert.equal(await answers(select), answer, select);
});

test("a test after a variable in switch, forEach and out", async () => {
  const t = template([[
    "<wr:forEach select='/shop/order' var='o'>",
    "<wr:switch>", "<wr:case select=\"${o}[paid='true']\"/>", "paid ", "<wr:case select=\"${o}[paid='false']\"/>", "open ", "</wr:switch>",
    "<wr:forEach select=\"${o.item}[@kind='x']\" var='i'>", "<wr:out select='${i}'/>", "</wr:forEach>", " ",
    "<wr:out select=\"${o.total}[. > 5]\"/>", " <wr:out select='${o.total}[EUR]'/>;", "</wr:forEach>",
  ]]);
  assert.deepEqual((await checkTemplate(t)).problems, []);
  assert.deepEqual(lines(await render(t, { xml: SHOP })), ["open Pen  0.00[EUR];paid Tea 12.5 12.5[EUR];"]);
});

test("a lone name in a condition is reported, because it would find nothing", async () => {
  for (const select of ["approved", "status = 'x' and /shop/order", "contains(status, 'x') = 1"]) {
    const { problems } = await checkTemplate(template([[`<wr:if select="${select}">`, "x", "</wr:if>"]]));
    assert.equal(problems.length, 1, select);
  }
});

// ---- breaks

/** For each section: how it starts, whether it numbers pages from the start, and its paragraphs. */
async function sections(blocks: Block[], extra?: Extra): Promise<[string, string, string[]][]> {
  const t = template(blocks, extra);
  assert.deepEqual((await checkTemplate(t)).problems, []);
  const result = await render(t, { xml: SHOP });
  assert.deepEqual(result.issues, []);
  const out: [string, string, string[]][] = [];
  let texts: string[] = [];
  for (const block of children(open(result.data).body)) {
    if (!isW(block, "sectPr")) texts.push(textOf(block));
    const settings = isW(block, "sectPr") ? block : allW(block, "sectPr")[0];
    if (!settings) continue;
    const value = (name: string, key: string): string => child(settings, name)?.getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", key) ?? "";
    assert.equal(value("pgSz", "w"), "11906");
    out.push([value("type", "val"), value("pgNumType", "start"), texts]);
    texts = [];
  }
  return out;
}

const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgNumType w:start="1"/>';
const LOOP = (kind: string): string => `<wr:forEach select='/shop/order' var='o' break='${kind}'>`;

test("each record starts a section on the next odd or even page", async () => {
  const body: Block[] = ["Order", ["<wr:out select='${o.@code}'/>"], ["</wr:forEach>"], "End"];
  assert.deepEqual(await sections([[LOOP("odd")], ...body], { section: PAGE }), [["", "1", ["Order", "A"]], ["oddPage", "", ["Order", "B", "End"]]]);
  assert.deepEqual(await sections(["Letter", [LOOP("even")], ...body], { section: PAGE }), [
    ["", "1", ["Letter"]], ["evenPage", "", ["Order", "A"]], ["evenPage", "", ["Order", "B", "End"]],
  ]);
  // The break is at the tag, also when that is after text, a table or a section of the template's own.
  assert.deepEqual(await sections([["Letter", LOOP("page"), "Order"], ...body.slice(1)], { section: PAGE }), [
    ["", "1", ["Letter"]], ["nextPage", "", ["Order", "A"]], ["nextPage", "", ["Order", "B", "End"]],
  ]);
  const own: Block = { xml: `<w:p><w:pPr><w:sectPr>${PAGE}</w:sectPr></w:pPr><w:r><w:t>Cover</w:t></w:r></w:p>` };
  assert.deepEqual(await sections([own, { rows: [["T"]] }, [LOOP("odd")], ...body], { section: PAGE }), [
    ["", "1", ["Cover"]], ["", "1", ["T", ""]], ["oddPage", "", ["Order", "A"]], ["oddPage", "", ["Order", "B", "End"]],
  ]);
});

test("a break inside one paragraph is a page break, and in a table it is reported", async () => {
  const inline = await render(template([[LOOP("odd"), "x", "</wr:forEach>"]]), { xml: SHOP });
  assert.deepEqual(lines(inline), ["x\nx"]);
  assert.match(inline.issues[0]!.message, /output as a page break/);
  const rows = template([{ rows: [[LOOP("odd") , "a"], ["b", "</wr:forEach>"]] }]);
  assert.match((await checkTemplate(rows)).problems[0]!.message, /left out/);
  assert.match((await render(rows, { xml: SHOP })).issues[0]!.message, /left out/);
});

test("relative paths start at the record of the innermost loop", async () => {
  const t = template([[
    "<wr:forEach select='/shop/order' var='o'>", "<wr:out select='./@code'/>", ":", "<wr:forEach select='./item' var='i'>", "<wr:out select='../@code'/>",
    "<wr:out select='./@kind'/>", " ", "</wr:forEach>", "<wr:out select='./total' type='NUMBER' format='category:number;format:0.0;'/>",
    "<wr:out select='=DATA(\"./gift\")'/>", "<wr:out select='/shop/order[1]/@code'/>", ";", "</wr:forEach>",
  ]]);
  assert.deepEqual((await checkTemplate(t)).problems, []);
  assert.deepEqual(lines(await render(t, { xml: SHOP })), ["A:Ax 0.0trueA;B:By Bx 12.5falseA;"]);
});

test("format patterns without 'format:'", async () => {
  const cases = [
    ["type='NUMBER' format='###,##0.00'", "1234.5", "1,234.50"], ["format='#,##0.00;(#,##0.00)'", "-5", "(5.00)"], ["type='NUMBER' format='£#,##0'", "1234.4", "£1,234"],
    ["type='DATE' format='dd/MM/yyyy HH:mm'", "2024-03-05T09:07:00", "05/03/2024 09:07"], ["format='d MMMM yyyy'", "2024-03-05", "5 March 2024"],
  ];
  for (const [format, value, shown] of cases) {
    assert.deepEqual(lines(await render(template([[`<wr:out select='/a' ${format}/>`]]), { xml: `<a>${value}</a>` })), [shown], format);
  }
});

test("the styles of select that templates use most", async () => {
  const xml = `<p><h><id>7</id></h><as><a t="main"><k>q1</k><v>No</v><e/><d desc="First">1</d></a><a t="side"><k>q2</k><v>0</v><d desc="Second">2</d></a></as></p>`;
  const each = async (select: string): Promise<string> => {
    const tag = select.startsWith("if ") ? [`<wr:if ${select.slice(3)}>`, "Y", "<wr:else/>", "N", "</wr:if>"] : [`<wr:out ${select}/>`];
    const t = template([["<wr:forEach select='//as' var='r'>", "<wr:forEach select='./a' var='n'>", ...tag, ";", "</wr:forEach>", "</wr:forEach>"]]);
    assert.deepEqual((await checkTemplate(t)).problems, [], select);
    return (lines(await render(t, { xml }))[0] as string);
  };
  const expected: Record<string, string> = {
    "select='${n.v}'": "No;0;", "select='./v'": "No;0;", "select='${n}/v'": "No;0;", "select='/p/h/id'": "7;7;", "select='//h/id'": "7;7;", "select='${n.d/@desc}'": "First;Second;",
    "select='${n.v}' nickname='Jo\u2019s value'": "No;0;", "select='//as/a[k='q2']/v' nickname='x'": "0;0;", "select=\"${r}/a[k = 'q2']/v\"": "0;0;", "select=\"../a[k='q1']/v\"": "No;No;",
    "select=\"//as/a[@*[local-name()='t']='side']/d/@desc\"": "Second;Second;",
    "if select='./v' notEmpty='true'": "YY", "if select='./e' notEmpty='true'": "NN", "if select='./e'": "YN", "if select='/p/none' notEmpty='true'": "NN",
    "if select=\"//as/a[k='q2']/v\" notEmpty='true'": "YY", "if select='${n}/v=&quot;No&quot;'": "YN", "if select='${n}/v=&quot;No&quot; or ${n}/v=&quot;0&quot;'": "YY",
    "if select=\"//id='7'\"": "YY", "if select=\"${n.v}[. = '0']\"": "NY", "if select='${n}[@*[local-name()=&quot;t&quot;]=&quot;main&quot;]'": "YN", "if select=\"${r}/a[k='q9']/v\"": "NN",
    "if select=\"/p/as/a[(k != 'q1') and (k != 'q2')]\"": "NN", "if select=\"${n}[${n.d/@desc} = 'First']\"": "YN",
  };
  for (const [select, shown] of Object.entries(expected)) assert.equal(await each(select), select.startsWith("if ") ? shown.replace(/./g, "$&;") : shown, select);
});

test("tags with quotes that aren't escaped, and tags that can't be read", async () => {
  const t = template([["<wr:forEach select='/shop/order[@code='A' and gift = 'true']' nickname='Jo's' var='o'>", "<wr:out select='${o}/item' nickname=\u2018it\u2019s\u2019/>", "</wr:forEach>"]]);
  assert.deepEqual((await checkTemplate(t)).problems, []);
  assert.deepEqual(lines(await render(t, { xml: SHOP })), ["Pen"]);

  const broken = template([["a", "<wr:out select='/secret = \"x' 5>"]]);
  const checked = await checkTemplate(broken);
  assert.match(checked.problems[0]!.message, /can't be read, so it stays in the document: <wr:out/);
  assert.match((await render(broken, { xml: SHOP })).issues[0]!.message, /can't be read/);
  const short = maskedSummary([checked]);
  assert.match(short, /<wr:out select='\/x = "x' x>/);
  assert.doesNotMatch(short, /secret/);
});

test("a condition over a part of a table, or of a row", async () => {
  const [yes, no, fi] = ["<wr:if select='/shop'>", "<wr:if select='/shop/none'>", "</wr:if>"];
  const shown = async (...blocks: Block[]): Promise<unknown> => {
    assert.deepEqual((await checkTemplate(template(blocks))).problems, []);
    return lines(await render(template(blocks), { xml: SHOP })).map((l) => (typeof l === "string" ? l : l.map((r) => r.join("|"))));
  };
  const around = (first: string, second: string): Block[] => [["Intro", first], "Text", { rows: [["a", "1"], [["b", fi], "2"], ["c", ["3", second]], ["d", "4"]] }, "More", [fi, "End"]];
  assert.deepEqual(await shown(...around(yes, yes)), ["Intro", "Text", ["a|1", "b|2", "c|3", "d|4"], "More", "End"]);
  assert.deepEqual(await shown(...around(no, yes)), ["Intro", ["|2", "c|3", "d|4"], "More", "End"]);
  assert.deepEqual(await shown(...around(yes, no)), ["Intro", "Text", ["a|1", "b|2", "c|3"], "End"]);
  assert.deepEqual(await shown({ rows: [["Name", [no, "5"], [fi, "6"]], [[no, "x"], ["y", fi], ""]] }), [["Name||6"]]);
});

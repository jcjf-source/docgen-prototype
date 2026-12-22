import assert from "node:assert/strict";
import { test } from "node:test";

import { PDFDocument } from "@cantoo/pdf-lib";

import { allW, getW, W14 } from "../src/dom.ts";
import { checkTemplate, convert, fullOutline, maskedReport, metrics } from "../src/index.ts";
import { escape, lines, open, render, run, template, textOf, type Block, type Parts } from "./helpers.ts";

const DATA = JSON.stringify({
  Customer: { "First Name": "Ann", surname: "Lee", since: "2026-03-09", address: { city: "Leeds" } },
  total: 1234.5, vip: true, closed: false, status: null, notes: [],
  lines: [{ product: "Pen", qty: 2 }, { product: "Ink", qty: 1 }],
});

/** A field as Word writes it, with one run for each piece. */
const field = (code: string, shown = "«old»", data = ""): string =>
  [`<w:fldChar w:fldCharType="begin">${data}</w:fldChar>`, `<w:instrText xml:space="preserve"> ${escape(code)} </w:instrText>`,
    '<w:fldChar w:fldCharType="separate"/>', `<w:t>${shown}</w:t>`, '<w:fldChar w:fldCharType="end"/>'].map((x) => `<w:r>${x}</w:r>`).join("");
const p = (...inside: string[]): Block => ({ xml: `<w:p>${inside.join("")}</w:p>` });
const control = (name: string, content: string, props = ""): string =>
  `<w:sdt><w:sdtPr><w:alias w:val="${name}"/>${props}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const check = async (blocks: Block[], expected: unknown, issues: RegExp[] = []): Promise<void> => {
  const r = await render(template(blocks), { json: DATA });
  assert.deepEqual(lines(r), expected);
  assert.equal(r.issues.length, issues.length, JSON.stringify(r.issues));
  issues.forEach((pattern, i) => assert.match(r.issues[i]!.message, pattern));
};

test("merge fields, with their switches", () => check([
  p(run("Dear "), field("MERGEFIELD First_Name \\* MERGEFORMAT"), run(" "), field('MERGEFIELD "Customer.Surname" \\* Upper')),
  p(`<w:fldSimple w:instr=" MERGEFIELD city \\b &quot;of &quot; ">${run("«city»")}</w:fldSimple>`),
  p(field('MERGEFIELD since \\@ "d MMMM yyyy"'), run(", "), field("MERGEFIELD Total \\# #,##0.00")),
], ["Dear Ann LEE", "of Leeds", "9 March 2026, 1,234.50"]));

test("placeholders, also when Word split them", () => check([
  "{{first name}} <<Surname>> «CITY» ${total}", p(run("{{cus"), run("tomer.sur"), run("name}}!")), "{{status}}.",
], ["Ann Lee Leeds 1234.5", "Lee!", "."]));

test("blanks without data stay as they were and are reported", () => check([
  "{{nope}} {{Customer}}", p(field("MERGEFIELD Missing")),
], ["{{nope}} {{Customer}}", "«old»"], [/nothing named 'nope'/, /group of values/, /nothing named 'Missing'/]));

test("repeated table rows and sections", async () => {
  const rows: Parts[][] = [["Product", "Qty"], ["{{#lines}}{{product}}", "{{qty}}{{/lines}}"], ["Total", "{{total}}"]];
  const table = [["Product", "Qty"], ["Pen", "2"], ["Ink", "1"], ["Total", "1234.5"]];
  await check([{ rows }], [table]);
  const cell = (inside: string): string => `<w:tc><w:p>${inside}</w:p></w:tc>`;
  const merge = `<w:tbl><w:tr>${cell(field("MERGEFIELD TableStart:Lines") + field("MERGEFIELD product"))}${cell(field("MERGEFIELD qty") + field("MERGEFIELD TableEnd:Lines"))}</w:tr></w:tbl>`;
  await check([{ xml: merge }], [table.slice(1, 3)]);
  await check(["{{#each lines}}", "{{product}} for {{first name}}", "{{/each}}", "end"], ["Pen for Ann", "Ink for Ann", "end"]);
});

test("conditions", () => check([
  "{{#vip}}VIP{{/vip}}{{#if closed}}closed{{else}}open{{/if}}{{^notes}} no notes{{/notes}}{{#unless vip}}x{{/unless}}",
], ["VIPopen no notes"]));

test("lists in XML may be wrapped", async () => {
  const xml = "<o><items><item code='a'>pen</item><item code='b'>ink</item></items></o>";
  assert.deepEqual(lines(await render(template(["{{#items}}{{code}}={{.}};{{/items}}"]), { xml })), ["a=pen;b=ink;"]);
});

test("a name that is in two places is not guessed", async () => {
  const json = '{"buyer":{"name":"A"},"seller":{"name":"B"}}';
  const r = await render(template(["{{name}} {{seller.name}}"]), { json });
  assert.deepEqual(lines(r), ["{{name}} B"]);
  assert.match(r.issues[0]!.message, /more than one place.*buyer\.name, seller\.name/);
});

test("content controls", async () => {
  const w14 = `xmlns:w14="${W14}"`;
  const r = await render(template([
    p(run("Name: "), control("Surname", run("Click here"), '<w:showingPlcHdr/><w:dataBinding w:xpath="/x"/>')),
    { xml: control("City", `<w:p>${run("Click here")}</w:p>`) },
    p(control("VIP", run("\u2610"), `<w14:checkbox ${w14}><w14:checked w14:val="0"/></w14:checkbox>`)),
    p(control("since", run("date"), '<w:date><w:dateFormat w:val="dd/MM/yyyy"/></w:date>')),
    p(control("Product", run("pick"), '<w:dropDownList><w:listItem w:displayText="Red" w:value="r"/></w:dropDownList>')),
    p(control("Not in the data", run("Click here"))),
  ]), { json: DATA, parameters: { product: "blue" } });
  assert.deepEqual(lines(r), ["Name: Lee", "Leeds", "\u2612", "09/03/2026", "pick", "Click here"]);
  assert.deepEqual(r.issues.map((i) => i.type), ["Type", "NodeDoesNotExist"]);
  const { body } = open(r.data);
  assert.equal(allW(body, "sdt").length, 6);
  assert.equal(allW(body, "dataBinding", "showingPlcHdr").length, 0);
});

test("content controls in a Windward template are left alone", async () => {
  const t = template([["<wr:out select='$.total'/>"], p(control("Surname", run("Click here")))]);
  const r = await render(t, { json: DATA });
  assert.deepEqual([lines(r), r.issues], [["1234.5", "Click here"], []]);
});

test("form fields", async () => {
  const form = (name: string, inside: string): string => `<w:ffData><w:name w:val="${name}"/>${inside}</w:ffData>`;
  const r = await render(template([
    p(field("FORMTEXT", "     ", form("Surname", "<w:textInput/>"))),
    p(field("FORMCHECKBOX", "", form("vip", "<w:checkBox><w:default w:val=\"0\"/></w:checkBox>"))),
    p(field("FORMDROPDOWN", "", form("city", '<w:ddList><w:listEntry w:val="York"/><w:listEntry w:val="Leeds"/></w:ddList>'))),
  ]), { json: DATA });
  const { body } = open(r.data);
  assert.equal(textOf(body), "Lee");
  assert.deepEqual([...allW(body, "checked"), ...allW(body, "result")].map((el) => getW(el, "val")), ["1", "1"]);
  assert.equal(allW(body, "fldChar").length, 9);
});

test("a merge field inside an IF field is reported", async () => {
  const nested = field("IF X", "shown").replace("IF X ", `IF </w:instrText></w:r>${field("MERGEFIELD Surname")}<w:r><w:instrText> = 1 `);
  const r = await render(template([p(nested)]), { json: DATA });
  assert.match(r.issues[0]!.message, /inside another Word field/);
});

test("a template without blanks says so", async () => {
  const r = await render(template(["Hello"]), { json: DATA });
  assert.deepEqual(lines(r), ["Hello"]);
  assert.match(r.issues[0]!.message, /nothing was filled in/);
});

test("the blanks and tags of a template are listed", async () => {
  const t = template(["Hello {{#lines}}{{product}}{{/lines}}", p(field("MERGEFIELD Surname"))]);
  assert.deepEqual((await metrics(t)).blanks, ["lines", "product", "Surname"]);
  const checked = await checkTemplate(t);
  assert.deepEqual(checked.problems, []);
  assert.equal(fullOutline(checked), "body: ... {{#lines}} {{product}} {{/lines}}\nbody: MERGEFIELD Surname");
  const report = maskedReport([{ file: "x", ...checked }], "0");
  assert.match(report, /<wr:blank name="n1">/);
  assert.doesNotMatch(report, /product|surname|lines/i);
});

async function form(): Promise<Uint8Array> {
  const pdf = await PDFDocument.create();
  const page = pdf.addPage();
  const f = pdf.getForm();
  f.createTextField("form1[0].Surname[0]").addToPage(page, { y: 700 });
  f.createTextField("city").addToPage(page, { y: 600 });
  f.createTextField("missing").addToPage(page, { y: 500 });
  f.createCheckBox("vip").addToPage(page, { y: 400 });
  const colour = f.createDropdown("colour");
  colour.addOptions(["Red", "Blue"]);
  colour.addToPage(page, { y: 300 });
  const size = f.createRadioGroup("size");
  size.addOptionToPage("Small", page, { y: 200 });
  size.addOptionToPage("Large", page, { y: 100 });
  return pdf.save();
}

test("PDF forms", async () => {
  const t = await form();
  assert.equal((await metrics(t)).blanks.length, 6);
  const checked = await checkTemplate(t);
  assert.deepEqual([checked.problems.length, checked.outline.length], [0, 6]);
  const r = await render(t, { json: DATA, parameters: { colour: "blue", size: "large", city: "\u0141\u00f3d\u017a" } });
  const f = (await PDFDocument.load(r.data)).getForm();
  assert.equal(f.getTextField("form1[0].Surname[0]").getText(), "Lee");
  assert.equal(f.getTextField("city").getText(), "\u0141\u00f3d\u017a");
  assert.equal(f.getTextField("missing").getText(), undefined);
  assert.ok(f.getCheckBox("vip").isChecked());
  assert.deepEqual(f.getDropdown("colour").getSelected(), ["Blue"]);
  assert.equal(f.getRadioGroup("size").getSelected(), "Large");
  assert.deepEqual(r.issues.map((i) => i.tag), ["city", "missing"]);
  assert.equal((await convert(r.data, "pdf")).data!.length, r.data.length);
  await assert.rejects(convert(r.data, "docx"), /can only be made into pdf/);
  const empty = await PDFDocument.create();
  empty.addPage();
  const flat = await empty.save();
  const same = await render(flat, { json: DATA });
  assert.deepEqual(same.data, flat);
  assert.match(same.issues[0]!.message, /no form fields to fill, so it was copied/);
  assert.deepEqual((await checkTemplate(flat)).problems, []);
});

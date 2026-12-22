import assert from "node:assert/strict";
import { test } from "node:test";

import { checkTemplate, maskedReport } from "../src/index.ts";
import { lines, render, template, type Block, type Parts } from "./helpers.ts";

const IF = (select: string): string => `<wr:if select="${select}">`;
const EACH = (select: string, name: string): string => `<wr:forEach select="${select}" var='${name}'>`;
const OUT = (select: string): string => `<wr:out select="${select}"/>`;
const FI = "</wr:if>";
const DONE = "</wr:forEach>";
const ELSE = "<wr:else/>";

/**
 * A long form as people build them over the years: conditions that open in one cell and close in another row, a last
 * cell that closes one condition and opens the next, blocks around whole tables, and loops around a signature box.
 */
const masked = (path: string): Parts => [
  IF(`=SUBSTRING(\${c.${path}}, 0, 1) = '1'`), "***", OUT(`=SUBSTRING(\${c.${path}}, 4, 8)`), FI,
  IF(`=SUBSTRING(\${c.${path}}, 0, 1) != '1'`), "****", OUT(`=SUBSTRING(\${c.${path}}, 4, 8)`), FI,
];
const FORM: Block[] = [
  "Welcome", [IF("/club/member[kind = 'TEAM']")],
  { rows: [
    ["Team", OUT("/club/member[kind='TEAM']/name")],
    [[IF("/club/member[kind='TEAM']/code != ''"), "Code"], OUT("/club/member[kind='TEAM']/code")],
    [[FI, IF("/club/member[kind='TEAM']"), IF("/club/member[@*[local-name()='type']='captain']"), "Captains"],
      [EACH("/club/member[@*[local-name()='type']='captain']", "m"), OUT("${m.name}"), ";", DONE]],
    [[FI, FI, "Number"], [IF("/club/member/number"), OUT("/club/member/number"), ELSE, "Not given", FI]],
    ["Phone", [OUT("/club/phone"), IF("/club/online")]],
    ["Online", ["<wr:switch>", `<wr:case select="/club/online = 'Y'"/>`, "Yes", `<wr:case select="/club/online = 'N'"/>`, "No", "</wr:switch>", FI, IF("/club/email")]],
    ["Email", [OUT("/club/email"), FI]],
    [[IF("/club/card"), "Cards"], [EACH("/club/card", "c"), "Card ", ...masked("digits"), " ", DONE]],
    [[FI, "End"], "."],
  ] },
  [ELSE],
  { rows: [
    [[EACH("/club/member[kind = 'PAIR']", "m"), "Pair"], OUT("${m.name}")],
    [[DONE, EACH("/club/member[(kind = 'ONE') or (kind = 'TWO')]", "m"), "Name"], [OUT("${m.title}"), " ", OUT("${m.name}")]],
    [[IF("${m.number} != ''"), "Number"], OUT("${m.number}")],
    [[FI, "Born"], ["<wr:out select='${m.born}' type='DATE' format='category:date;format:dd/MM/yyyy;'/>"]],
    [[DONE, "End"], "."],
  ] },
  [FI], "Charges",
  { rows: [[[IF("/club/member"), IF("not(/club/closed)"), EACH("/club/member", "m"), "Signature"], ""], ["Name", OUT("${m.name}")]] },
  [DONE, ELSE], "Closed", [FI, FI], "The end",
];

test("a form with conditions across cells, rows and tables", async () => {
  const checked = await checkTemplate(template(FORM));
  assert.deepEqual([checked.problems, checked.parameters], [[], []]);

  const team = `<club xmlns:i="urn:i"><member i:type="captain"><kind>TEAM</kind><name>Reds</name><code/></member><phone>123</phone><online>N</online>
    <card><digits>12345678</digits></card><card><digits>98765432</digits></card></club>`;
  assert.deepEqual(lines(await render(template(FORM), { xml: team })).filter((l) => l !== ""), [
    "Welcome",
    [["Team", "Reds"], ["Captains", "Reds;"], ["Number", "Not given"], ["Phone", "123"], ["Online", "No"], ["Cards", "Card ***5678 Card ****5432 "], ["End", "."]],
    "Charges", [["Signature", ""], ["Name", "Reds"]], "The end",
  ]);

  const people = `<club><member><kind>ONE</kind><title>Dr</title><name>Ann</name><number>7</number><born>1990-02-01</born></member>
    <member><kind>TWO</kind><title>Mx</title><name>Bo</name><number/><born>1991-03-02</born></member><closed/></club>`;
  assert.deepEqual(lines(await render(template(FORM), { xml: people })).filter((l) => l !== ""), [
    "Welcome", [["Name", "Dr Ann"], ["Number", "7"], ["Born", "01/02/1990"], ["Name", "Mx Bo"], ["Born", "02/03/1991"], ["End", "."]],
    "Charges", "Closed", "The end",
  ]);
});

test("what doesn't work is found in every branch", async () => {
  const t = template([
    [IF("/a"), OUT("=NOPE(1)"), ELSE, OUT("upper-case(/a)"), FI], ["<wr:out select='/a' type='PDF'/>", "<wr:gauge select='1'/>"],
    [OUT("/a[")], [OUT("${limit}")],
  ]);
  const { problems, parameters } = await checkTemplate(t);
  const expected = [/function NOPE is not supported/, /XPath function upper-case is not supported/, /type PDF/, /wr:gauge> is not supported/, /can't be read/];
  assert.equal(problems.length, expected.length, JSON.stringify(problems));
  expected.forEach((pattern, i) => assert.match(problems[i]!.message, pattern));
  assert.deepEqual(parameters, ["limit"]);
  assert.match((await checkTemplate(template([[IF("/a")]]))).problems[0]!.message, /has no <\/wr:if>/);
  assert.match((await checkTemplate(Buffer.from("nope"))).problems[0]!.message, /not a Word/);
});

test("the report to share has no names, wording or data", async () => {
  const t = template([
    "Secret wording", ["<wr:out select='/Secret/@secret[. = \"Secret Ltd\"]' nickname='Secret' datasource='SECRET' format='format:0 \"secret\" secret;'/>"],
    [IF("$.secret['it''s secret'] = 'secret'"), OUT("'Dear secret ${secret.name}"), OUT("Secret text"), OUT("=SECRETS(${secret}, 'secret', 1234567)"), FI],
    [IF("=SUM(${secret.x['secret']}, 'sec'ret"), FI], [OUT("SELECT secret FROM secret")], [EACH("//secret[", "secret"), DONE, OUT("${secret secret}")],
    ["<wr:import select='C:\\secret\\file.docx' secret='secret'/>", "<wr:foreach select='/x' begin='secret'>", DONE], [EACH("/secret", "s")],
  ]);
  const checked = await checkTemplate(t);
  assert.ok(checked.problems.length);
  const whole = template([[OUT("=1 + 'secret' secret")], [OUT("/secret[")], [OUT("$.secret['x' secret")], ["<wr:chart select='secret'/>"]]);
  const report = maskedReport([{ file: "Secret.docx", ...checked }, { file: "secret2.docx", ...(await checkTemplate(whole)) }], "0");
  assert.doesNotMatch(report.replaceAll("SECRETS(", ""), /secret|ltd|dear|wording|1234567/i);
  assert.match(report, /SECRETS\(\$\{n\d+\}, 'x', 999\)/);
  assert.match(report, /has no <\/wr:foreach>/);
});

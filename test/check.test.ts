import assert from "node:assert/strict";
import { test } from "node:test";

import { maskedSummary } from "../src/check.ts";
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
  assert.doesNotMatch(report.replaceAll("SECRETS(", ""), /secret|ltd|dear|1234567/i);
  assert.match(report, /SECRETS\(\$\{n\d+\}, 'x', 999\)/);
  assert.match(report, /has no <\/wr:foreach>/);
  assert.doesNotMatch(maskedSummary([checked, await checkTemplate(whole)]).replaceAll("SECRETS(", ""), /secret|ltd|dear|1234567/i);
});

const SPLIT = "<shop><o>1</o><o>2</o></shop>";
const [LOOP, NO] = [EACH("/shop/o", "o"), IF("/shop/none")];
const table = async (...rows: Parts[][]): Promise<unknown> => {
  const t = template([{ rows }]);
  assert.deepEqual((await checkTemplate(t)).problems, []);
  return lines(await render(t, { xml: SPLIT }))[0];
};

test("a row that a condition and a loop share", async () => {
  const yes = IF("/shop");
  const [middle, end]: Parts[][] = [[["c", FI], [LOOP, OUT("${o}")]], ["d", ["e", DONE]]];
  const looped = [["c", "1"], ["d", "e"], ["c", "2"], ["d", "e"]];
  assert.deepEqual(await table([[yes, "a"], "b"], middle!, end!), [["a", "b"], ...looped]);
  assert.deepEqual(await table([[NO, "a"], "b"], middle!, end!), [["", "1"], ["d", "e"], ["", "2"], ["d", "e"]]);
  assert.deepEqual(await table([[NO, "a"], "b"], [ELSE, "k"], middle!, end!), [["", "k"], ...looped]);
  // the other way round: the loop ends where the condition begins
  const loop: Parts[] = [[LOOP, OUT("${o}")], "b"];
  const after: Parts[][] = [["d", ["e", FI]], ["z", "y"]];
  assert.deepEqual(await table(loop, [["c", DONE], [yes, "m"]], ...after), [["1", "b"], ["c", "m"], ["2", "b"], ["c", "m"], ["d", "e"], ["z", "y"]]);
  assert.deepEqual(await table(loop, [["c", DONE], [NO, "m"]], ...after), [["1", "b"], ["c", ""], ["2", "b"], ["c", ""], ["z", "y"]]);
  // two conditions
  assert.deepEqual(await table([[yes, "a"], "b"], [["c", FI], [NO, "m"]], ...after), [["a", "b"], ["c", ""], ["z", "y"]]);
  assert.deepEqual(await table([[NO, "a"], "b"], [["c", FI], [NO, "m"]], ...after), [["z", "y"]]);
});

test("closing tags in the wrong order, with nothing or something between them", async () => {
  const same = template([[LOOP, IF("${o} = 2"), OUT("${o}")], ["x"], [DONE, FI], "end"]);
  assert.deepEqual((await checkTemplate(same)).problems, []);
  assert.deepEqual(lines(await render(same, { xml: SPLIT })), ["2", "x", "end"]);

  const { problems: [problem] } = await checkTemplate(template(["Before", [LOOP, IF("/shop"), "Secret"], ["x", DONE], ["More", FI], "After"]));
  assert.match(problem!.message, /<\/wr:forEach> doesn't match: expected <\/wr:if> for <wr:if/);
  assert.deepEqual(problem!.layout!.map((o) => o.place), ["body", "body", "body"]);
  const short = maskedSummary([{ problems: [problem!], outline: [], datasources: [], parameters: [] }]);
  assert.match(short, /^ {3}1 {2}<\/wr:foreach> doesn't match: expected <\/wr:if> for <wr:if select="\/n1">\n/);
  assert.match(short, /\n {6}body: \.\.\. <\/wr:foreach>\n {6}body: \.\.\. <\/wr:if>$/);
});

test("a row in which one branch ends and the next begins", async () => {
  const yes = IF("/shop");
  const rows = (first: string, second: string): Parts[][] => [
    ["Head", "h"], [[first, second, LOOP, OUT("./n")], ["-", OUT("./k")]], ["", ""], [[DONE, ELSE, "None"], "n"], [[FI, ELSE, "Closed"], "c"], [FI, ""], ["End", "e"],
  ];
  const data = "<shop><o><n>1</n><k>a</k></o><o><n>2</n><k>b</k></o></shop>";
  const shown = async (first: string, second: string): Promise<unknown> => {
    const t = template([{ rows: rows(first, second) }]);
    assert.deepEqual((await checkTemplate(t)).problems, []);
    const result = await render(t, { xml: data });
    assert.deepEqual(result.issues, []);
    return (lines(result)[0] as string[][]).filter((r) => r.join("") !== "").map((r) => r.join("|"));
  };
  assert.deepEqual(await shown(yes, yes), ["Head|h", "1|-a", "2|-b", "End|e"]);
  assert.deepEqual(await shown(yes, NO), ["Head|h", "None|n", "End|e"]);
  assert.deepEqual(await shown(NO, yes), ["Head|h", "Closed|c", "End|e"]);
  // content of both branches in one row
  assert.deepEqual(await table([[yes, "a"], "b"], [["c", ELSE, "x"], "y"], [["z", FI], "."]), [["a", "b"], ["c", ""], ["", "."]]);
  assert.deepEqual(await table([[NO, "a"], "b"], [["c", ELSE, "x"], "y"], [["z", FI], "."]), [["x", "y"], ["z", "."]]);
});

test("a condition that begins at the end of a table is about what follows it", async () => {
  const shown = async (first: string, second: string): Promise<unknown> => {
    const t = template([
      [first], { rows: [["Head"], [[LOOP, IF("${o}/n = 1 or ${o}/n = 2"), OUT("${o}/n")]], [[FI, DONE, FI, second]]] }, "Note", [FI], "End",
      [IF("/shop")], { rows: [[[FI, second, "a"]], ["b"]] }, [FI],
    ]);
    assert.deepEqual((await checkTemplate(t)).problems, []);
    return lines(await render(t, { xml: "<shop><o><n>1</n></o><o><n>2</n></o><o><n>3</n></o></shop>" })).map((l) => (typeof l === "string" ? l : l.map((r) => r.join("|")).filter(Boolean)));
  };
  assert.deepEqual(await shown(IF("/shop"), IF("/shop")), [["Head", "1", "2"], "Note", "End", ["a", "b"]]);
  assert.deepEqual(await shown(NO, IF("/shop")), ["Note", "End", ["a", "b"]]);
  assert.deepEqual(await shown(IF("/shop"), NO), [["Head", "1", "2"], "End"]);
});

test("the layout around the first tag that doesn't match", async () => {
  const good: Block[] = [["Fine", IF("/shop")], ["x", FI]];
  const { problems: [problem] } = await checkTemplate(template([...good, [LOOP, "a"], ...good, ["b", IF("/shop")], ["c", DONE], ["d", FI]]));
  const summary = maskedSummary([{ problems: [problem!], outline: [], datasources: [], parameters: [] }]);
  assert.deepEqual(summary.split("\n").slice(1).map((l) => l.trim().replace(/ (select|var)="[^"]*"/g, "")), [
    "body: ... </wr:if>", "body: <wr:foreach> ...", "body: ... <wr:if>", "body: ... </wr:if>", "body: ... <wr:if>", "body: ... </wr:foreach>", "body: ... </wr:if>",
  ]);
});

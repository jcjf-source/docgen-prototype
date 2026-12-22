import assert from "node:assert/strict";
import { test } from "node:test";

import { formatDate, formatNumber, makeDate } from "../src/formats.ts";
import { Formula, FormulaError } from "../src/formula.ts";

const VALUES: Record<string, unknown[]> = { a: ["2"], b: [3], none: [], list: [1, 2, 3], d: ["2026-01-31"] };

const evaluate = (text: string): Promise<unknown> =>
  new Formula(text, { resolve: async (ref) => VALUES[ref]!, data: async () => [], totals: new Map() }).evaluate();

const equations: [string, unknown][] = [
  ["1+2*3", 7], ["(1+2)*3", 9], ["-2^2", -4], ["${a}+${b}", 5], ["${a} = 2", true], ["${a} <> '2'", false],
  ['IF(${a}>1, "big", 1/0)', "big"], ["IFERROR(1/0, 'x')", "x"], ["SUM(${list}, 4)", 10], ["SUM(${none})", 0],
  ["AVERAGE(${list})", 2], ["ROUND(2.345, 2)", 2.35], ["'a' & 1", "a1"], ["NOT(true) || ${a} = 2 && 1 < 2", true],
  ["1 = 1 and 2 = 3", false], ["50%", 0.5], ["LEFT('hello', 2)", "he"], ["PROPER('ann lee')", "Ann Lee"],
  ["TEXT(1234.5, '$#,##0.00')", "$1,234.50"], ["DATEDIF('2025-01-15', ${d}, 'm')", 12], ["YEAR(${d})", 2026],
  ["NUMBERTOWORD(1205)", "one thousand two hundred five"], ['${a} = "02"', true], ["MAX({1, 5, 3})", 5],
];
for (const [text, expected] of equations) {
  test(`equation ${text}`, async () => assert.equal(await evaluate(text), expected));
}

for (const text of ["1+", "NOPE(1)", "(1", "1 2", "1/0", "'x'+1"]) {
  test(`bad equation ${text}`, () => assert.rejects(evaluate(text), FormulaError));
}

const numbers: [number, string, string][] = [
  [1234.5, "$#,##0", "$1,235"], [0, "$#,##0", "$0"], [-5, "0.0", "-5.0"], [0.256, "0%", "26%"], [7.5, "#,##0.00\\%", "7.50%"],
  [-1234, "$#,##0_);[Red]($#,##0)", "($1,234)"], [1_500_000, '0.0,,"M"', "1.5M"], [5, "000", "005"], [1.5, "0.##", "1.5"],
  [3, "0.##", "3"], [1.005, "0.00", "1.01"], [-0.001, "0.00", "0.00"], [12, "[$\u20ac-407]#,##0", "\u20ac12"],
];
for (const [value, pattern, expected] of numbers) {
  test(`number ${value} as ${pattern}`, () => assert.equal(formatNumber(value, pattern).text, expected));
}

const dates: [string, string][] = [
  ["m/d/yyyy", "3/9/2026"], ["MM/dd/yy", "03/09/26"], ["h:mm AM/PM", "2:05 PM"], ["HH:mm:ss", "14:05:07"],
  ["[$-409]MMMM d, yyyy;@", "March 9, 2026"], ["ddd d mmm", "Mon 9 Mar"], ["yyyy-mm-dd hh:mm", "2026-03-09 14:05"],
];
for (const [pattern, expected] of dates) {
  test(`date as ${pattern}`, () => assert.equal(formatDate(makeDate(2026, 3, 9, 14, 5, 7), pattern), expected));
}

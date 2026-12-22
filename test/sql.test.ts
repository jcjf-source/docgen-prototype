/**
 * Runs against real databases when these hold a connection string, for example 'Host=localhost;Username=...':
 * DOCGEN_TEST_POSTGRES, DOCGEN_TEST_MYSQL, DOCGEN_TEST_SQLSERVER. Only selects without tables are used.
 */
import assert from "node:assert/strict";
import { after, test } from "node:test";

import { makeSource, type Source } from "../src/index.ts";
import { lines, render, template } from "./helpers.ts";

const databases: [string, string, string][] = [
  ["Npgsql", "DOCGEN_TEST_POSTGRES", "CAST('2026-03-09 14:05:07' AS timestamp)"],
  ["MySql.Data.MySqlClient", "DOCGEN_TEST_MYSQL", "CAST('2026-03-09 14:05:07' AS datetime)"],
  ["System.Data.SqlClient", "DOCGEN_TEST_SQLSERVER", "CAST('2026-03-09T14:05:07' AS datetime2)"],
];

for (const [className, variable, day] of databases) {
  const connectionString = process.env[variable];
  const options = { skip: connectionString ? false : `${variable} is not set` };
  let source: Source | undefined;
  const DB = async (): Promise<Source> => (source ??= await makeSource({ type: "sql", className, connectionString }));
  after(() => source?.close?.());
  const people = "(SELECT 1 AS id, 'Ann' AS name UNION ALL SELECT 2, 'Bob' UNION ALL SELECT 3, 'Cy') p";
  const names = async (where: string, parameters: Record<string, unknown>): Promise<unknown> => {
    const t = template([[`<wr:forEach select="SELECT * FROM ${people} WHERE ${where} ORDER BY id" var='p' datasource='DB'>`, "<wr:out select='${p.Name}'/>", " ", "</wr:forEach>", "."]]);
    return lines(await render(t, { sources: { DB: await DB() }, parameters }))[0];
  };

  test(`${className}: values are bound`, options, async () => {
    assert.equal(await names("id = ${v}", { v: 2 }), "Bob .");
    assert.equal(await names("id >= ${v} AND name <> ${n}", { v: 1, n: "Bob" }), "Ann Cy .");
    assert.equal(await names("name = '${v}'", { v: "Ann" }), "Ann .");
    assert.equal(await names("name LIKE '%${v}%'", { v: "n" }), "Ann .");
    for (const v of ["x' OR '1'='1", "\\' OR 1=1 -- "]) {
      assert.equal(await names("name = ${v}", { v }), ".");
      assert.equal(await names("name = '${v}'", { v }), ".");
    }
  });

  test(`${className}: types`, options, async () => {
    const t = template([
      [`<wr:query select="SELECT CAST(1234.50 AS decimal(10,2)) AS amount, ${day} AS day, 9007199254740993 AS big, NULL AS nothing" var='r' datasource='DB'/>`],
      ["<wr:out select='${r.amount}' type='NUMBER' format='format:#,##0.00;'/>"], ["<wr:out select='${r.day}' type='DATE' format='format:yyyy-MM-dd HH:mm;'/>"],
      ["<wr:out select='${r.big}'/>"], ["<wr:out select='${r.nothing}' default='none'/>"],
    ]);
    assert.deepEqual(lines(await render(t, { sources: { DB: await DB() } })), ["1,234.50", "2026-03-09 14:05", "9007199254740993", "none"]);
  });

  test(`${className}: a bad query is reported`, options, async () => {
    await assert.rejects(render(template([["<wr:out select='SELECT nope FROM nowhere' datasource='DB'/>"]]), { sources: { DB: await DB() } }), /SQL error in/);
  });
}

import assert from "node:assert/strict";
import { once } from "node:events";
import type { AddressInfo } from "node:net";
import { after, before, test } from "node:test";
import { spawnSync } from "node:child_process";

import { makeServer } from "../src/index.ts";
import { lines, template } from "./helpers.ts";

const b64 = (data: string | Uint8Array): string => Buffer.from(data as Uint8Array).toString("base64");
const logged: string[] = [];
const server = makeServer({ maxBody: 200_000, log: (line) => logged.push(line) });
let base = "";
before(async () => {
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  base = `http://127.0.0.1:${(server.address() as AddressInfo).port}/v2`;
});
after(() => server.close());

const TEMPLATE = template([["<wr:out select='/a/b' datasource='D'/>", " ", "<wr:out select='=${n}+1'/>"]]);
const request = {
  Data: b64(TEMPLATE), OutputFormat: "docx", Tag: "mine",
  Datasources: [{ Name: "D", Type: "xml", Data: b64("<a><b>hello</b></a>") }],
  Parameters: [{ Name: "n", WrappedValue: { ParamType: "integer", RawValue: "4" } }],
};

const get = (path: string, init?: RequestInit): Promise<Response> => fetch(base + path, { redirect: "manual", ...init });
const post = (path: string, body: unknown): Promise<Response> =>
  get(path, { method: "POST", body: JSON.stringify(body), headers: { "Content-Type": "application/json" } });
const start = async (kind: string, change = {}): Promise<string> => {
  const answer = await post("/" + kind, { ...request, ...change });
  assert.equal(answer.status, 202);
  return ((await answer.json()) as { Guid: string }).Guid;
};

async function wait(kind: string, guid: string): Promise<number> {
  for (let i = 0; i < 600; i++) {
    const { status } = await get(`/${kind}/${guid}/status`);
    if (status === 302 || status === 500) return status;
    await new Promise((done) => setTimeout(done, 50));
  }
  throw new Error("the job did not finish");
}

test("document life cycle", async () => {
  const guid = await start("document");
  assert.equal(await wait("document", guid), 302);
  const doc = (await (await get(`/document/${guid}`)).json()) as { Tag: string; Data: string };
  assert.equal(doc.Tag, "mine");
  const data = Buffer.from(doc.Data, "base64");
  assert.deepEqual(lines({ data }), ["hello 5"]);
  assert.deepEqual(Buffer.from(await (await get(`/document/${guid}/file`)).arrayBuffer()), data);
  assert.ok(!("Data" in ((await (await get(`/document/${guid}/meta`)).json()) as object)));
  assert.equal((await get(`/document/${guid}`, { method: "DELETE" })).status, 200);
  assert.equal((await get(`/document/${guid}`)).status, 404);
});

test("a request that starts with a byte order mark, as Windward's .NET client sends", async () => {
  const answer = await get("/document", { method: "POST", body: "\ufeff" + JSON.stringify(request), headers: { "Content-Type": "application/json" } });
  assert.equal(answer.status, 202);
  assert.equal(await wait("document", ((await answer.json()) as { Guid: string }).Guid), 302);
});

const noOffice = spawnSync("soffice", ["--version"]).error ? "needs LibreOffice" : false;
test("PDF output", { skip: noOffice }, async () => {
  const guid = await start("document", { OutputFormat: "pdf" });
  assert.equal(await wait("document", guid), 302);
  assert.match(await (await get(`/document/${guid}/file`)).text(), /^%PDF/);
});

test("metrics and tag tree", async () => {
  let guid = await start("metrics");
  assert.equal(await wait("metrics", guid), 302);
  const body = (await (await get(`/metrics/${guid}`)).json()) as { Datasources: string[]; Vars: string[] };
  assert.deepEqual([body.Datasources, body.Vars], [["D"], ["n"]]);
  guid = await start("tagtree");
  assert.equal(await wait("tagtree", guid), 302);
  const { Xml } = (await (await get(`/tagtree/${guid}`)).json()) as { Xml: string };
  assert.match(Buffer.from(Xml, "base64").toString(), /\/a\/b/);
});

test("XML requests", async () => {
  const body = `<Template><Data>${request.Data}</Data><OutputFormat>docx</OutputFormat><Datasources><Datasource><Name>D</Name>` +
    `<Type>xml</Type><Data>${request.Datasources[0]!.Data}</Data></Datasource></Datasources><Parameters><Parameter>` +
    "<Name>n</Name><Value>4</Value></Parameter></Parameters></Template>";
  const answer = await get("/document", { method: "POST", body, headers: { "Content-Type": "application/xml", Accept: "application/xml" } });
  assert.equal(answer.status, 202);
  const guid = /<Guid>(.*)<\/Guid>/.exec(await answer.text())![1]!;
  assert.equal(await wait("document", guid), 302);
});

const errors: [string, object, RegExp][] = [
  ["a file while files are off", { Data: null, Uri: "/etc/passwd" }, /turned off/],
  ["no template", { Data: null }, /no template/],
  ["SQL while it is off", { Datasources: [{ Name: "D", Type: "sql", ConnectionString: "x" }] }, /turned off/],
  ["an unknown data source type", { Datasources: [{ Name: "D", Type: "odata" }] }, /not supported/],
  ["an unknown output format", { OutputFormat: "xlsx" }, /not supported/],
];
for (const [name, change, message] of errors) {
  test(`error for ${name}`, async () => {
    const guid = await start("document", change);
    assert.equal(await wait("document", guid), 500);
    assert.match(((await (await get(`/document/${guid}`)).json()) as { Message: string }).Message, message);
  });
}

test("the log follows each job and holds no data", async () => {
  const good = await start("document");
  await wait("document", good);
  const bad = await start("document", { OutputFormat: "x\nlsx" });
  await wait("document", bad);
  await get(`/document/${bad}`);
  await get("/document/nope");
  const of = (id: string) => logged.filter((line) => line.includes(id));
  assert.equal(of(good).length, 2);
  assert.match(of(good)[0]!, /received: docx, \d+ KB, 1 data source$/);
  assert.match(of(good)[1]!, /done in [\d.]+ s.*: \d+ KB$/);
  assert.equal(of(bad).length, 2);
  assert.match(of(bad)[1]!, /failed in .*not supported/);
  assert.match(of("nope")[0]!, /^refused GET \/v2\/document\/nope: there is no document/);
  assert.ok(!logged.some((line) => line.includes("hello") || line.includes("\n")));
});

test("bad requests", async () => {
  assert.equal((await get("/document", { method: "POST", body: "{" })).status, 500);
  assert.equal((await get("/document/nope")).status, 404);
  assert.equal((await get("/version")).status, 200);
  assert.equal((await post("/document", { Data: "x".repeat(300_000) })).status, 413);
});

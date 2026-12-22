#!/usr/bin/env -S node --disable-warning=ExperimentalWarning
/** Command line: docgen render ..., docgen inspect ... and docgen serve ... */
import { readFile, writeFile } from "node:fs/promises";
import { dirname, extname, resolve } from "node:path";
import { parseArgs } from "node:util";

import { convert, FORMATS } from "./convert.ts";
import { makeSource, type Source } from "./datasources.ts";
import { Engine } from "./engine.ts";
import { DocgenError, errorMessage } from "./errors.ts";
import { folderLoader } from "./files.ts";
import { metrics } from "./inspect.ts";
import { makeServer } from "./server.ts";

const HELP = `Generate documents from Word templates

docgen render TEMPLATE -o OUTPUT [options]    merge one template with data
  -o, --output FILE       the ending sets the format: ${FORMATS.join(", ")}
  -d, --data NAME=FILE    an .xml or .json file, with the data source name the template uses
      --sql "NAME=PROVIDER|CONNECTION STRING"
  -p, --param NAME=VALUE
      --files FOLDER      folder that import tags may read (default: the template's folder)

docgen inspect TEMPLATE                       list the data sources and parameters a template needs

docgen serve [options]                        run the web API
      --host ADDRESS      default: 127.0.0.1, this computer only
      --port NUMBER       default: 8080
      --files FOLDER      folder that requests and import tags may read (default: none)
      --allow-sql         let requests connect to databases
`;

function pair(text: string): [string, string] {
  const at = text.indexOf("=");
  if (at < 0) throw new DocgenError(`'${text}' must look like NAME=VALUE`);
  return [text.slice(0, at), text.slice(at + 1)];
}

function onlyTemplate(positionals: string[]): string {
  if (positionals.length !== 1) throw new DocgenError("give one template");
  return positionals[0]!;
}

async function render(args: string[]): Promise<void> {
  const many = { type: "string", multiple: true, default: [] as string[] } as const;
  const { values, positionals } = parseArgs({
    args, allowPositionals: true,
    options: { output: { type: "string", short: "o" }, data: { ...many, short: "d" }, sql: many, param: { ...many, short: "p" }, files: { type: "string" } },
  });
  const template = onlyTemplate(positionals);
  const output = values.output ?? "";
  const format = extname(output).slice(1).toLowerCase();
  if (!FORMATS.includes(format)) throw new DocgenError(`give an output file (-o) that ends in one of: ${FORMATS.join(", ")}`);
  const sources: Record<string, Source> = {};
  try {
    for (const item of values.data) {
      const [name, file] = item.includes("=") ? pair(item) : ["", item];
      sources[name] = await makeSource({ type: extname(file).slice(1), data: await readFile(file) });
    }
    for (const item of values.sql) {
      const [name, rest] = pair(item);
      const at = rest.indexOf("|");
      if (at < 0) throw new DocgenError("--sql must look like NAME=PROVIDER|CONNECTION STRING");
      sources[name] = await makeSource({ type: "sql", className: rest.slice(0, at), connectionString: rest.slice(at + 1) });
    }
    const engine = new Engine({
      sources, parameters: Object.fromEntries(values.param.map(pair)), loader: folderLoader(values.files ?? dirname(resolve(template))),
    });
    const result = await engine.render(await readFile(template));
    const { data, pages = [] } = await convert(result.data, format);
    if (data) await writeFile(output, data);
    const stem = output.slice(0, -extname(output).length);
    for (const [i, page] of pages.entries()) await writeFile(`${stem}-${i + 1}.${format}`, page);
    for (const issue of result.issues) console.error(`warning: ${issue.message}\n  in ${issue.tag}`);
  } finally {
    await Promise.allSettled(Object.values(sources).map((s) => s.close?.()));
  }
}

async function inspect(args: string[]): Promise<void> {
  const { positionals } = parseArgs({ args, allowPositionals: true });
  const info = metrics(await readFile(onlyTemplate(positionals)));
  console.log("data sources:", info.datasources.map((d) => `'${d}'`).join(", ") || "none named");
  console.log("parameters:  ", info.parameters.join(", ") || "none");
}

function serve(args: string[]): void {
  const { values } = parseArgs({
    args,
    options: {
      host: { type: "string", default: "127.0.0.1" }, port: { type: "string", default: "8080" },
      files: { type: "string" }, "allow-sql": { type: "boolean", default: false },
    },
  });
  const server = makeServer({ files: values.files, allowSql: values["allow-sql"] });
  server.on("error", (error) => {
    console.error(`error: ${error.message}`);
    process.exit(1);
  });
  server.listen(Number(values.port), values.host, () => console.log(`listening on http://${values.host}:${values.port}/v2/`));
  // As the first process in a container, Node would otherwise ignore 'docker stop'.
  for (const signal of ["SIGINT", "SIGTERM"]) process.on(signal, () => process.exit(0));
}

const commands: Record<string, (args: string[]) => void | Promise<void>> = { render, inspect, serve };
const [name = "", ...args] = process.argv.slice(2);
try {
  if (Object.hasOwn(commands, name) && !args.includes("--help") && !args.includes("-h")) await commands[name]!(args);
  else {
    console.log(HELP);
    if (name && !["--help", "-h", "help"].includes(name) && !Object.hasOwn(commands, name)) process.exitCode = 1;
  }
} catch (error) {
  console.error(`error: ${errorMessage(error)}`);
  process.exitCode = 1;
}

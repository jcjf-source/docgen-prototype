#!/usr/bin/env -S node --disable-warning=ExperimentalWarning
/** Command line: docgen render ..., docgen inspect ..., docgen check ... and docgen serve ... */
import { readdir, readFile, stat, writeFile } from "node:fs/promises";
import { basename, dirname, extname, join, resolve } from "node:path";
import { parseArgs } from "node:util";

import { checkTemplate, fullOutline, maskedReport, maskedSummary, type CheckedFile } from "./check.ts";
import { convert, FORMATS } from "./convert.ts";
import { makeSource, type Source } from "./datasources.ts";
import { Engine } from "./engine.ts";
import { DocgenError, errorMessage } from "./errors.ts";
import { folderLoader } from "./files.ts";
import { metrics } from "./inspect.ts";
import { makeServer } from "./server.ts";
import { VERSION } from "./version.ts";

const HELP = `Generate documents from Word templates

docgen render TEMPLATE -o OUTPUT [options]    merge one Word template or PDF form with data
  -o, --output FILE       the ending sets the format: ${FORMATS.join(", ")}
  -d, --data NAME=FILE    an .xml or .json file, with the data source name the template uses
      --sql "NAME=PROVIDER|CONNECTION STRING"
  -p, --param NAME=VALUE
      --files FOLDER      folder that import tags may read (default: the template's folder)

docgen inspect TEMPLATE                       list the data sources, parameters and blanks a template has
      --tags              show every tag in full, and where it is

docgen check FOLDER_OR_TEMPLATE...            say which templates will work, without data and without a network
      --report FILE       also write a report without file names, wording, field names or data

docgen serve [options]                        run the web API
      --host ADDRESS      default: 127.0.0.1, this computer only
      --port NUMBER       default: 8080
      --files FOLDER      folder that requests and import tags may read (default: none)
      --allow-sql         let requests connect to databases
      --verbose           log every request, not only documents and errors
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
  const { values, positionals } = parseArgs({ args, allowPositionals: true, options: { tags: { type: "boolean" } } });
  const template = await readFile(onlyTemplate(positionals));
  if (values.tags) return console.log(fullOutline(await checkTemplate(template)) || "no tags were found");
  const info = await metrics(template);
  console.log("data sources:", info.datasources.map((d) => `'${d}'`).join(", ") || "none named");
  console.log("parameters:  ", info.parameters.join(", ") || "none");
  console.log("blanks:      ", info.blanks.join(", ") || "none");
}

const TEMPLATES = [".docx", ".dotx", ".docm", ".dotm", ".pdf"];
const OTHER_TEMPLATES = [".doc", ".dot", ".rtf", ".xls", ".xlsx", ".xlsm", ".pptx", ".pptm", ".html", ".htm"];

/** The files in a folder and the folders below it. */
async function filesIn(path: string): Promise<string[]> {
  if (!(await stat(path)).isDirectory()) return [path];
  const entries = await readdir(path, { withFileTypes: true, recursive: true });
  // Names that start with ~$ are Word's own notes about open files.
  return entries.filter((e) => e.isFile() && !e.name.startsWith("~$")).map((e) => join(e.parentPath, e.name)).sort();
}

async function check(args: string[]): Promise<void> {
  const { values, positionals } = parseArgs({ args, allowPositionals: true, options: { report: { type: "string" } } });
  if (!positionals.length) throw new DocgenError("give a folder or templates to check");
  const all = (await Promise.all(positionals.map(filesIn))).flat();
  const files = all.filter((f) => TEMPLATES.includes(extname(f).toLowerCase()));
  const others = all.filter((f) => OTHER_TEMPLATES.includes(extname(f).toLowerCase()));
  const checked: CheckedFile[] = [];
  for (const file of files) {
    const result = { file, ...(await checkTemplate(await readFile(file))) };
    checked.push(result);
    const count = result.outline.flatMap((o) => o.tags).filter(Boolean).length;
    const verdict = result.problems.length ? "PROBLEM" : count ? "OK     " : "NOTHING";
    console.log(`${verdict} ${file} (${count} ${extname(file).toLowerCase() === ".pdf" ? "fields" : "tags"})`);
    if (result.datasources.length) console.log(`          data sources: ${result.datasources.join(", ")}`);
    if (result.parameters.length) console.log(`          parameters: ${result.parameters.join(", ")}`);
    for (const p of result.problems) console.log(`        - ${p.message}${p.tag ? `\n          in ${p.tag}` : ""}`);
  }
  const bad = checked.filter((f) => f.problems.length).length;
  console.log(`\n${files.length} templates checked: ${files.length - bad} without problems, ${bad} with problems.`);
  if (others.length) console.log(`Not checked, because they aren't Word .docx files or PDFs: ${others.map((f) => basename(f)).join(", ")}`);
  if (values.report) {
    const kinds = [...new Set(others.map((f) => extname(f).toLowerCase()))].join(", ");
    await writeFile(values.report, maskedReport(checked, VERSION) + (others.length ? `\nNot checked: ${others.length} other files (${kinds})\n` : ""));
    if (bad) console.log(`\nThe problems in short, without names and wording, with the number of templates that have each:\n${maskedSummary(checked)}\n`);
    console.log(`Report without names and wording: ${values.report}. Please read it before you share it.`);
  }
}

function serve(args: string[]): void {
  const { values } = parseArgs({
    args,
    options: {
      host: { type: "string", default: "127.0.0.1" }, port: { type: "string", default: "8080" },
      files: { type: "string" }, "allow-sql": { type: "boolean", default: false },
      verbose: { type: "boolean", default: false },
    },
  });
  const log = (line: string): void => console.log(`${new Date().toISOString()} ${line}`);
  const server = makeServer({ files: values.files, allowSql: values["allow-sql"], log, logRequests: values.verbose });
  server.on("error", (error) => {
    console.error(`error: ${error.message}`);
    process.exit(1);
  });
  server.listen(Number(values.port), values.host, () => log(`docgen ${VERSION} listening on http://${values.host}:${values.port}/v2/`));
  // As the first process in a container, Node would otherwise ignore 'docker stop'.
  for (const signal of ["SIGINT", "SIGTERM"]) process.on(signal, () => process.exit(0));
}

const commands: Record<string, (args: string[]) => void | Promise<void>> = { render, inspect, check, serve };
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

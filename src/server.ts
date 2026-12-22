/** HTTP server with the addresses of Windward's RESTful engine, version 2. */
import { randomUUID } from "node:crypto";
import { createServer, type IncomingMessage, type Server, type ServerResponse } from "node:http";

import { children, parseXml, type Element } from "./dom.ts";
import { DocgenError, errorMessage } from "./errors.ts";
import { folderLoader } from "./files.ts";
import { metrics, tagTree } from "./inspect.ts";
import { isPdf } from "./pdf.ts";
import { generate, templateBytes, type TemplateRequest } from "./service.ts";
import { VERSION } from "./version.ts";

const API_VERSION = "2.0.0.1";
const NAMES = { document: "Document", metrics: "Metrics", tagtree: "TagTree" } as const;
type Kind = keyof typeof NAMES;
const MIME: Record<string, string> = {
  pdf: "application/pdf", rtf: "application/rtf", html: "text/html", txt: "text/plain",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
};
const ROUTE = /^\/v2\/(document|metrics|tagtree)(?:\/([\w-]{1,36})(?:\/(status|meta|file))?)?\/?$/;
const LISTS = new Set(["Datasources", "Parameters", "Properties", "Datasets"]);
const LIST_ITEMS: Record<string, string> = { Errors: "Issue", Pages: "Page", ImportInfo: "ImportMetrics" };

/** The API answers a status question with these HTTP codes. */
const WAITING = 202;
const RUNNING = 201;
const DONE = 302;
const FAILED = 500;

export interface ServerOptions {
  /** Folder that requests and import tags may read. Without it no file is read. */
  files?: string;
  allowSql?: boolean;
  maxBody?: number;
  workers?: number;
  keepSeconds?: number;
  /** Gets one line for each job that arrives, finishes or fails, and each request that is refused. */
  log?: (line: string) => void;
  /** Also log every request, such as each question about a job's status. */
  logRequests?: boolean;
}

type Log = (line: string) => void;
const seconds = (ms: number): string => `${(ms / 1000).toFixed(1)} s`;
const kilobytes = (bytes: number): string => `${Math.ceil(bytes / 1024)} KB`;
const count = (n: number, noun: string): string => `${n} ${noun}${n === 1 ? "" : "s"}`;

interface Job {
  kind: Kind;
  format: string;
  status: number;
  finished: number;
  body?: Record<string, unknown>;
  file?: Uint8Array;
  error?: unknown;
}
type Made = Pick<Job, "body" | "file"> & { /** What to log about the result. */ summary?: string; warnings?: string[] };

/** Work in progress and finished results, held in memory until deleted or expired. */
class Jobs {
  private readonly jobs = new Map<string, Job>();
  private readonly queue: (() => Promise<void>)[] = [];
  private readonly workers: number;
  private readonly keep: number;
  private readonly log: Log;
  private active = 0;

  constructor(workers: number, keepSeconds: number, log: Log) {
    this.log = log;
    this.workers = workers;
    this.keep = keepSeconds * 1000;
  }

  start(kind: Kind, format: string, work: () => Promise<Made>, about: string): string {
    for (const [id, job] of this.jobs) if (job.finished && Date.now() - job.finished > this.keep) this.jobs.delete(id);
    if (this.jobs.size >= 1000) throw new DocgenError("too many jobs are waiting; try again later");
    const id = randomUUID();
    const job: Job = { kind, format, status: WAITING, finished: 0 };
    this.jobs.set(id, job);
    this.log(`${kind} ${id} received: ${about}`);
    const received = Date.now();
    this.queue.push(async () => {
      job.status = RUNNING;
      const started = Date.now();
      const waited = started - received >= 100 ? ` after waiting ${seconds(started - received)}` : "";
      const took = () => `in ${seconds(Date.now() - started)}${waited}`;
      try {
        const { body, file, summary, warnings = [] } = await work();
        Object.assign(job, { body, file });
        job.status = DONE;
        this.log(`${kind} ${id} done ${took()}${summary ? `: ${summary}` : ""}`);
        for (const warning of warnings) this.log(`${kind} ${id} warning: ${warning}`);
      } catch (error) {
        this.log(`${kind} ${id} failed ${took()}: ${errorMessage(error)}`);
        if (!(error instanceof DocgenError)) console.error(`job ${id} failed`, error);
        job.error = error;
        job.status = FAILED;
      }
      job.finished = Date.now();
    });
    setImmediate(() => void this.next());
    return id;
  }

  private async next(): Promise<void> {
    if (this.active >= this.workers) return;
    const work = this.queue.shift();
    if (!work) return;
    this.active += 1;
    await work();
    this.active -= 1;
    setImmediate(() => void this.next());
  }

  get(kind: Kind, id: string): Job | undefined {
    const job = this.jobs.get(id);
    return job?.kind === kind ? job : undefined;
  }

  delete(kind: Kind, id: string): boolean {
    return this.get(kind, id) !== undefined && this.jobs.delete(id);
  }
}

/** Read an XML request. Lists are elements such as <Datasources> with one child for each item. */
function fromXml(el: Element): unknown {
  const inside = children(el);
  if (LISTS.has(el.localName!)) return inside.map(fromXml);
  if (inside.length) return Object.fromEntries(inside.map((c) => [c.localName!, fromXml(c)]));
  return el.getAttributeNS("http://www.w3.org/2001/XMLSchema-instance", "nil") === "true" ? null : el.textContent;
}

function toXml(name: string, value: unknown): string {
  if (value === null || value === undefined) return "";
  if (Array.isArray(value)) return `<${name}>${value.map((v) => toXml(LIST_ITEMS[name] ?? "string", v)).join("")}</${name}>`;
  if (typeof value === "object") return `<${name}>${Object.entries(value).map(([k, v]) => toXml(k, v)).join("")}</${name}>`;
  return `<${name}>${String(value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")}</${name}>`;
}

const base64 = (data: Uint8Array): string => Buffer.from(data.buffer, data.byteOffset, data.byteLength).toString("base64");

export function makeServer(options: ServerOptions = {}): Server {
  const loader = folderLoader(options.files);
  const maxBody = options.maxBody ?? 100 * 1024 * 1024;
  // One line for each entry, whatever a message holds.
  const log: Log = (line) => options.log?.(line.replace(/[\x00-\x1f\x7f-\x9f\u2028\u2029]+/g, " "));
  const jobs = new Jobs(options.workers ?? 2, options.keepSeconds ?? 3600, log);

  async function document(request: TemplateRequest): Promise<Made> {
    const made = await generate(request, { loader, allowSql: options.allowSql ?? false });
    const size = made.data?.length ?? (made.pages ?? []).reduce((sum, page) => sum + page.length, 0);
    return {
      summary: [made.pageCount ? count(made.pageCount, "page") : "", kilobytes(size)].filter(Boolean).join(", "),
      warnings: made.issues.map((i) => i.message),
      file: made.data,
      body: {
        Data: made.data ? base64(made.data) : null,
        Pages: made.pages?.map(base64) ?? null,
        NumberOfPages: made.pageCount ?? 0,
        Tag: request.Tag ?? null,
        ImportInfo: String(request.TrackImports).toLowerCase() === "true"
          ? made.imports.map((i) => ({ Type: i.type, Tag: i.tag, Filename: i.filename, Children: [] })) : [],
        Errors: Number(request.TrackErrors ?? 0)
          ? made.issues.map((i) => ({ Message: i.message, IsError: false, IsWarning: true, IssueType: i.type, Tag: i.tag })) : [],
      },
    };
  }

  async function describe(kind: Kind, request: TemplateRequest): Promise<Pick<Job, "body">> {
    const template = await templateBytes(request, loader);
    const Tag = request.Tag ?? null;
    if (kind === "tagtree") return { body: { Tag, Xml: base64(tagTree(template)) } };
    const { datasources, parameters, blanks } = await metrics(template);
    return { body: { TemplateType: isPdf(template) ? "pdf" : "docx", Datasources: datasources, Vars: [...new Set([...parameters, ...blanks])], Tag } };
  }

  async function handle(req: IncomingMessage, res: ServerResponse): Promise<void> {
    const path = (req.url ?? "").split("?")[0]!;
    if (options.logRequests) res.on("finish", () => log(`${req.method} ${path} ${res.statusCode}`));
    const send = (status: number, name = "", body?: unknown): void => {
      const accept = req.headers.accept ?? "";
      const xml = accept.includes("xml") && !accept.includes("json");
      const text = body === undefined ? "" : xml ? `<?xml version="1.0" encoding="utf-8"?>${toXml(name, body)}` : JSON.stringify(body);
      if (text) res.setHeader("Content-Type", xml ? "application/xml" : "application/json");
      res.statusCode = status;
      res.setHeader("Content-Length", Buffer.byteLength(text));
      res.end(text);
    };
    const reply = (status: number, error: unknown): void =>
      send(status, "ServiceError", { Message: errorMessage(error), Type: error instanceof Error ? error.name : "Error" });
    const fail = (status: number, error: unknown): void => {
      log(`refused ${req.method} ${path}: ${errorMessage(error)}`);
      reply(status, error);
    };
    const refuse = (status: number, message: string): void => {
      res.setHeader("Connection", "close"); // the body was not read
      fail(status, new DocgenError(message));
    };

    if (req.method === "GET" && /^\/v2\/version\/?$/.test(path)) {
      return send(200, "Version", { ServiceVersion: VERSION, EngineVersion: VERSION, ServerApiVersion: API_VERSION, ApiVersion: API_VERSION });
    }
    const m = ROUTE.exec(path);
    const kind = m?.[1] as Kind;
    const id = m?.[2];
    const extra = m?.[3];

    if (m && req.method === "POST" && !id) {
      const body = await readBody(req, maxBody);
      if (!body) return refuse(413, "the request is too large");
      let request: TemplateRequest;
      try {
        const parsed: unknown = (req.headers["content-type"] ?? "").includes("xml") ? fromXml(parseXml(body)) : JSON.parse(body.toString("utf8").replace(/^\ufeff/, "")); // .NET clients can start with a byte order mark
        if (typeof parsed !== "object" || parsed === null || Array.isArray(parsed)) throw new Error("it must be a Template object");
        request = parsed;
      } catch (error) {
        return fail(500, new DocgenError(`the request can't be read: ${errorMessage(error)}`));
      }
      const work = () => (kind === "document" ? document(request) : describe(kind, request));
      const format = String(request.OutputFormat || "docx").toLowerCase();
      const about = [kind === "document" ? format : "", kilobytes(body.length), kind === "document" ? count(request.Datasources?.length ?? 0, "data source") : ""];
      const Guid = jobs.start(kind, format, work, about.filter(Boolean).join(", "));
      return send(202, NAMES[kind], { Guid, Tag: request.Tag ?? null });
    }
    if (m && id && req.method === "DELETE" && !extra) {
      return jobs.delete(kind, id) ? send(200) : fail(404, new DocgenError(`there is no ${kind} ${id}`));
    }
    if (!m || !id || req.method !== "GET") return refuse(404, "no such address");

    const job = jobs.get(kind, id);
    if (!job) return fail(404, new DocgenError(`there is no ${kind} ${id}`));
    if (job.status === FAILED) return reply(500, job.error); // logged when it failed
    if (extra === "status" || job.status !== DONE) return send(job.status);
    if (extra === "file" && kind === "document") {
      if (!job.file) return fail(404, new DocgenError("this document is one file per page; read Pages instead"));
      res.setHeader("Content-Type", MIME[job.format] ?? "application/octet-stream");
      res.setHeader("Content-Length", job.file.length);
      res.end(job.file);
      return;
    }
    if (extra === "meta") {
      const { Data: _data, Pages: _pages, ...rest } = job.body!;
      return send(200, NAMES[kind], { Guid: id, ...rest, Uri: `/v2/document/${id}/file` });
    }
    send(200, NAMES[kind], { Guid: id, ...job.body });
  }

  return createServer((req, res) => {
    handle(req, res).catch((error: unknown) => {
      log(`${req.method} ${(req.url ?? "").split("?")[0]} failed: ${errorMessage(error)}`);
      if (!(error instanceof DocgenError)) console.error(error);
      if (res.headersSent) return void res.destroy();
      res.statusCode = 500;
      res.setHeader("Content-Type", "application/json");
      res.end(JSON.stringify({ Message: errorMessage(error), Type: "DocgenError" }));
    });
  });
}

/** The whole body, or null when it is longer than allowed. */
async function readBody(req: IncomingMessage, limit: number): Promise<Buffer | null> {
  if (Number(req.headers["content-length"] ?? 0) > limit) return null;
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const chunk of req as AsyncIterable<Buffer>) {
    size += chunk.length;
    if (size > limit) return null;
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

/** Data sources: XML (XPath), JSON (JsonPath) and SQL. */
import xpath from "xpath";

import { all, isElement, parseXml, type Element } from "./dom.ts";
import { DocgenError, errorMessage } from "./errors.ts";
import { toNumber, toText } from "./formats.ts";
import { Formula, truthy } from "./formula.ts";

/** Something a query returned: an XML element, a JSON value, a Row, or a plain value. */
export type Item = unknown;
export type Resolve = (ref: string) => Promise<Item[]>;
export type SourceKind = "xml" | "json" | "sql";

export interface Source {
  readonly kind: SourceKind;
  /** current: the record that the tag is in, for relative paths such as ./name. */
  query(select: string, resolve: Resolve, current?: Item): Promise<Item[]>;
  /** Evaluate a path relative to an item that query() returned. */
  child(item: Item, path: string, resolve: Resolve): Promise<Item[]>;
  /** All the data, for finding values by name. SQL has none, because it needs a select. */
  readonly root?: Item;
  close?(): Promise<void>;
}

const REF = /\$\{([^{}]*)\}/g;

/** Replace every ${ref} in a text. */
export async function replaceRefs(text: string, value: (ref: string, at: number, length: number) => Promise<string>): Promise<string> {
  let out = "";
  let pos = 0;
  for (const m of text.matchAll(REF)) {
    out += text.slice(pos, m.index) + (await value(m[1]!, m.index, m[0].length));
    pos = m.index + m[0].length;
  }
  return out + text.slice(pos);
}

export const refsIn = (text: string): string[] => [...text.matchAll(REF)].map((m) => m[1]!);

/** A SQL row. Column names are matched without regard to case. */
export class Row {
  readonly values: Map<string, unknown>;

  constructor(entries: Iterable<[string, unknown]>) {
    this.values = new Map(entries);
  }

  lookup(column: string): unknown {
    const name = column.trim().replace(/^["[\]`]+|["[\]`]+$/g, "");
    if (this.values.has(name)) return this.values.get(name);
    for (const [key, value] of this.values) if (key.toLowerCase() === name.toLowerCase()) return value;
    throw new DocgenError(`the query has no column named '${name}'`);
  }
}

export function isJsonContainer(item: Item): item is Record<string, unknown> | unknown[] {
  return typeof item === "object" && item !== null && !isElement(item) &&
    !(item instanceof Row || item instanceof Date || item instanceof Uint8Array);
}

const XPATH_FUNCTIONS = new Set((
  "last position count id local-name namespace-uri name string concat starts-with contains substring-before substring-after substring " +
  "string-length normalize-space translate boolean not true false lang number sum floor ceiling round text node comment " +
  "processing-instruction and or div mod").split(" "));

/** Look for mistakes in a query without running it. Values are not known yet, so any will do. */
export async function checkQuery(select: string): Promise<void> {
  const { path } = splitOrderBy(select.trim());
  if (/^(select|with|exec|execute|call)\s/i.test(path)) return;
  if (/^\$(\.|\[|$)/.test(path)) return void new JsonPath(await inline(path, async () => [1], () => "'x'"));
  checkXPath(path);
}

/** Any ${variable} is taken to have a value. */
function checkXPath(path: string): void {
  const text = path.replace(REF, (_, _ref, at: number) => (openQuote(path.slice(0, at)) ? "x" : "$v"));
  for (const m of text.replace(/'[^']*'|"[^"]*"/g, "''").matchAll(/([\w-]+)\s*\(/g)) {
    if (!XPATH_FUNCTIONS.has(m[1]!)) throw new DocgenError(`XPath function ${m[1]} is not supported`);
  }
  try {
    xpath.parse(text);
  } catch (error) {
    throw new DocgenError("this XPath can't be read", { cause: error });
  }
}

/**
 * Whether a condition that isn't an equation is an XPath, such as "string-length(/a/b) = 1 and /a/c". Every path has to
 * start at the root or at a variable: a lone name is more likely a mistake, and as an XPath it would silently find nothing.
 */
export function isXPath(select: string): boolean {
  try {
    checkXPath(select);
  } catch {
    return false;
  }
  let outside = select.replace(REF, "$v").replace(/'[^']*'|"[^"]*"/g, "''");
  for (let before = ""; before !== outside;) [before, outside] = [outside, outside.replace(/\[[^[\]]*\]/g, "")];
  const names = outside.matchAll(/(\/\s*|::\s*|@\s*|\$)?([\p{L}_][\p{L}\p{N}_.:-]*)(\s*\(|::)?/gu);
  return [...names].every(([, start, name, call]) => start || call || /^(and|or|div|mod)$/.test(name!));
}

/** The plain value of an element, JSON value or row. */
export function scalar(item: Item): unknown {
  if (item === undefined) return null;
  if (isElement(item)) return item.textContent ?? "";
  if (item instanceof Row) return item.values.values().next().value ?? null;
  return isJsonContainer(item) ? JSON.stringify(item) : item;
}

/** Windward lets an XPath or JsonPath end in 'order by a, b desc'. */
function splitOrderBy(select: string): { path: string; keys: { path: string; descending: boolean }[] } {
  const m = /\s+order\s+by\s+([^'"[\]]+)$/i.exec(select);
  if (!m) return { path: select, keys: [] };
  const keys = m[1]!.split(",").map((part) => {
    const k = /^\s*(.*?)(?:\s+(asc|ascending|desc|descending))?\s*$/i.exec(part)!;
    return { path: k[1]!, descending: /^desc/i.test(k[2] ?? "") };
  });
  return { path: select.slice(0, m.index), keys };
}

async function sortItems(source: Source, items: Item[], keys: { path: string; descending: boolean }[], resolve: Resolve): Promise<Item[]> {
  const rows: { item: Item; values: unknown[] }[] = [];
  for (const item of items) {
    const values = [];
    for (const key of keys) values.push(scalar((await source.child(item, key.path, resolve))[0]));
    rows.push({ item, values });
  }
  // Nothing sorts first, then numbers, then text.
  const rank = (v: unknown): number => (v === null ? 0 : toNumber(v) !== null ? 1 : 2);
  rows.sort((a, b) => {
    for (const [i, { descending }] of keys.entries()) {
      const [x, y] = [a.values[i], b.values[i]];
      let c = rank(x) - rank(y);
      if (!c && rank(x) === 1) c = toNumber(x)! - toNumber(y)!;
      if (!c && rank(x) === 2) c = toText(x) < toText(y) ? -1 : toText(x) > toText(y) ? 1 : 0;
      if (c) return descending ? -c : c;
    }
    return 0;
  });
  return rows.map((r) => r.item);
}

function openQuote(text: string): string | null {
  let quote: string | null = null;
  for (const c of text) {
    if (quote) quote = c === quote ? null : quote;
    else if (c === "'" || c === '"') quote = c;
  }
  return quote;
}

/** Put ${var} values into an XPath or JsonPath, quoted unless they are already inside quotes. */
function inline(
  select: string, resolve: Resolve, quote: (text: string) => string, bind?: (items: Item[]) => string,
): Promise<string> {
  return replaceRefs(select, async (ref, at, length) => {
    const items = await resolve(ref);
    const value = scalar(items[0]);
    const quoted = openQuote(select.slice(0, at));
    if (quoted) {
      const text = toText(value);
      if (text.includes(quoted)) throw new DocgenError(`the value of \${${ref}} contains a quote and can't be used inside quotes`);
      return text;
    }
    // In ${order}[total > 5], ${order}/item and not(${order.item}) the records themselves are needed, not their text.
    const isNodes = /^\s*[[/]/.test(select.slice(at + length)) || /\b(count|sum|name|local-name|namespace-uri|not|boolean)\(\s*$/.test(select.slice(0, at));
    if (bind && isNodes) return bind(items);
    const isIndex = /\[\s*$/.test(select.slice(0, at)) && /^\s*\]/.test(select.slice(at + length));
    const number = toNumber(value);
    return (isIndex || typeof value === "number") && number !== null ? toText(number) : quote(toText(value));
  });
}

// ---- XML ----------------------------------------------------------------------------------------

function xpathQuote(text: string): string {
  if (!text.includes("'")) return `'${text}'`;
  if (!text.includes('"')) return `"${text}"`;
  return "concat(" + text.split("'").map((p) => `'${p}'`).join(`, "'", `) + ")";
}

export class XmlSource implements Source {
  readonly kind = "xml";
  readonly root: Element;
  private readonly namespaces: Record<string, string> = {};

  constructor(data: Uint8Array | string) {
    try {
      this.root = parseXml(data);
    } catch (error) {
      throw new DocgenError(`the XML data can't be read: ${errorMessage(error)}`, { cause: error });
    }
    for (const el of all(this.root)) {
      for (const attr of Array.from(el.attributes)) {
        // A default namespace has no prefix in XPath, so it is available as 'def'.
        const prefix = attr.name === "xmlns" ? "def" : attr.name.startsWith("xmlns:") ? attr.name.slice(6) : null;
        if (prefix && attr.value) this.namespaces[prefix] ??= attr.value;
      }
    }
  }

  private async run(node: unknown, select: string, resolve: Resolve): Promise<Item[]> {
    const { path, keys } = splitOrderBy(select.trim());
    const variables: Record<string, never> = {};
    const bind = (items: Item[]): string => {
      const name = `docgen${Object.keys(variables).length}`;
      // Attributes were turned into plain strings, so they become text nodes again.
      variables[name] = items.map((item) => (isElement(item) ? item : this.root.ownerDocument!.createTextNode(toText(scalar(item))))) as never;
      return `$${name}`;
    };
    const text = await inline(path, resolve, xpathQuote, bind);
    let found: Item[];
    try {
      const result = xpath.parse(text).evaluate({ node: node as never, namespaces: this.namespaces, variables });
      if (result instanceof XPATH.XNodeSet) {
        // Attributes and text nodes become plain strings.
        found = result.toArray().map((n) => (n.nodeType === 1 || n.nodeType === 9 ? n : (n.nodeValue ?? "")));
      } else {
        found = [result instanceof XPATH.XNumber ? result.numberValue() : result instanceof XPATH.XBoolean ? result.booleanValue() : result.stringValue()];
      }
    } catch (error) {
      throw new DocgenError(`XPath error in '${text}': ${errorMessage(error)}`, { cause: error });
    }
    return keys.length ? sortItems(this, found, keys, resolve) : found;
  }

  query(select: string, resolve: Resolve, current?: Item): Promise<Item[]> {
    const inside = isElement(current) && current.ownerDocument === this.root.ownerDocument;
    return this.run(inside ? current : this.root.ownerDocument, select, resolve);
  }

  async child(item: Item, path: string, resolve: Resolve): Promise<Item[]> {
    return isElement(item) ? this.run(item, path, resolve) : [];
  }
}

const XPATH = xpath as unknown as {
  XNodeSet: new () => { toArray(): { nodeType: number; nodeValue: string | null }[] };
  XNumber: new () => { numberValue(): number };
  XBoolean: new () => { booleanValue(): boolean };
};

// ---- JSON ---------------------------------------------------------------------------------------

type Step =
  | { kind: "deep" | "all" }
  | { kind: "names"; names: string[] }
  | { kind: "index"; indexes: number[] }
  | { kind: "slice"; start?: number; end?: number; step: number }
  | { kind: "filter"; test: string };

/** The parts of JsonPath that templates use: names, indexes, slices, *, .. and filters. */
export class JsonPath {
  private readonly text: string;
  private readonly steps: Step[] = [];

  constructor(path: string) {
    this.text = path.trim();
    const rooted = /^[$@](?![\w-])/.test(this.text);
    const body = rooted ? this.text.slice(1) : /^[[.]/.test(this.text) ? this.text : "." + this.text;
    const step = /\.\.([\w$-]+|\*|(?=\[))|\.([\w$@-]+|\*)|\[/y;
    const named = (name: string): Step => (name === "*" ? { kind: "all" } : { kind: "names", names: [name] });
    while (step.lastIndex < body.length) {
      const at = step.lastIndex;
      const m = step.exec(body);
      if (!m) throw new DocgenError(`JsonPath error in '${path}' near '${body.slice(at, at + 20)}'`);
      if (m[1] !== undefined) {
        this.steps.push({ kind: "deep" });
        if (m[1]) this.steps.push(named(m[1]));
      } else if (m[2]) {
        this.steps.push(named(m[2]));
      } else {
        const start = step.lastIndex;
        const end = this.closing(body, start);
        this.steps.push(this.bracket(body.slice(start, end).trim()));
        step.lastIndex = end + 1;
      }
    }
  }

  private closing(body: string, from: number): number {
    let depth = 1;
    let quote: string | null = null;
    for (let i = from; i < body.length; i++) {
      const c = body[i]!;
      if (quote) quote = c === quote ? null : quote;
      else if (c === "'" || c === '"') quote = c;
      else if (c === "[") depth += 1;
      else if (c === "]" && --depth === 0) return i;
    }
    throw new DocgenError(`JsonPath error in '${this.text}': missing ']'`);
  }

  private bracket(inner: string): Step {
    if (inner === "*") return { kind: "all" };
    if (inner.startsWith("?")) {
      const test = inner.slice(1).trim();
      return { kind: "filter", test: test.startsWith("(") && test.endsWith(")") ? test.slice(1, -1) : test };
    }
    if (/^-?\d*:-?\d*(:\d*)?$/.test(inner)) {
      const [start, end, step] = inner.split(":").map((p) => (p ? Number(p) : undefined));
      return { kind: "slice", start, end, step: step || 1 };
    }
    const names = [...inner.matchAll(/'([^']*)'|"([^"]*)"/g)].map((m) => m[1] ?? m[2]!);
    if (names.length) return { kind: "names", names };
    if (/^-?\d+(\s*,\s*-?\d+)*$/.test(inner)) return { kind: "index", indexes: inner.split(",").map(Number) };
    throw new DocgenError(`JsonPath error in '${this.text}': can't read [${inner}]`);
  }

  async find(root: Item): Promise<Item[]> {
    let found = [root];
    for (const step of this.steps) {
      const next: Item[] = [];
      for (const item of found) for (const r of await this.apply(item, step)) next.push(r);
      found = next;
    }
    return found;
  }

  private async apply(item: Item, step: Step): Promise<Item[]> {
    const inside = Array.isArray(item) ? item : isJsonContainer(item) ? Object.values(item) : [];
    switch (step.kind) {
      case "all":
        return inside;
      case "deep": {
        const out: Item[] = [];
        const visit = (value: Item): void => {
          out.push(value);
          if (isJsonContainer(value)) Object.values(value).forEach(visit);
        };
        visit(item);
        return out;
      }
      case "names": {
        // A name applied to an array reads that name from every element.
        const targets = Array.isArray(item) ? item : [item];
        return targets.flatMap((t) => step.names.flatMap((n) =>
          isJsonContainer(t) && !Array.isArray(t) && Object.hasOwn(t, n) ? [t[n]] : []));
      }
      case "index":
        return Array.isArray(item) ? step.indexes.flatMap((i) => (i >= -item.length && i < item.length ? [item.at(i)] : [])) : [];
      case "slice":
        return Array.isArray(item) ? item.slice(step.start, step.end).filter((_, i) => i % step.step === 0) : [];
      case "filter": {
        const out: Item[] = [];
        for (const candidate of inside) {
          const path = async (text: string): Promise<Item> => {
            const found = await new JsonPath(text).find(candidate);
            return found.length === 1 ? found[0] : found.length ? found : null;
          };
          const keep = /^@[^\s=<>!&|]+$/.test(step.test)
            ? (await path(step.test)) !== null
            : truthy(await new Formula(step.test, { path }).evaluate());
          if (keep) out.push(candidate);
        }
        return out;
      }
    }
  }
}

export class JsonSource implements Source {
  readonly kind = "json";
  readonly root: Item;

  constructor(data: Uint8Array | string) {
    try {
      const text = typeof data === "string" ? data : new TextDecoder("utf-8", { fatal: true }).decode(data);
      this.root = JSON.parse(text.replace(/^\ufeff/, ""), keepLongNumbers);
    } catch (error) {
      throw new DocgenError(`the JSON data can't be read: ${errorMessage(error)}`, { cause: error });
    }
  }

  private async run(root: Item, select: string, resolve: Resolve): Promise<Item[]> {
    const { path, keys } = splitOrderBy(select.trim());
    const found = await new JsonPath(await inline(path, resolve, (t) => `'${t.replaceAll("'", "''")}'`)).find(root);
    return keys.length ? sortItems(this, found, keys, resolve) : found;
  }

  query(select: string, resolve: Resolve): Promise<Item[]> {
    return this.run(this.root, select, resolve);
  }

  child(item: Item, path: string, resolve: Resolve): Promise<Item[]> {
    return this.run(item, path, resolve);
  }
}

/** Whole numbers too long for JavaScript, such as long ids, stay as text so no digit is lost. */
function keepLongNumbers(this: unknown, _key: string, value: unknown, context?: { source?: string }): unknown {
  const long = typeof value === "number" && Math.abs(value) > Number.MAX_SAFE_INTEGER;
  return long && context?.source && /^-?\d+$/.test(context.source) ? context.source : value;
}

export async function makeSource(options: {
  type: string; data?: Uint8Array | string; className?: string; connectionString?: string;
}): Promise<Source> {
  const type = options.type.toLowerCase();
  if (type === "xml" || type === "xml2") return new XmlSource(options.data ?? "");
  if (type === "json") return new JsonSource(options.data ?? "");
  if (type === "sql") return (await import("./sql.ts")).openSql(options.className ?? "", options.connectionString ?? "");
  throw new DocgenError(`data source type '${options.type}' is not supported yet (xml, json and sql are)`);
}

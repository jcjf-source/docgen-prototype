/** Evaluator for the equations in tags, such as =SUM(${Q1}, data("/a/b")) or ${x.Id} = 1. */
import { DocgenError, errorMessage } from "./errors.ts";
import { formatDate, formatNumber, makeDate, now, roundHalfUp, toDate, toNumber, toSerial, toText } from "./formats.ts";

/** string, number, boolean, Date, Uint8Array, null, or an array of these. */
export type Value = unknown;

export class FormulaError extends DocgenError {
  override name = "FormulaError";
}

export interface FormulaContext {
  /** The values of a ${ref}. */
  resolve?: (ref: string) => Promise<Value[]>;
  /** Run a query. */
  data?: (select: string) => Promise<Value[]>;
  /** Resolve '@.name' inside a JsonPath filter. */
  path?: (text: string) => Promise<Value>;
  /** Behind ADDTOTAL and GETTOTAL. */
  totals?: Map<string, number>;
}

export function flatten(values: Value): Value[] {
  return Array.isArray(values) ? values.flat(Infinity) : [values];
}

export function first(value: Value): Value {
  while (Array.isArray(value)) value = value[0] ?? null;
  return value;
}

export function truthy(input: Value): boolean {
  const value = first(input);
  if (value === null || value === undefined) return false;
  if (typeof value === "string") {
    const text = value.trim().toLowerCase();
    if (["", "false", "no"].includes(text)) return false;
    const n = toNumber(text);
    return n === null || n !== 0;
  }
  return Boolean(value);
}

function num(input: Value): number {
  const value = first(input);
  if (value === null || value === undefined || value === "") return 0;
  if (value instanceof Date) return toSerial(value);
  const n = toNumber(value);
  if (n === null) throw new FormulaError(`'${toText(value)}' is not a number`);
  return n;
}

const int = (value: Value): number => Math.trunc(num(value));
const str = (value: Value): string => toText(first(value));

function date(input: Value): Date {
  const value = first(input);
  const d = toDate(value) ?? toDate(toNumber(value));
  if (!d) throw new FormulaError(`'${toText(value)}' is not a date`);
  return d;
}

/** Numeric values among the arguments; blanks and text are skipped, as in Excel. */
function numbers(args: Value): number[] {
  return flatten(args).flatMap((v) => (v instanceof Date ? toSerial(v) : toNumber(v)) ?? []);
}

function order(a: string | number, b: string | number): number {
  return a < b ? -1 : a > b ? 1 : 0;
}

export function compare(left: Value, right: Value): number {
  const a = first(left);
  const b = first(right);
  if (a instanceof Date || b instanceof Date) {
    const da = toDate(a);
    const db = toDate(b);
    if (da && db) return order(da.getTime(), db.getTime());
  }
  if (typeof a === "boolean" || typeof b === "boolean") return order(Number(truthy(a)), Number(truthy(b)));
  const na = toNumber(a);
  const nb = toNumber(b);
  return na !== null && nb !== null ? order(na, nb) : order(toText(a), toText(b));
}

// ---- functions ------------------------------------------------------------------------------

const ONES = ("zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen " +
  "seventeen eighteen nineteen").split(" ");
const TENS = "_ _ twenty thirty forty fifty sixty seventy eighty ninety".split(" ");
const SCALES: [number, string][] = [[1e12, "trillion"], [1e9, "billion"], [1e6, "million"], [1e3, "thousand"], [100, "hundred"]];

function words(n: number): string {
  if (n < 20) return ONES[n]!;
  if (n < 100) return TENS[Math.floor(n / 10)]! + (n % 10 ? "-" + ONES[n % 10] : "");
  const [size, name] = SCALES.find(([s]) => n >= s)!;
  return `${words(Math.floor(n / size))} ${name}${n % size ? " " + words(n % size) : ""}`;
}

function numberToWord(value: Value): string {
  const n = num(value);
  if (n < 0) return "minus " + numberToWord(-n);
  if (n >= 1e15) return toText(n);
  const frac = toText(n).split(".")[1];
  return words(Math.floor(n)) + (frac ? " point " + [...frac].map((c) => ONES[Number(c)]).join(" ") : "");
}

export function addMonths(d: Date, months: number): Date {
  const index = d.getUTCFullYear() * 12 + d.getUTCMonth() + months;
  const y = Math.floor(index / 12);
  const m = index - y * 12;
  const last = makeDate(y, m + 2, 0).getUTCDate();
  const out = new Date(d);
  out.setUTCFullYear(y, m, Math.min(d.getUTCDate(), last));
  return out;
}

const addDays = (d: Date, days: number): Date => new Date(d.getTime() + Math.round(days * 86_400_000));

function dateDif(from: Value, to: Value, unit: Value): number {
  const [a, b, u] = [date(from), date(to), str(unit).toLowerCase()];
  const months = (b.getUTCFullYear() - a.getUTCFullYear()) * 12 + b.getUTCMonth() - a.getUTCMonth() -
    (b.getUTCDate() < a.getUTCDate() ? 1 : 0);
  if (u === "d") return Math.floor(toSerial(b) - toSerial(a));
  if (u === "m") return months;
  if (u === "y") return Math.floor(months / 12);
  if (u === "ym") return ((months % 12) + 12) % 12;
  if (u === "md") return Math.floor(toSerial(b) - toSerial(addMonths(a, months)));
  throw new FormulaError(`DATEDIF unit '${u}' is not supported`);
}

function workday(from: Value, count: Value): Date {
  let d = date(from);
  let days = int(count);
  const step = Math.sign(days);
  while (days) {
    d = addDays(d, step);
    if (d.getUTCDay() % 6) days -= step;
  }
  return d;
}

function percentile(args: Value[], exclusive: boolean): number {
  const values = numbers(args.slice(0, -1)).sort((a, b) => a - b);
  const k = num(args.at(-1));
  const pos = exclusive ? k * (values.length + 1) - 1 : k * (values.length - 1);
  if (!values.length || pos < 0 || pos > values.length - 1) throw new FormulaError("PERCENTILE is out of range");
  const low = Math.floor(pos);
  const a = values[low]!;
  return a + ((values[low + 1] ?? a) - a) * (pos - low);
}

function substitute(text: Value, old: Value, to: Value, instance?: Value): string {
  const [t, o, n] = [str(text), str(old), str(to)];
  if (!o) return t;
  const parts = t.split(o);
  if (instance === undefined) return parts.join(n);
  const i = int(instance);
  return i < 1 || i >= parts.length ? t : parts.slice(0, i).join(o) + n + parts.slice(i).join(o);
}

function textOf(input: Value, format: Value): string {
  const value = first(input);
  const pattern = str(format);
  const n = value instanceof Date ? null : toNumber(value);
  if (n !== null && /[0#]/.test(pattern)) return formatNumber(n, pattern).text;
  const d = toDate(value);
  if (d && /[ymdhs]/i.test(pattern)) return formatDate(d, pattern);
  return n === null ? toText(value) : formatNumber(n, pattern).text;
}

function rangeArray(start: Value, end: Value, step: Value = 1, unit: Value = "day"): Value[] {
  const [a, b] = [toNumber(first(start)), toNumber(first(end))];
  if (a !== null && b !== null) {
    const s = num(step);
    if (!s) throw new FormulaError("RANGEARRAY step can't be 0");
    const count = Math.max(Math.trunc((b - a) / s) + 1, 0);
    if (count > 100_000) throw new FormulaError("RANGEARRAY is too long");
    return Array.from({ length: count }, (_, i) => a + i * s);
  }
  const [from, to, s, u] = [date(start), date(end), int(step), str(unit).toLowerCase().replace(/s$/, "")];
  if (s <= 0) throw new FormulaError("RANGEARRAY step must be positive for dates");
  const out: Date[] = [];
  for (let i = 0; out.length < 100_000; i += s) {
    const d = u === "month" ? addMonths(from, i) : u === "year" ? addMonths(from, 12 * i) : addDays(from, u === "week" ? 7 * i : i);
    if (d > to) break;
    out.push(d);
  }
  return out;
}

const sum = (v: number[]): number => v.reduce((a, b) => a + b, 0);
const mean = (v: number[]): number => sum(v) / v.length;
const deviation = (v: number[], lost: number): number => Math.sqrt(sum(v.map((x) => (x - mean(v)) ** 2)) / (v.length - lost));

function stat(minimum: number, fn: (v: number[]) => number) {
  return (...args: Value[]): number => {
    const values = numbers(args);
    if (values.length < minimum) throw new FormulaError("not enough numbers for this function");
    return fn(values);
  };
}

function median(values: number[]): number {
  const v = values.sort((a, b) => a - b);
  const mid = v.length >> 1;
  return v.length % 2 ? v[mid]! : (v[mid - 1]! + v[mid]!) / 2;
}

function sumProduct(...ranges: Value[]): number {
  const columns = ranges.map((r) => flatten(r).map(num));
  const rows = Math.min(...columns.map((c) => c.length));
  return sum(Array.from({ length: rows }, (_, i) => columns.reduce((p, c) => p * c[i]!, 1)));
}

function makeDateTime(y: Value, m: Value, d: Value, h: Value = 0, mi: Value = 0, s: Value = 0): Date {
  const base = addMonths(makeDate(int(y), 1, 1), int(m) - 1);
  return addDays(base, int(d) - 1 + num(h) / 24 + num(mi) / 1440 + num(s) / 86400);
}

function parity(value: Value, odd: number): number {
  const n = num(value);
  let up = Math.ceil(Math.abs(n));
  if (up % 2 !== odd) up += 1;
  return up ? Math.sign(n || 1) * up : 0;
}

function multiple(rounder: (x: number) => number) {
  return (x: Value, significance: Value = 1): number => {
    const s = num(significance);
    return s ? rounder(num(x) / s) * s : 0;
  };
}

function distinct(values: Value): Value[] {
  const seen = new Set<string>();
  return flatten(values).filter((v) => !seen.has(toText(v)) && seen.add(toText(v)));
}

function regex(pattern: string, flags = ""): RegExp {
  try {
    return new RegExp(pattern, flags);
  } catch (error) {
    throw new FormulaError(errorMessage(error));
  }
}

function weekNumber(d: Date): number {
  const start = makeDate(d.getUTCFullYear(), 1, 1);
  return Math.floor((toSerial(d) - toSerial(start) + start.getUTCDay()) / 7) + 1;
}

const stdev = stat(2, (v) => deviation(v, 1));
const stdevp = stat(1, (v) => deviation(v, 0));

type Fn = (...args: Value[]) => Value;
const FUNCTIONS: Record<string, Fn> = {
  // math
  ABS: (x) => Math.abs(num(x)), CEILING: multiple(Math.ceil), FLOOR: multiple(Math.floor),
  EVEN: (x) => parity(x, 0), ODD: (x) => parity(x, 1), ISEVEN: (x) => int(x) % 2 === 0, ISODD: (x) => int(x) % 2 !== 0,
  FACT: (x) => Array.from({ length: Math.min(Math.max(int(x), 0), 170) }, (_, i) => i + 1).reduce((a, b) => a * b, 1),
  PI: () => Math.PI, POWER: (a, b) => num(a) ** num(b), QUOTIENT: (a, b) => Math.trunc(num(a) / num(b)),
  SQRT: (x) => Math.sqrt(num(x)), ROUND: (x, places = 0) => roundHalfUp(num(x), int(places)),
  INT: (x) => Math.floor(num(x)), MOD: (a, b) => num(a) - num(b) * Math.floor(num(a) / num(b)),
  DEGREES: (x) => (num(x) * 180) / Math.PI, SEC: (x) => 1 / Math.cos(num(x)), RAND: () => Math.random(),
  RANDBETWEEN: (a, b) => int(a) + Math.floor(Math.random() * (int(b) - int(a) + 1)),
  DECIMAL: (t, radix) => parseInt(str(t), int(radix)),
  SUM: (...a) => sum(numbers(a)), SUMPRODUCT: sumProduct,
  PRODUCT: (...a) => (numbers(a).length ? numbers(a).reduce((x, y) => x * y, 1) : 0),
  // statistics
  AVERAGE: stat(1, mean), COUNT: (...a) => flatten(a).filter((v) => v !== null && v !== undefined).length,
  MAX: (...a) => numbers(a).reduce((x, y) => Math.max(x, y), numbers(a)[0] ?? 0),
  MIN: (...a) => numbers(a).reduce((x, y) => Math.min(x, y), numbers(a)[0] ?? 0),
  MEDIAN: stat(1, median), STDEV: stdev, STDEVS: stdev, STDEVA: stdev, STDEVP: stdevp, STDEVPA: stdevp,
  AVEDEV: stat(1, (v) => mean(v.map((x) => Math.abs(x - mean(v))))),
  STANDARDIZE: (x, m, s) => (num(x) - num(m)) / num(s),
  "PERCENTILE.INC": (...a) => percentile(a, false), "PERCENTILE.EXC": (...a) => percentile(a, true),
  // dates
  TODAY: () => new Date(Math.floor(now().getTime() / 86_400_000) * 86_400_000), NOW: () => now(), UTCNOW: () => new Date(),
  DATE: makeDateTime, DATETIME: makeDateTime, DATEVALUE: (...a) => (a.length === 3 ? makeDateTime(a[0], a[1], a[2]) : date(a[0])),
  DAY: (d) => date(d).getUTCDate(), MONTH: (d) => date(d).getUTCMonth() + 1, YEAR: (d) => date(d).getUTCFullYear(),
  HOUR: (d) => date(d).getUTCHours(), MINUTE: (d) => date(d).getUTCMinutes(), SECOND: (d) => date(d).getUTCSeconds(),
  DAYS: (a, b) => Math.floor(toSerial(date(a)) - toSerial(date(b))), DATEDIF: dateDif, WORKDAY: workday,
  WEEKDAY: (d) => date(d).getUTCDay() + 1, WEEKNUM: (d) => weekNumber(date(d)),
  // text
  CONCATENATE: (...a) => flatten(a).map(toText).join(""), CHAR: (n) => String.fromCodePoint(int(n)),
  CONTAINS: (a, b) => str(a).includes(str(b)), STARTSWITH: (a, b) => str(a).startsWith(str(b)),
  ENDSWITH: (a, b) => str(a).endsWith(str(b)), INDEXOF: (a, b) => str(a).indexOf(str(b)),
  LASTINDEXOF: (a, b) => str(a).lastIndexOf(str(b)),
  LEFT: (t, n = 1) => str(t).slice(0, Math.max(int(n), 0)), RIGHT: (t, n = 1) => (int(n) > 0 ? str(t).slice(-int(n)) : ""),
  MID: (t, start, n) => str(t).substring(int(start) - 1, int(start) - 1 + int(n)),
  SUBSTRING: (t, from, to) => str(t).slice(int(from), int(to)),
  LEN: (t) => str(t).length, LOWER: (t) => str(t).toLowerCase(), UPPER: (t) => str(t).toUpperCase(),
  TRIM: (t) => str(t).trim().split(/\s+/).join(" "),
  PROPER: (t) => str(t).replace(/[A-Za-z]+/g, (word) => word[0]!.toUpperCase() + word.slice(1).toLowerCase()),
  SUBSTITUTE: substitute,
  REPLACE: (t, from, to, ignoreCase = false) =>
    str(t).replace(regex(str(from).replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), truthy(ignoreCase) ? "gi" : "g"), () => str(to)),
  SEARCH: (find, t, n = 1) => str(t).toLowerCase().indexOf(str(find).toLowerCase(), int(n) - 1) + 1,
  SPLIT: (t, sep, trim = false) => str(t).split(str(sep)).map((p) => (truthy(trim) ? p.trim() : p)),
  TEXT: textOf, VALUE: num, NUMBERTOWORD: numberToWord,
  NUMBERVALUE: (t, point = ".", group = ",") => num(str(t).replaceAll(str(group), "").replaceAll(str(point), ".")),
  REGEXMATCH: (t, p) => regex(str(p)).test(str(t)),
  REGEXEXTRACT: (t, p) => {
    const m = regex(str(p)).exec(str(t));
    return m?.[1] ?? m?.[0] ?? "";
  },
  REGEXREPLACE: (t, p, to) => str(t).replace(regex(str(p), "g"), str(to)),
  URLENCODE: (t) => encodeURIComponent(str(t)), URLDECODE: (t) => decodeURIComponent(str(t)),
  BASE64DECODE: (t) => new Uint8Array(Buffer.from(str(t), "base64")),
  // logic and arrays
  NOT: (v) => !truthy(v), AND: (...a) => a.every(truthy), OR: (...a) => a.some(truthy),
  TRUE: () => true, FALSE: () => false, NULL: () => null,
  ISNUMBER: (v) => toNumber(first(v)) !== null, ISBLANK: (v) => [null, undefined, ""].includes(first(v) as string),
  DISTINCT: distinct, RANGE: (...a) => flatten(a), RANGEARRAY: rangeArray,
};

// ---- parser ---------------------------------------------------------------------------------------

const TOKEN = /\s*(?:(?<ref>\$\{[^{}]*\})|(?<path>@(?:\.[\w$-]+|\[[^\]]*\])+)|(?<num>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)|(?<str>"(?:[^"]|"")*"|'(?:[^']|'')*')|(?<name>[A-Za-z_][\w.]*)|(?<op><=|>=|<>|!=|==|&&|\|\||[-+*/^&=<>(),!%{}]))/y;

type Operator = "=" | "==" | "<>" | "!=" | "<=" | ">=" | "<" | ">" | "&" | "+" | "-" | "*" | "/" | "^";
type Node =
  | { op: "const"; value: Value }
  | { op: "ref" | "path"; text: string }
  | { op: "list"; items: Node[] }
  | { op: "call"; name: string; args: Node[] }
  | { op: "not" | "neg" | "pct"; arg: Node }
  | { op: "or" | "and" | Operator; left: Node; right: Node };

/** Functions that Formula.call handles itself. */
const SPECIAL = new Set(["IF", "IFERROR", "DATA", "ADDTOTAL", "GETTOTAL"]);

/** Parses and evaluates one expression. */
export class Formula {
  private readonly text: string;
  private readonly context: FormulaContext;
  private readonly tokens: { kind: string; text: string }[] = [];
  private pos = 0;

  constructor(text: string, context: FormulaContext = {}) {
    this.text = text;
    this.context = context;
    const source = text.trimEnd();
    TOKEN.lastIndex = 0;
    while (TOKEN.lastIndex < source.length) {
      const at = TOKEN.lastIndex;
      const m = TOKEN.exec(source);
      if (!m) throw new FormulaError(`can't read '${source.slice(at, at + 20)}' in equation: ${text}`);
      const [kind, token] = Object.entries(m.groups!).find(([, v]) => v !== undefined)!;
      this.tokens.push({ kind, text: token! });
    }
  }

  async evaluate(): Promise<Value> {
    if (!this.tokens.length) return null;
    const node = this.or();
    if (this.pos !== this.tokens.length) this.fail(`unexpected '${this.tokens[this.pos]!.text}'`);
    try {
      return await this.run(node);
    } catch (error) {
      if (error instanceof DocgenError) throw error;
      return this.fail(errorMessage(error));
    }
  }

  /** Look for mistakes without evaluating. Returns the variables and the queries, in data("..."), that it uses. */
  check(): { refs: string[]; queries: string[] } {
    const found = { refs: [] as string[], queries: [] as string[] };
    if (!this.tokens.length) return found;
    const visit = (node: Node): void => {
      if (node.op === "ref") found.refs.push(node.text);
      if (node.op === "call") {
        const [first] = node.args;
        if (node.name === "DATA" && first?.op === "const") found.queries.push(str(first.value));
        if (!SPECIAL.has(node.name) && !Object.hasOwn(FUNCTIONS, node.name)) throw new FormulaError(`function ${node.name} is not supported`);
        node.args.forEach(visit);
      }
      if ("items" in node) node.items.forEach(visit);
      if ("arg" in node) visit(node.arg);
      if ("left" in node) [node.left, node.right].forEach(visit);
    };
    const node = this.or();
    if (this.pos !== this.tokens.length) this.fail(`unexpected '${this.tokens[this.pos]!.text}'`);
    visit(node);
    return found;
  }

  private fail(message: string): never {
    throw new FormulaError(`${message} in equation: ${this.text}`);
  }

  private peek(...ops: string[]): string | null {
    const token = this.tokens[this.pos];
    return token?.kind === "op" && ops.includes(token.text) ? token.text : null;
  }

  private take(...ops: string[]): string | null {
    const op = this.peek(...ops);
    if (op) this.pos += 1;
    return op;
  }

  /** Take 'and' / 'or' written as a word between two conditions. */
  private word(word: string): boolean {
    const token = this.tokens[this.pos];
    if (token?.kind !== "name" || token.text.toLowerCase() !== word) return false;
    this.pos += 1;
    return true;
  }

  private or(): Node {
    let left = this.and();
    while (this.take("||") || this.word("or")) left = { op: "or", left, right: this.and() };
    return left;
  }

  private and(): Node {
    let left = this.comparison();
    while (this.take("&&") || this.word("and")) left = { op: "and", left, right: this.comparison() };
    return left;
  }

  private binary(below: () => Node, ...ops: Operator[]): Node {
    let left = below();
    for (let op = this.take(...ops); op; op = this.take(...ops)) left = { op: op as Operator, left, right: below() };
    return left;
  }

  private comparison(): Node {
    const product = (): Node => this.binary(() => this.unary(), "*", "/");
    const total = (): Node => this.binary(product, "+", "-");
    const joined = (): Node => this.binary(total, "&");
    return this.binary(joined, "=", "==", "<>", "!=", "<=", ">=", "<", ">");
  }

  private unary(): Node {
    if (this.take("-")) return { op: "neg", arg: this.unary() };
    if (this.take("+")) return this.unary();
    if (this.take("!")) return { op: "not", arg: this.unary() };
    let node = this.primary();
    while (this.take("%")) node = { op: "pct", arg: node };
    return this.take("^") ? { op: "^", left: node, right: this.unary() } : node;
  }

  private list(end: string): Node[] {
    const items: Node[] = [];
    while (!this.take(end)) {
      items.push(this.or());
      if (!this.take(",") && !this.peek(end)) this.fail(`missing '${end}'`);
    }
    return items;
  }

  private primary(): Node {
    const token = this.tokens[this.pos];
    if (!token) return this.fail("something is missing at the end");
    this.pos += 1;
    const { kind, text } = token;
    if (kind === "num") return { op: "const", value: Number(text) };
    if (kind === "str") return { op: "const", value: text.slice(1, -1).replaceAll(text[0]! + text[0]!, text[0]!) };
    if (kind === "ref") return { op: "ref", text: text.slice(2, -1) };
    if (kind === "path") return { op: "path", text };
    if (kind === "name") {
      if (this.take("(")) return { op: "call", name: text.toUpperCase(), args: this.list(")") };
      const constants: Record<string, Value> = { true: true, false: false, null: null };
      const name = text.toLowerCase();
      return Object.hasOwn(constants, name) ? { op: "const", value: constants[name] } : this.fail(`unknown name '${text}'`);
    }
    if (text === "{") return { op: "list", items: this.list("}") };
    if (text !== "(") this.fail(`unexpected '${text}'`);
    const node = this.or();
    if (!this.take(")")) this.fail("missing ')'");
    return node;
  }

  // ---- evaluation: branches of IF, IFERROR, 'and' and 'or' that aren't needed are not run

  private async run(node: Node): Promise<Value> {
    switch (node.op) {
      case "const":
        return node.value;
      case "ref": {
        const values = (await this.context.resolve?.(node.text)) ?? [];
        return values.length === 1 ? values[0] : values;
      }
      case "path":
        return this.context.path ? this.context.path(node.text) : this.fail(`unexpected '${node.text}'`);
      case "list":
        return this.runAll(node.items);
      case "call":
        return this.call(node.name, node.args);
      case "or":
        return truthy(await this.run(node.left)) || truthy(await this.run(node.right));
      case "and":
        return truthy(await this.run(node.left)) && truthy(await this.run(node.right));
      case "not":
        return !truthy(await this.run(node.arg));
      case "neg":
        return -num(await this.run(node.arg));
      case "pct":
        return num(await this.run(node.arg)) / 100;
      default:
        return this.operate(node.op, await this.run(node.left), await this.run(node.right));
    }
  }

  private async runAll(nodes: Node[]): Promise<Value[]> {
    const out: Value[] = [];
    for (const n of nodes) out.push(await this.run(n));
    return out;
  }

  private operate(op: Operator, a: Value, b: Value): Value {
    switch (op) {
      case "&": return str(a) + str(b);
      case "=": case "==": return compare(a, b) === 0;
      case "<>": case "!=": return compare(a, b) !== 0;
      case "<": return compare(a, b) < 0;
      case ">": return compare(a, b) > 0;
      case "<=": return compare(a, b) <= 0;
      case ">=": return compare(a, b) >= 0;
    }
    const [x, y] = [first(a), first(b)];
    if (op === "+" && y instanceof Date && !(x instanceof Date)) return addDays(y, num(x));
    if ((op === "+" || op === "-") && x instanceof Date && !(y instanceof Date)) return addDays(x, op === "+" ? num(y) : -num(y));
    const [m, n] = [num(x), num(y)];
    if (op === "+") return m + n;
    if (op === "-") return m - n;
    if (op === "*") return m * n;
    if (op === "^") return m ** n;
    return n === 0 ? this.fail("division by zero") : m / n;
  }

  private async call(name: string, args: Node[]): Promise<Value> {
    if (name === "IF") {
      if (args.length < 2) this.fail("IF needs at least 2 arguments");
      const chosen = truthy(await this.run(args[0]!)) ? args[1] : args[2];
      return chosen ? this.run(chosen) : false;
    }
    if (name === "IFERROR") {
      if (args.length < 2) this.fail("IFERROR needs 2 arguments");
      try {
        return this.checked(name, await this.run(args[0]!));
      } catch {
        return this.run(args[1]!);
      }
    }
    const values = await this.runAll(args);
    if (name === "DATA" && this.context.data) return this.context.data(str(values[0]));
    if (name === "ADDTOTAL" || name === "GETTOTAL") {
      const totals = this.context.totals ?? new Map<string, number>();
      if (name === "GETTOTAL") return totals.get(str(values[0])) ?? 0;
      totals.set(str(values[1]), (totals.get(str(values[1])) ?? 0) + num(values[0]));
      return "";
    }
    if (!Object.hasOwn(FUNCTIONS, name)) return this.fail(`function ${name} is not supported`);
    return this.checked(name, FUNCTIONS[name]!(...values));
  }

  /** JavaScript gives NaN or Infinity where a calculation has no answer. */
  private checked(name: string, value: Value): Value {
    const bad = typeof value === "number" ? !Number.isFinite(value) : value instanceof Date && Number.isNaN(value.getTime());
    return bad ? this.fail(`${name} has no result`) : value;
  }
}

/**
 * Check templates without data and without a network: look at every tag, go through every branch, and collect what is
 * wrong or not supported. Nothing is written into the templates.
 */
import { checkQuery, refsIn, type Item, type Source } from "./datasources.ts";
import { all, allW, ancestor, attributesOf, children, isW, parent, type Element } from "./dom.ts";
import { Engine, type Mode } from "./engine.ts";
import { DocgenError, errorMessage } from "./errors.ts";
import { Formula } from "./formula.ts";
import { hasWindwardTags, Package, storyParts } from "./package.ts";
import { isPdf, pdfFieldNames } from "./pdf.ts";
import { TagStore } from "./tagstore.ts";
import { DRAWING_TAG, hasContent, isMarker, isPaired, markerId, parseTags, Story, Tag, UNREAD, type Group } from "./tags.ts";

export interface Problem {
  message: string;
  /** The tag as it was written, or nothing when the problem is not about one tag. */
  tag: string;
  /** For tags that don't match up: the tags around them, and where they are. */
  layout?: Outline[];
}

export interface Outline {
  /** For example 'body, table 1, row 3, cell 2'. */
  place: string;
  /** The tags there, in order; null stands for other text or pictures. */
  tags: (Tag | null)[];
}

export interface Checked {
  problems: Problem[];
  outline: Outline[];
  datasources: string[];
  /** Variables that are used but never set, so they have to be passed as parameters. */
  parameters: string[];
}

export async function checkTemplate(data: Uint8Array): Promise<Checked> {
  let outline: Outline[] = [];
  const unread: string[] = [];
  try {
    if (isPdf(data)) return await checkPdf(data);
    outline = outlineOf(new Package(data), unread);
  } catch (error) {
    return { problems: [{ message: describe(error), tag: "" }], outline, datasources: [], parameters: [] };
  }
  const tags = outline.flatMap((o) => o.tags).filter((t) => t !== null);
  const missed = unread.map((raw) => ({ message: `${UNREAD}: ${raw}`, tag: "" }));
  if (!tags.length) return { problems: missed, outline, datasources: [], parameters: [] };
  const probe = new Probe();
  probe.problems.push(...missed);
  try {
    probe.problems.push(...(await probe.render(data)).issues.filter((i) => i.message !== "the chart has no data"));
  } catch (error) {
    probe.problems.push({ message: describe(error), tag: "", layout: around(outline, describe(error)) });
  }
  // The engine meets a tag again for every branch around it.
  const seen = new Map(probe.problems.map((p) => [p.message + "\n" + p.tag, p]));
  const defined = new Set(tags.flatMap((t) => [t.get("var") || "varName1", t.get("varstatus")]).concat("series"));
  const used = new Set(probe.refs.map((ref) => /^\s*@?([\w-]+)/.exec(ref)?.[1] ?? ""));
  return {
    problems: [...seen.values()], outline,
    datasources: [...new Set(tags.map((t) => t.get("datasource")).filter(Boolean))],
    parameters: [...used].filter((name) => name && !defined.has(name)),
  };
}

/** The part of the outline that a message about tags that don't match up is about. */
function around(outline: Outline[], message: string): Outline[] {
  const named = parseTags(message);
  const open: { tag: Tag; line: number }[] = [];
  const groups: { raw: string; from: number; to: number }[] = [];
  for (const [line, { tags }] of outline.entries()) {
    for (const tag of tags) {
      if (!tag || !isPaired(tag)) continue;
      if (!tag.closing) {
        open.push({ tag, line });
        continue;
      }
      const at = open.findLastIndex((o) => o.tag.name === tag.name);
      if (at !== open.length - 1 && named[0]?.closing) {
        // This is the first tag that doesn't match: show where its own group and the one still open begin, and what follows.
        const from = open[at < 0 ? open.length - 1 : at]?.line ?? line;
        return shorten(outline.slice(Math.max(from - 1, 0), line + 1), outline.slice(line + 1, line + 9));
      }
      for (const o of at < 0 ? [] : open.splice(at)) groups.push({ raw: o.tag.raw, from: o.line, to: line });
    }
  }
  for (const o of open) groups.push({ raw: o.tag.raw, from: o.line, to: outline.length - 1 });
  // The same tag can be in many places. For two tags that overlap, the place is where both are.
  const [a = [], b] = named.filter((t) => !t.closing).map((t) => groups.filter((g) => g.raw === t.raw));
  const places = a.flatMap((x) => (b ?? [x]).filter((y) => x.from <= y.to && y.from <= x.to).map((y) => ({ from: Math.min(x.from, y.from), to: Math.max(x.to, y.to) })));
  const place = places.sort((x, y) => x.to - x.from - (y.to - y.from))[0];
  return place ? shorten(outline.slice(Math.max(place.from - 1, 0), place.to + 1), outline.slice(place.to + 1, place.to + 3)) : [];
}

/** Leave out the middle of a long part. */
const shorten = (part: Outline[], rest: Outline[]): Outline[] =>
  (part.length > 24 ? [...part.slice(0, 10), { place: `(${part.length - 24} more)`, tags: [] }, ...part.slice(-14)] : part).concat(rest);

async function checkPdf(data: Uint8Array): Promise<Checked> {
  const names = await pdfFieldNames(data);
  const outline = names.map((name) => ({ place: "form", tags: [new Tag("blank", new Map([["name", name]]), false, name)] }));
  return { problems: [], outline, datasources: [], parameters: [] };
}

function describe(error: unknown): string {
  if (error instanceof DocgenError) return error.message;
  const where = error instanceof Error ? /at (?:async )?([\w.]+)/.exec(error.stack ?? "")?.[1] : "";
  return `the program failed${where ? ` in ${where}` : ""}: ${errorMessage(error)}`;
}

/** Runs a template with every branch once, and checks selects instead of evaluating them. */
class Probe extends Engine {
  readonly problems: Problem[] = [];
  readonly refs: string[] = [];

  private async attempt(tag: Tag, work: () => unknown): Promise<void> {
    try {
      await work();
    } catch (error) {
      this.problems.push({ message: describe(error), tag: tag.raw });
    }
  }

  private async checkRef(ref: string): Promise<void> {
    this.refs.push(ref);
    const m = /^\s*@?[\w-]+(?:\[-?\d+\])?(?:[./]([^]*))?\s*$/.exec(ref);
    if (!m) throw new DocgenError("this variable can't be read");
    if (m[1]) await checkQuery(m[1].replace(/^\/+/, ""));
  }

  private async checkRefs(text: string): Promise<void> {
    for (const ref of refsIn(text)) await this.checkRef(ref);
  }

  private async checkFormula(text: string): Promise<void> {
    const { refs, queries } = new Formula(text).check();
    for (const ref of refs) await this.checkRef(ref);
    for (const query of queries) {
      await this.checkRefs(query);
      await checkQuery(query);
    }
  }

  private checkTag(tag: Tag): void {
    const report = (message: string): void => void this.problems.push({ message, tag: tag.raw });
    const type = tag.get("type").toUpperCase();
    if (tag.name === "out" && ["PDF", "SVG"].includes(type)) report(`out tags of type ${type} are not supported`);
    if (tag.name === "import" && type === "PDF") report("importing a PDF is not supported");
    if (tag.name === "foreach" && !["", "page", "odd", "even"].includes(tag.get("break").toLowerCase())) report("this kind of break is not supported");
  }

  protected override async evaluate(text: string, tag: Tag, mode: Mode = "value"): Promise<Item[]> {
    await this.attempt(tag, async () => {
      const { kind, body } = this.classify(text, null, mode);
      if (kind === "equation") return this.checkFormula(body);
      if (kind === "variable") return this.checkRef(body);
      await this.checkRefs(body);
      if (kind === "query") await checkQuery(body);
    });
    return [];
  }

  /** There is no data, so blanks stay as they are. */
  protected override blankValue(): undefined {}

  /** Every variable with a path after it is taken to be a record. */
  protected override isNode(): boolean {
    return true;
  }

  protected override async formula(text: string, _source: Source | null): Promise<unknown> {
    await this.checkFormula(text);
    return true;
  }

  protected override async *choices(group: Group): AsyncGenerator<number> {
    const { tag, separators } = group;
    this.checkTag(tag);
    if (group.inRows && tag.get("break")) this.problems.push({ message: "a page break between the rows of a table is left out", tag: tag.raw });
    if (tag.name === "switch") {
      for (const marker of separators) {
        const option = this.story.tag(marker);
        if (option.get("defaultcase").toLowerCase() !== "true") await this.evaluate(option.select, option, "condition");
      }
    } else if (tag.name !== "link" && tag.name !== "section") {
      await this.evaluate(tag.select, tag, tag.name === "foreach" ? "query" : "condition");
    }
    for (let i = tag.name === "switch" ? 1 : 0; i <= separators.length; i++) yield i;
  }

  protected override async runSingle(tag: Tag, marker: Element, p: Element, at: boolean): Promise<Element[] | { blocks: Element[] }> {
    this.checkTag(tag);
    let made: Element[] | { blocks: Element[] } = [];
    await this.attempt(tag, async () => (made = await super.runSingle(tag, marker, p, at)));
    return made;
  }

  protected override async runDrawing(tag: Tag, frame: Element): Promise<void> {
    this.checkTag(tag);
    await this.attempt(tag, () => super.runDrawing(tag, frame));
  }
}

const WHERE = "\n    found in: ";

/** For a tag of which only the beginning was found: where that is, and what else could have the rest. Holds no values. */
function whereabouts(pkg: Package, store: TagStore, raw: string): string {
  const start = raw.split(/\.\.\.|…/)[0]!;
  if (start === raw) return "";
  const places = new Map<string, number>();
  const add = (el: Element, part: string, detail: string): void => {
    const path: string[] = [];
    for (let e: Element | null = el; e && path.length < 4; e = parent(e)) path.unshift(e.nodeName);
    const control = ancestor(el, "sdt");
    const props = control && children(control).find((c) => isW(c, "sdtPr"));
    const settings = props ? `, control with ${children(props).map((c) => `${c.localName}:${attributesOf(c).map((v) => v.length).join("+")}`).join(" ")}` : "";
    const place = `${part.split("/").at(-1)} ${path.join("/")}${detail}${settings}`;
    places.set(place, (places.get(place) ?? 0) + 1);
  };
  for (const part of pkg.names().filter((n) => n.endsWith(".xml"))) {
    let root;
    try {
      root = pkg.xml(part);
    } catch {
      continue;
    }
    if (!storyParts(pkg).includes(part) && !root.toString().includes("wr:")) continue;
    const size = (value: string): string => (value.trim().length > raw.trim().length ? " longer" : "");
    for (const el of all(root)) {
      for (const a of Array.from(el.attributes)) if (a.value.includes(start)) add(el, part, `@${a.name}${size(a.value)}`);
      if (!children(el).length && el.textContent?.includes(start)) add(el, part, size(el.textContent));
    }
  }
  const found = [...places].slice(0, 6).map(([place, n]) => `${n} x ${place}`).join("; ");
  return `${WHERE}${found || "pieces of text"}; list of tags: ${store.tags.length} tags, ${store.shape || "none"}`;
}

function outlineOf(pkg: Package, unread: string[]): Outline[] {
  const fillControls = !hasWindwardTags(pkg);
  const store = new TagStore(pkg);
  return storyParts(pkg).flatMap((part) => {
    const story = new Story(pkg.xml(part), part, fillControls, store, false);
    unread.push(...story.unread.map((raw) => raw + whereabouts(pkg, store, raw)));
    const name = part === pkg.main ? "body" : part.split("/").at(-1)!.replace(".xml", "");
    return allW(story.root, "p").flatMap((p) => {
      const tags: (Tag | null)[] = [];
      for (const el of all(p, (e) => e.hasAttribute(DRAWING_TAG) || isMarker(e) || isW(e, "r"))) {
        if (ancestor(el, "p") !== p) continue;
        const id = el.getAttribute(DRAWING_TAG) ?? (isMarker(el) ? markerId(el) : "");
        const tag = story.tags.get(id);
        if (tag) tags.push(tag);
        else if (tags.at(-1) !== null && hasContent(el)) tags.push(null);
      }
      return tags.some(Boolean) ? [{ place: [name, ...placeOf(p)].join(", "), tags }] : [];
    });
  });
}

/** Tables, rows and cells around a paragraph, from the outside in. */
function placeOf(p: Element): string[] {
  const names: Record<string, string> = { tbl: "table", tr: "row", tc: "cell" };
  const out: string[] = [];
  for (let el: Element | null = p; el; el = parent(el)) {
    const name = names[el.localName!];
    if (!name || !isW(el, el.localName!)) continue;
    const same = children(parent(el)!).filter((c) => c.localName === el!.localName);
    out.unshift(`${name} ${same.indexOf(el) + 1}`);
  }
  return out;
}

// ---- a report without names, wording or data ------------------------------------------------------------------------

/** Attributes whose values are settings, not content. */
const SETTINGS = new Set(["type", "enabled", "order", "break", "deleterow", "notempty", "defaultcase", "begin", "end", "step", "width", "height", "image-size"]);
const SETTING = new RegExp("^(\\d{1,6}|true|false|on|off|engine-only|autotag-only|row|column|page|none|always|number|date|both|text|string|bitmap|" +
  "template|base64_template|hex_template|pdf|svg|txt|html|docx|rtf|specified|specified-width|specified-height|bitmap-size|)$", "i");
/** Names of attributes that Windward has. */
const KNOWN = /^(select|test|value|condition|url|display|format|pattern|var|varstatus|datasource|nickname|description|default|error-handling|name|graph\d+[a-z\d-]*)$/;
const EXPRESSIONS = /^(select|test|value|condition|url|display|graph[\w-]*select)$/;
/** Words that number and date formats are made of. Any other word there is shown on the page, so it is left out. */
const FORMAT_WORD = /^(category|format|type|decimals|negformat|currency|number|percentage|percent|date|time|custom|general|text|d+|m+|y+|h+|s+|am|pm|a|p|red|blue|green|black)$/i;
const TAG_NAMES = new Set(["out", "foreach", "if", "else", "switch", "case", "set", "query", "import", "link", "bookmark", "chart"]);
const WORDS = new Set(("and or div mod not true false null order by asc ascending desc descending as cellcolor").split(" "));

/** Replaces names by n1, n2 and so on, the same name always by the same number. */
export class Mask {
  private readonly names = new Map<string, string>();

  name(text: string): string {
    if (!this.names.has(text)) this.names.set(text, `n${this.names.size + 1}`);
    return this.names.get(text)!;
  }

  /** Keep the shape of an expression: operators, functions, short numbers and quotes. */
  expression(text: string): string {
    if (/^\s*!?\s*(select|with|exec|execute|call)\s/i.test(text)) return "SQL";
    const tokens = /("(?:\\"|[^"])*"|'(?:\\'|[^'])*')|([\p{L}_][\p{L}\p{N}_-]*)(\s*\(|::)?|(\d+)|([\s=<>!|&+*/%^(){}[\],;:.@$-])|([^])/gu;
    return [...text.matchAll(tokens)].map(([, quoted, name, call, number, symbol]) => {
      if (quoted) return quoted.length > 2 ? (/[/$(]/.test(quoted) ? quoted[0]! + this.expression(quoted.slice(1, -1)) + quoted[0]! : `${quoted[0]}x${quoted[0]}`) : quoted;
      if (name) return (call && /^[\w-]+$/.test(name) && isFunction(name)) || WORDS.has(name.toLowerCase()) ? name + (call ?? "") : this.name(name) + (call ?? "");
      if (number) return number.length > 2 ? "999" : number;
      return symbol ?? "?";
    }).join("");
  }

  tag(tag: Tag): string {
    const attrs = [...tag.attrs].map(([key, value]) => {
      const shown = SETTINGS.has(key) ? (SETTING.test(value) ? value : "x")
        : key === "format" || key === "pattern" ? value.replace(/"[^"]*"/g, '"x"').replace(/\p{L}+/gu, (w) => (FORMAT_WORD.test(w) ? w : "x")).replace(/[^\s\w#,.:;%$()/\\"~[\]*-]/g, "?")
          : ["var", "varstatus", "datasource", "name", "title"].includes(key) ? value && this.name(value)
            : EXPRESSIONS.test(key) ? this.select(value) : "x";
      return ` ${KNOWN.test(key) || SETTINGS.has(key) ? key : "x"}="${shown}"`;
    });
    return `<${tag.closing ? "/" : ""}wr:${tag.name}${attrs.join("")}>`;
  }

  /** A select can be plain text, which is wording; keep only the variables in it. */
  private select(value: string): string {
    const plain = value.trim().startsWith("'") || !/[=!/${}()[\]]/.test(value);
    if (!plain) return this.expression(value);
    return (value.trim().startsWith("'") ? "'" : "") + (refsIn(value).map((r) => `x\${${this.expression(r)}}`).join("") || "x");
  }

  /** The quotes, signs and names of attributes of a tag that can't be read, without its values. */
  private shape(raw: string): string {
    return raw.slice(0, 300).replace(/[\p{L}\p{N}_-]+/gu, (word) => (/^wr$/.test(word) || TAG_NAMES.has(word.toLowerCase()) || KNOWN.test(word.toLowerCase()) ||
      SETTINGS.has(word.toLowerCase()) || WORDS.has(word.toLowerCase()) ? word : "x")).replace(/[^\s\w'"`<>/=[\](){}$!@.,:;*&|\\#-]/g, "?");
  }

  message(text: string): string {
    if (text.startsWith(UNREAD)) {
      const [raw = "", where] = text.slice(UNREAD.length + 2).split(WHERE);
      return `${UNREAD}: ${this.shape(raw)}${where === undefined ? "" : WHERE + where}`;
    }
    const tags: string[] = [];
    // Tags first, because they contain quotes themselves. Then everything between the first quote and the last goes.
    let out = text;
    for (const tag of parseTags(text)) out = out.replace(tag.raw, () => `\u0000${tags.push(this.tag(tag)) - 1}\u0000`);
    return out.replace(/ in equation: [^]*$/, " in an equation").replace(/\$\{[^}]*\}/g, "${...}").replace(/(?<!\p{L})['"][^]*['"]/u, "'...'").replace(/\u0000(\d+)\u0000/g, (_, i: string) => tags[Number(i)]!);
  }
}

let functions: ReadonlySet<string> | undefined;
/** Names before a bracket are functions, but one that nobody knows could be a word from the template. */
function isFunction(name: string): boolean {
  functions ??= new Set(
    ("last position count id local-name namespace-uri name string concat starts-with contains substring-before substring-after substring string-length " +
      "normalize-space translate boolean number sum floor ceiling round text node comment lang data upper-case lower-case matches replace tokenize ends-with " +
      "string-join distinct-values exists empty format-number format-date current-date avg min max abs self child parent ancestor descendant " +
      "following-sibling preceding-sibling following preceding attribute ancestor-or-self descendant-or-self").split(" "));
  return functions.has(name.toLowerCase()) || /^[A-Z][A-Z0-9._]*$/.test(name);
}

export interface CheckedFile extends Checked {
  file: string;
}

const outlineText = (outline: Outline[], show: (tag: Tag) => string): string =>
  outline.map(({ place, tags }) => `${place}: ${tags.map((t) => (t ? show(t) : "...")).join(" ")}`).join("\n");

/** Every tag of a template as it is written, with where it is. Other text is shown as '...'. */
export const fullOutline = (checked: Checked): string => outlineText(checked.outline, (tag) => tag.raw);

/** What can be shared: no file names, wording, field names or data. */
export function maskedReport(files: CheckedFile[], version: string): string {
  const mask = new Mask();
  const good = files.filter((f) => !f.problems.length).length;
  const out = [
    `docgen ${version}: ${files.length} templates checked, ${good} without problems.`,
    "File names, wording and data are left out. Field names are replaced by n1, n2 and so on; names of functions are kept.", "",
  ];
  const shapes = new Map<string, number>();
  for (const [i, f] of files.entries()) {
    const tags = f.outline.flatMap((o) => o.tags).filter((t) => t !== null);
    // Numbers start again for each shape, so that equal shapes look equal.
    for (const tag of tags) if (!tag.closing) shapes.set(new Mask().tag(tag), (shapes.get(new Mask().tag(tag)) ?? 0) + 1);
    out.push(`Template ${i + 1}: ${tags.length} tags, ${f.problems.length ? `${f.problems.length} problems` : "no problems"}`);
    for (const p of f.problems) {
      const tag = p.tag && parseTags(p.tag)[0];
      out.push(`  - ${mask.message(p.message)}${tag ? `\n    in ${mask.tag(tag)}` : ""}`);
      if (p.layout?.length) out.push(...outlineText(p.layout, (t) => mask.tag(t)).split("\n").map((line) => `      ${line}`));
    }
  }
  out.push("", "Kinds of tags, with how often they occur:");
  for (const [shape, count] of [...shapes].sort((a, b) => b[1] - a[1])) out.push(`${String(count).padStart(5)}  ${shape}`);
  for (const [i, f] of files.entries()) {
    if (f.problems.length && f.outline.length) out.push("", `Layout of template ${i + 1}:`, outlineText(f.outline, (tag) => mask.tag(tag)));
  }
  return out.join("\n") + "\n";
}

/** Each different problem once, with the number of templates that have it. The most common come first. */
export function maskedSummary(files: Checked[]): string {
  const found = new Map<string, { count: number; layout: string }>();
  for (const f of files) {
    const inThis = new Map(f.problems.map((p) => {
      const mask = new Mask();
      const tag = p.tag && parseTags(p.tag)[0];
      const text = `${mask.message(p.message)}${tag ? `\n      in ${mask.tag(tag)}` : ""}`;
      return [text, p.layout?.length ? outlineText(p.layout, (t) => mask.tag(t)).split("\n").map((l) => `\n      ${l}`).join("") : ""];
    }));
    for (const [text, layout] of inThis) found.set(text, { count: (found.get(text)?.count ?? 0) + 1, layout: found.get(text)?.layout || layout });
  }
  return [...found].sort((a, b) => b[1].count - a[1].count).map(([text, { count, layout }]) => `${String(count).padStart(4)}  ${text}${layout}`).join("\n");
}

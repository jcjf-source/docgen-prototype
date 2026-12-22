/** Merge a Word template with data. */
import { imageSize } from "image-size";

import { blankText, fillControl, fillFormField } from "./blanks.ts";
import { fillChart, type Series } from "./charts.ts";
import {
  isJsonContainer, JsonPath, refsIn, replaceRefs, scalar, type Item, type Source, type SourceKind, isXPath } from "./datasources.ts";
import {
  A, after, all, allW, ancestor, append, before, C, child, children, cleanText, copy, is, isElement, isW, makeW,
  next, parent, parseXml, PIC, prepend, previous, R, remove, setText, setW, W, W14, WP, type Element,
} from "./dom.ts";
import { DocgenError, type Issue, type IssueType } from "./errors.ts";
import { formatDate, formatNumber, parseFormat, toDate, toNumber, toText } from "./formats.ts";
import { flatten, Formula, truthy } from "./formula.ts";
import { htmlRuns, isUrl, putProperty } from "./html.ts";
import { copyPartRels, importBlocks } from "./merge.ts";
import { findByName, isContainer, isYes, records, type Scope } from "./names.ts";
import { hasWindwardTags, Package, storyParts } from "./package.ts";
import { fillPdf, isPdf } from "./pdf.ts";
import { TagStore } from "./tagstore.ts";
import { CONTROL, DRAWING_TAG, groupMarkers, hasContent, isMarker, markerId, markersIn, OUTPUT, Story, SYNTHETIC, tagRow, UNREAD, type Group, type Tag } from "./tags.ts";

const EMU_PER_TWIP = 635;
const EMU_PER_PIXEL = 9525;
const IMAGE_TYPES: Record<string, string> = {
  png: "image/png", jpg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", tiff: "image/tiff",
};

/** Reads a file that an import tag names. */
export type Loader = (name: string) => Promise<Uint8Array>;

export interface EngineOptions {
  /** Data sources by the name that the template's tags use. */
  sources?: Record<string, Source>;
  /** Values that the template reads as ${name}. */
  parameters?: Record<string, unknown>;
  /** Named queries: the source to run on, and the select. */
  datasets?: Record<string, { source: string; select: string }>;
  /** Without a loader, import tags can't read files. */
  loader?: Loader;
}

export interface ImportInfo {
  type: string;
  tag: string;
  filename: string;
}

export interface Result {
  /** The merged .docx file, or the filled PDF form when the template is a PDF. */
  data: Uint8Array;
  issues: Issue[];
  imports: ImportInfo[];
}

/** A ${name}. items holds every value; index is the current one inside a forEach. */
interface Variable {
  items: Item[];
  index?: number;
  source?: Source | null;
}

interface Cell {
  element: Element;
  falseIf: boolean;
}

type SelectKind = "equation" | "variable" | "query" | "text" | "nothing";
export type Mode = "value" | "condition" | "query";
type Stop = { group: Group } | { blocks: Element[] };

export class Engine {
  private readonly sources: Map<string, Source>;
  private readonly variables = new Map<string, Variable>();
  private readonly datasets: Record<string, { source: string; select: string }>;
  private readonly loader?: Loader;
  private readonly issues: Issue[] = [];
  private readonly imports: ImportInfo[] = [];
  private readonly totals = new Map<string, number>();
  protected pkg!: Package;
  protected story!: Story;
  private cells: Cell[] = [];
  /** The records that enclosing loops are at, the innermost last. */
  private readonly context: Item[] = [];
  private tagCount = 0;
  /** In a Windward template, other content controls are for the reader to fill in, so they are left alone. */
  private windward = false;
  private depth = 0;
  private canBreak = false;

  constructor(options: EngineOptions = {}) {
    this.sources = new Map(Object.entries(options.sources ?? {}));
    this.datasets = options.datasets ?? {};
    this.loader = options.loader;
    for (const [name, value] of Object.entries(options.parameters ?? {})) {
      this.variables.set(name, { items: value === null || value === undefined ? [] : [value] });
    }
  }

  /** Merge one template, a Word document or a PDF form. Use a new Engine for each document. */
  async render(template: Uint8Array): Promise<Result> {
    for (const [name, { source, select }] of Object.entries(this.datasets)) {
      const from = this.source(source);
      this.variables.set(name, { items: await from.query(select, this.resolve), source: from });
      if (!this.sources.has(name)) this.sources.set(name, from);
    }
    if (isPdf(template)) return { data: await this.pdf(template), issues: this.issues, imports: this.imports };
    const pkg = new Package(template);
    this.windward = hasWindwardTags(pkg);
    await this.renderPackage(pkg);
    if (!this.tagCount) {
      this.issues.push({
        type: "Verify", tag: "",
        message: "nothing was filled in, because the template has no tags, merge fields, form fields, named content controls or {{name}} placeholders",
      });
    }
    return { data: pkg.save(), issues: this.issues, imports: this.imports };
  }

  private async renderPackage(pkg: Package): Promise<void> {
    if (this.depth >= 10) throw new DocgenError("templates import each other too deeply");
    this.depth += 1;
    const outer = { pkg: this.pkg, story: this.story, cells: this.cells };
    this.pkg = pkg;
    for (const part of storyParts(pkg)) await this.renderStory(part);
    // Word would ask to reconnect to the mail merge's own data.
    for (const part of pkg.related(pkg.main, "/settings")) if (pkg.has(part)) allW(pkg.xml(part), "mailMerge").forEach(remove);
    Object.assign(this, outer);
    this.depth -= 1;
  }

  private async renderStory(part: string): Promise<void> {
    const root = this.pkg.xml(part);
    this.story = new Story(root, part, !this.windward, this.windward ? new TagStore(this.pkg) : null);
    this.cells = [];
    this.tagCount += this.story.tags.size;
    for (const raw of this.story.unread) this.issues.push({ type: "Verify", tag: "", message: `${UNREAD}: ${raw}` });
    for (const { tag, message } of this.story.problems) this.issue("Verify", message, tag);
    if (!this.story.tags.size) return;
    const isMain = part === this.pkg.main;
    const tops = isMain ? [child(root, "body")!] : isW(root, "footnotes") || isW(root, "endnotes") ? children(root) : [root];
    for (const top of tops) await this.runContainer(top);
    finish(root);
    if (isMain) addSections(tops[0]!);
  }

  // ---- values -----------------------------------------------------------------------------------

  private source(name: string): Source {
    const found = this.sources.get(name) ?? (this.sources.size === 1 ? this.sources.get("") : undefined) ??
      (name ? undefined : this.sources.values().next().value);
    if (found) return found;
    const have = [...this.sources.keys()].map((n) => `'${n}'`).join(", ") || "none";
    throw new DocgenError(`the template uses data source '${name}', which was not supplied (supplied: ${have})`);
  }

  /** The tag's data source, or null: many tags don't need one. */
  private tagSource(tag: Tag): Source | null {
    try {
      return this.source(tag.get("datasource"));
    } catch {
      return null;
    }
  }

  /** Values of ${ref}: name, name.path, name[1].path or @name[1] (does that row exist?). */
  private readonly resolve = async (ref: string): Promise<Item[]> => {
    const m = /^\s*(@?)([\w-]+)(?:\[(-?\d+)\])?(?:[./]([^]*))?\s*$/.exec(ref);
    const variable = m && this.variables.get(m[2]!);
    if (!variable) throw new DocgenError(`the variable \${${ref}} is not defined; pass it as a parameter`);
    let items = variable.items;
    if (variable.index !== undefined || m[3] !== undefined) {
      const i = (variable.index ?? 0) + Number(m[3] ?? 0);
      items = i >= 0 && i < items.length ? [items[i]] : [];
    }
    if (m[1]) return [items.length > 0];
    // Both ${order.item} and ${order./item} are written; the path starts at the record.
    const path = m[4]?.replace(/^\/(?!\/)/, "").replace(/^\/\//, ".//");
    if (path === undefined) return items;
    const out: Item[] = [];
    for (const item of items) {
      if (variable.source) out.push(...(await variable.source.child(item, path, this.resolve)));
      else if (isJsonContainer(item)) out.push(...(await new JsonPath(path).find(item)));
      else throw new DocgenError(`'.${path}' can't be read from a plain value`);
    }
    return out;
  };

  /** The record that the innermost loop is at. A loop over plain values has none, so then it is the one around it. */
  private get current(): Item {
    return this.context.findLast(isElement);
  }

  protected formula(text: string, source: Source | null): Promise<unknown> {
    return new Formula(text, {
      resolve: async (ref) => (await this.resolve(ref)).map(scalar),
      data: async (select) => (await (source ?? this.source("")).query(select, this.resolve, this.current)).map(scalar),
      totals: this.totals,
    }).evaluate();
  }

  private readonly refText = async (ref: string): Promise<string> => toText(scalar((await this.resolve(ref))[0]));

  /**
   * Evaluate a select and return its raw values. '!' forces a query, '=' an equation and a single quote literal text.
   * Without one of those, the kind of select is worked out from its text, like Windward's designer does.
   */
  protected async evaluate(text: string, tag: Tag, mode: Mode = "value"): Promise<Item[]> {
    const source = this.tagSource(tag);
    const { kind, body } = this.classify(text, source, mode);
    const own = kind === "query" && /^\(*\$\{/.test(body) ? this.sourceOf(body.replace(/^\(+/, ""), tag) : null;
    if (own) return own.query(body, this.resolve, this.current);
    if (kind === "equation") return listed(await this.formula(body, source));
    if (kind === "variable") return this.resolve(body);
    if (kind === "query") return (source ?? this.source(tag.get("datasource"))).query(body, this.resolve, this.current);
    return kind === "nothing" ? [] : [await replaceRefs(body, this.refText)];
  }

  protected classify(text: string, source: Source | null, mode: Mode): { kind: SelectKind; body: string } {
    let select = text.trim();
    if (select.startsWith("=")) return { kind: "equation", body: select.slice(1) };
    if (select.startsWith("'")) return { kind: "text", body: select.slice(1) };
    const forced = select.startsWith("!");
    if (forced) select = select.slice(1).trim();
    if (!select) return { kind: "nothing", body: "" };
    // '/${order}[paid]' and '/${order}/item' are written for '${order}[paid]' and '${order}/item'. In text a slash is a slash.
    if (mode !== "value") select = select.replace(/(^|[\s(])\/+(?=\$\{[^{}]*\}\s*[[/])/g, "$1");
    const whole = /^\$\{([^{}]*)\}$/.exec(select);
    if (whole) return { kind: "variable", body: whole[1]! };
    // A path below a record, such as ${order}/item[@code='a']. In a condition, what follows the path decides.
    const below = /^\$\{([^{}/.]*)\}\s*[./]([^]+)$/.exec(select);
    const outside = below?.[2]!.replace(/\[[^\]]*\]/g, "");
    if (below && this.isNode(below[1]!) && (mode !== "condition" || !/[=<>]/.test(outside!))) {
      return { kind: "variable", body: `${below[1]}.${below[2]}` };
    }
    if (forced || mode === "query" || looksLikeQuery(select, source)) return { kind: "query", body: select };
    const mayBeXPath = !source || source.kind === "xml";
    // A record or value with a test, such as ${order.total}[. > 5].
    if (mayBeXPath && /^\$\{[^{}]*\}\s*\[[^]*[=<>(][^]*\]/.test(select) && isXPath(select)) return { kind: "query", body: select };
    if (mode === "condition" && mayBeXPath && !isEquation(select) && isXPath(select)) return { kind: "query", body: select };
    return { kind: mode === "condition" || /^[\d.]+$/.test(select) ? "equation" : "text", body: select };
  }

  protected isNode(name: string): boolean {
    const variable = this.variables.get(name);
    return Boolean(variable?.source && variable.items.length && typeof variable.items[0] === "object");
  }

  /** The source for items that a select returned: a variable's own source, or the tag's. */
  private sourceOf(select: string, tag: Tag): Source | null {
    const name = /^\s*!?\s*\$\{\s*([\w-]+)/.exec(select)?.[1];
    return (name && this.variables.get(name)?.source) || this.tagSource(tag);
  }

  private async value(select: string, tag: Tag): Promise<unknown> {
    return scalar((await this.evaluate(select, tag))[0]);
  }

  private async condition(select: string, tag: Tag): Promise<boolean> {
    const found = (await this.evaluate(select, tag, "condition"))[0];
    const value = scalar(found);
    if (value === null) return false;
    if (toText(value).trim() === "") {
      // The node is there but empty: true, unless the tag says notEmpty.
      return (isElement(found) && children(found).length > 0) || tag.get("notempty").toLowerCase() !== "true";
    }
    // A query, or a path such as /order/reply, asks only whether something was found, also when that is 'No' or 0.
    return select.trim().startsWith("!") || (this.sourceOf(select, tag)?.kind === "xml" && isPath(select) && typeof found !== "boolean" && typeof found !== "number") || truthy(value);
  }

  // ---- blanks that have only a name -----------------------------------------------------------------

  /** Where to look for a name: the current records, then variables, then the data sources. */
  private scopes(): Scope[] {
    const current = [...this.context].reverse().map((item) => ({ items: [item] }));
    const variables = [...this.variables].map(([name, { items, index }]) => ({ name, items: index === undefined ? items : [items[index]] }));
    const sources = [...this.sources].flatMap(([name, { root }]) => (root === undefined ? [] : [{ name, items: [root] }]));
    return [...current, ...variables, ...sources];
  }

  /** The value for a blank, or undefined, with an issue, when it has to stay as it is. */
  protected blankValue(names: string[], raw: string): unknown {
    const report = (type: IssueType, message: string): void => void this.issues.push({ type, message, tag: raw });
    let found: Item[] | null = null;
    try {
      const scopes = this.scopes();
      for (const name of names) found ??= name ? findByName(name, scopes) : null;
    } catch (error) {
      if (!(error instanceof DocgenError)) throw error;
      report("Select", error.message);
      return undefined;
    }
    if (!found?.length) {
      report("NodeDoesNotExist", `the data has nothing named '${names[0]}', so this was left as it is`);
      return undefined;
    }
    if (isContainer(found[0])) {
      report("Select", `'${names[0]}' is a group of values in the data, not one value, so this was left as it is`);
      return undefined;
    }
    if (found.length > 1) report("Select", `the data has ${found.length} values for '${names[0]}'; the first was used`);
    return scalar(found[0]);
  }

  private blank(tag: Tag, marker: Element, at: Place): Element[] {
    const original = this.story.originals.get(markerId(marker))?.map(clone);
    const asItWas = (): Element[] => original ?? textRuns(tag.raw, at.near, at.format);
    const value = this.blankValue([tag.get("name"), tag.get("title")], tag.raw);
    if (value === undefined) return asItWas();
    const runs = (text: string, format: Element | null): Element[] => textRuns(text, at.near, format);
    try {
      if (original && tag.get("control")) fillControl(original[0]!, value, runs);
      else if (original && tag.get("form")) return fillFormField(original, tag.get("form"), value, runs);
      else return runs(blankText(tag, value), at.format);
      return original;
    } catch (error) {
      if (!(error instanceof DocgenError)) throw error;
      this.issue("Type", error.message, tag);
      return this.story.originals.get(markerId(marker))!.map(clone);
    }
  }

  private pdf(template: Uint8Array): Promise<Uint8Array> {
    // Names from form designers look like 'form1[0].page1[0].LastName[0]', so the last part alone also counts.
    const value = (name: string): unknown => this.blankValue([name, name.split(".").at(-1)!], name);
    return fillPdf(template, value, (tag, message) => this.issues.push({ type: "Type", message, tag }));
  }

  /** {{#name}} or TableStart:name: once for each record, or once if the value is true. */
  private async *section(group: Group): AsyncGenerator<number> {
    const { tag, separators } = group;
    const name = tag.get("name");
    const found = findByName(name, this.scopes());
    if (!found) this.issue("NodeDoesNotExist", `the data has nothing named '${name}'`, tag);
    const items = records(found ?? []).filter((item) => isContainer(item) || (scalar(item) !== null && scalar(item) !== ""));
    const only = items.length === 1 && !isContainer(items[0]) ? scalar(items[0]) : null;
    const no = only !== null && !isYes(only) && !truthy(only);
    const shown = tag.get("inverse") ? items.length > 0 && !no ? [] : [null] : no ? [] : items;
    for (const item of shown) {
      if (item !== null) this.context.push(item);
      yield 0;
      if (item !== null) this.context.pop();
    }
    if (!shown.length && separators.length) yield 1;
  }

  private issue(type: IssueType, message: string, tag: Tag): void {
    this.issues.push({ type, message, tag: tag.raw });
  }

  // ---- groups: forEach, if, switch, link -----------------------------------------------------------

  /** Yields the number of the segment to output, once for each output, with variables set. */
  protected async *choices(group: Group): AsyncGenerator<number> {
    const { tag, separators } = group;
    if (tag.name === "foreach") {
      yield* this.loop(tag);
    } else if (tag.name === "section") {
      yield* this.section(group);
    } else if (tag.name === "if") {
      if (await this.condition(tag.select, tag)) yield 0;
      else if (separators.length) yield 1;
    } else if (tag.name === "switch") {
      let fallback = 0;
      for (const [i, marker] of separators.entries()) {
        const option = this.story.tag(marker);
        if (!option.enabled) continue;
        if (option.get("defaultcase").toLowerCase() === "true") {
          fallback = i + 1;
        } else if (await this.condition(option.select, option)) {
          yield i + 1;
          return;
        }
      }
      if (fallback) yield fallback;
    } else {
      yield 0;
    }
  }

  private async *loop(tag: Tag): AsyncGenerator<number> {
    const items = unwrapArray(await this.evaluate(tag.select, tag, "query"));
    const begin = Math.max(wholeNumber(tag, "begin", 0), 0);
    const end = Math.min(wholeNumber(tag, "end", items.length - 1), items.length - 1);
    const step = Math.max(wholeNumber(tag, "step", 1), 1);
    const name = tag.get("var") || "varName1";
    const status = tag.get("varstatus");
    const saved = [name, status].filter(Boolean).map((n) => [n, this.variables.get(n)] as const);
    const source = this.sourceOf(tag.select, tag);
    for (let i = begin, count = 1; i <= end; i += step, count++) {
      this.variables.set(name, { items, index: i, source });
      if (status) this.variables.set(status, { items: [{ index: i, count, first: count === 1, last: i + step > end }] });
      this.context.push(items[i]);
      yield 0;
      this.context.pop();
    }
    for (const [n, variable] of saved) {
      if (variable) this.variables.set(n, variable);
      else this.variables.delete(n);
    }
  }

  // ---- blocks ------------------------------------------------------------------------------------------

  private async runContainer(container: Element): Promise<void> {
    const outer = this.canBreak;
    this.canBreak = isW(container, "body") && this.depth === 1; // Word has sections only there
    const blocks = children(container).filter((c) => !isW(c, "tcPr") && !isW(c, "sectPr"));
    blocks.forEach(remove);
    const section = child(container, "sectPr") ?? null;
    for (const block of await this.runBlocks(blocks)) container.insertBefore(block, section);
    this.canBreak = outer;
  }

  /**
   * Process paragraphs and tables in document order. The text between two tags is treated as a stream, so a region may
   * start and end in the middle of paragraphs. Where two cut paragraphs meet they are joined.
   */
  private async runBlocks(blocks: Element[]): Promise<Element[]> {
    const pending = [...blocks];
    const out: Element[] = [];
    for (let block = pending.shift(); block; block = pending.shift()) {
      if (isW(block, "tbl")) {
        if (await this.runTable(block)) out.push(block);
        continue;
      }
      if (!isW(block, "p")) {
        out.push(block);
        continue;
      }
      const cut = await this.runParagraph(block);
      if (!cut) {
        out.push(block);
      } else if ("blocks" in cut.stop) { // an imported document
        if (hasContent(block)) out.push(block);
        out.push(...cut.stop.blocks);
        cut.rest.removeAttribute(OUTPUT);
        pending.unshift(mark(cut.rest, CONTROL));
      } else {
        const { group } = cut.stop;
        const { segments, tail } = cutSegments(group, cut.rest, pending);
        let current = mark(block, CONTROL);
        let count = 0;
        for await (const choice of this.choices(group)) {
          const piece = await this.runBlocks(segments[choice]!.map(clone));
          const type = breakOf(group.tag);
          if (type && this.canBreak) {
            current.setAttribute(SECTION, type);
            out.push(current);
            current = piece[0]!;
          } else {
            if (type && count) prependRun(piece[0]!, this.pageBreak(piece[0]!, group.tag));
            current = join(current, piece[0]!);
          }
          count += 1;
          if (piece.length > 1) {
            out.push(current, ...piece.slice(1, -1));
            current = piece.at(-1)!;
          }
        }
        pending.unshift(mark(join(current, tail), CONTROL));
      }
    }
    return out;
  }

  /** For a loop in a place that can't have sections, such as a header, or inside one paragraph. */
  private pageBreak(p: Element, tag: Tag): Element {
    if (breakOf(tag) !== "nextPage") this.issue("Verify", `break='${tag.get("break")}' was output as a page break`, tag);
    const run = makeW(p, "r");
    append(run, makeW(p, "br", { type: "page" }));
    return run;
  }

  // ---- paragraphs -----------------------------------------------------------------------------------------

  /**
   * Process a paragraph in place. It stops early at an open tag whose close tag is in a later block, or at an imported
   * document; then the unprocessed part is returned as a paragraph of its own.
   */
  private async runParagraph(p: Element): Promise<{ stop: Stop; rest: Element } | null> {
    const nodes = children(p).filter((c) => !isW(c, "pPr"));
    nodes.forEach(remove);
    const { done, stop, rest } = await this.runNodes(nodes, p, true);
    append(p, ...done);
    return stop ? { stop, rest: paragraphLike(p, rest) } : null;
  }

  private async runNodes(nodes: Element[], p: Element, blocksAllowed = false): Promise<{ done: Element[]; stop?: Stop; rest: Element[] }> {
    const pending = [...nodes];
    const done: Element[] = [];
    for (let node = pending.shift(); node; node = pending.shift()) {
      if (!isMarker(node)) {
        await this.runInline(node, p);
        done.push(node);
        continue;
      }
      const tag = this.story.tag(node);
      const { group } = tag;
      if (!group) {
        if (!tag.enabled) {
          mark(p, CONTROL);
          continue;
        }
        const made = await this.runSingle(tag, node, p, blocksAllowed);
        if (!Array.isArray(made)) return { done, stop: made, rest: pending };
        done.push(...made);
        continue;
      }
      mark(p, CONTROL);
      const close = pending.indexOf(pending.find((n) => isMarker(n) && markerId(n) === markerId(group.close))!);
      if (close < 0) {
        if (!blocksAllowed) throw new DocgenError(`${tag.raw} and its close tag are in places that can't be combined`);
        return { done, stop: { group }, rest: pending };
      }
      const inside = pending.splice(0, close + 1).slice(0, -1);
      const separators = new Set(group.separators.map(markerId));
      const segments: Element[][] = [[]];
      for (const n of inside) {
        if (isMarker(n) && separators.has(markerId(n))) segments.push([]);
        else segments.at(-1)!.push(n);
      }
      const made: Element[] = [];
      let chosen = false;
      for await (const choice of this.choices(group)) {
        if (chosen && breakOf(tag)) made.push(this.pageBreak(p, tag));
        chosen = true;
        made.push(...(await this.runNodes(segments[choice]!.map(clone), p)).done);
      }
      const cell = this.cells.at(-1);
      if (!chosen && cell && tag.name === "if" && tag.get("deleterow").toLowerCase() !== "false") cell.falseIf = true;
      done.push(...(tag.name === "link" ? await this.link(tag, made, p) : made));
    }
    return { done, rest: [] };
  }

  /** Text boxes, tagged drawings, and tags inside links. */
  private async runInline(node: Element, p: Element): Promise<void> {
    for (const box of allW(node, "txbxContent")) if (!ancestor(box, "txbxContent")) await this.runContainer(box);
    for (const props of all(node, (el) => el.hasAttribute(DRAWING_TAG))) {
      const tag = this.story.tags.get(props.getAttribute(DRAWING_TAG)!)!;
      props.removeAttribute(DRAWING_TAG);
      if (tag.enabled) await this.runDrawing(tag, parent(props)!);
    }
    const nodes = children(node);
    if (nodes.some(isMarker)) {
      nodes.forEach(remove);
      append(node, ...(await this.runNodes(nodes, p)).done);
    }
  }

  private async link(tag: Tag, nodes: Element[], p: Element): Promise<Element[]> {
    const url = toText(await this.value(tag.select || tag.get("url"), tag));
    if (!url) return nodes;
    const link = makeW(p, "hyperlink");
    if (url.startsWith("#")) {
      setW(link, "anchor", url.slice(1));
    } else if (isUrl(url)) {
      link.setAttributeNS(R, "r:id", this.addLink(url));
    } else {
      this.issue("Verify", `'${url}' is not a link that can be used`, tag);
      return nodes;
    }
    append(link, ...nodes);
    return [link];
  }

  private readonly addLink = (url: string): string => this.pkg.addRel(this.story.part, R + "/hyperlink", url, true);

  // ---- single tags -------------------------------------------------------------------------------------------

  protected async runSingle(tag: Tag, marker: Element, p: Element, blocksAllowed: boolean): Promise<Element[] | { blocks: Element[] }> {
    const format = child(marker, "rPr") ?? null;
    const at: Place = { near: p, format, blocksAllowed };
    switch (tag.name) {
      case "set":
      case "query": {
        mark(p, CONTROL);
        const items = tag.select ? await this.evaluate(tag.select, tag, tag.name === "set" ? "value" : "query") : [];
        this.variables.set(tag.get("var") || "varName1", { items, source: tag.select ? this.sourceOf(tag.select, tag) : null });
        return [];
      }
      case "out":
        mark(p, OUTPUT);
        return this.out(tag, at);
      case "import":
        mark(p, OUTPUT);
        return this.import(tag, at);
      case "blank":
        mark(p, OUTPUT);
        return this.blank(tag, marker, at);
      case "bookmark": {
        const name = toText(await this.value(tag.select || tag.get("name"), tag)).replace(/[^\p{L}\p{N}_]/gu, "_").slice(0, 40);
        const id = String(100_000 + Number(markerId(marker)));
        return [makeW(p, "bookmarkStart", { id, name: name || "bookmark" }), makeW(p, "bookmarkEnd", { id })];
      }
      default:
        throw new DocgenError(`the tag <wr:${tag.name}> is not supported`);
    }
  }

  private async shown(tag: Tag, values: Item[]): Promise<boolean> {
    const display = tag.get("display");
    if (["", "always"].includes(display.toLowerCase())) return true;
    if (display.toLowerCase() === "notnull") return values.length > 0;
    if (display.toLowerCase() === "notempty") return toText(scalar(values[0])) !== "";
    return truthy(await this.formula(display.replace(/^=/, ""), this.tagSource(tag)));
  }

  private async out(tag: Tag, at: Place): Promise<Element[] | { blocks: Element[] }> {
    const values = await this.evaluate(tag.select, tag);
    const value = scalar(values[0]) ?? tag.attrs.get("default") ?? null;
    if (tag.get("var")) this.variables.set(tag.get("var"), { items: value === null ? [] : [value] });
    if (value !== null && !(await this.shown(tag, values))) return [];
    const type = tag.get("type").toUpperCase();
    if (value !== null) {
      if (type === "BITMAP") return [this.pictureRun(tag, decode(tag, value), at.near)];
      if (type === "BASE64_TEMPLATE") return this.document(tag, decode(tag, value), at);
      if (type === "HEX_TEMPLATE") return this.document(tag, new Uint8Array(Buffer.from(toText(value), "hex")), at);
      if (type === "TEMPLATE") return this.html(toText(value), at);
      if (type === "PDF" || type === "SVG") throw new DocgenError(`out tags of type ${type} are not supported yet: ${tag.raw}`);
    }
    await this.applyConditions(tag);
    if (value === null) return [];
    const { text, color } = this.format(tag, value, type);
    return textRuns(text, at.near, at.format, color);
  }

  private format(tag: Tag, value: unknown, type: string): { text: string; color?: string } {
    const spec = parseFormat(tag.get("format"));
    const pattern = spec["format"] || tag.get("pattern");
    const category = spec["category"] ?? "";
    const text = toText(value);
    if (type === "NUMBER" || (!type && pattern && ["number", "currency", "percentage"].includes(category))) {
      const n = toNumber(value);
      if (n !== null) return formatNumber(n, pattern);
      if (type && text.trim()) this.issue("Type", `'${text}' is not a number`, tag);
    } else if (type === "DATE" || type === "BOTH" || (!type && ["date", "time"].includes(category))) {
      const d = toDate(value) ?? toDate(toNumber(value));
      if (d) return { text: formatDate(d, pattern) };
      if (text.trim()) this.issue("Type", `'${text}' is not a date`, tag);
    }
    return { text };
  }

  /** condition='=test::cellcolor!!c0c0ff::true;;...': the first test that is true applies. */
  private async applyConditions(tag: Tag): Promise<void> {
    for (const rule of tag.get("condition").split(";;").filter(Boolean)) {
      const [test = "", action = "", stop = ""] = rule.split("::");
      if (!truthy(await this.formula(test.replace(/^=/, ""), this.tagSource(tag)))) continue;
      const [name = "", value = ""] = action.split("!!");
      const color = value.replace(/^#/, "").toUpperCase();
      const cell = this.cells.at(-1);
      if (name.toLowerCase() !== "cellcolor" || !/^[0-9A-F]{6}$/.test(color)) {
        this.issue("Formatting", `conditional format '${name}' is not supported`, tag);
      } else if (cell) {
        shade(cell.element, color);
      }
      if (stop.toLowerCase() !== "false") break;
    }
  }

  private html(text: string, at: Place): Element[] {
    return /<[a-zA-Z/!]|&#?\w+;/.test(text) ? htmlRuns(text, at.near, at.format, this.addLink) : textRuns(text, at.near, at.format);
  }

  // ---- imports, pictures and charts ----------------------------------------------------------------------------

  private async import(tag: Tag, at: Place): Promise<Element[] | { blocks: Element[] }> {
    const values = await this.evaluate(tag.select, tag);
    if (!(await this.shown(tag, values))) return [];
    let failure: unknown;
    for (const filename of [toText(scalar(values[0])), tag.get("default")].filter(Boolean)) {
      let data;
      try {
        data = await this.load(filename);
      } catch (error) {
        failure ??= error;
        continue;
      }
      const type = tag.get("type").toUpperCase();
      this.imports.push({ type: type || "TEMPLATE", tag: tag.raw, filename });
      if (type === "BITMAP" || (!type && /\.(png|jpe?g|gif|bmp|tiff?)$/i.test(filename))) return [this.pictureRun(tag, data, at.near)];
      if (type === "TXT" || (!type && /\.txt$/i.test(filename))) return textRuns(new TextDecoder().decode(data), at.near, at.format);
      return this.document(tag, data, at);
    }
    if (failure) throw failure;
    return [];
  }

  private async load(name: string): Promise<Uint8Array> {
    if (!this.loader) throw new DocgenError(`file imports are turned off, so '${name}' was not read`);
    return this.loader(name);
  }

  private async document(tag: Tag, data: Uint8Array, at: Place): Promise<Element[] | { blocks: Element[] }> {
    if (data[0] !== 0x50 || data[1] !== 0x4b) return this.html(new TextDecoder().decode(data), at); // not a zip file
    const guest = new Package(data);
    await this.renderPackage(guest);
    const blocks = importBlocks(guest, this.pkg, this.story.part);
    if (at.blocksAllowed) return { blocks };
    this.issue("Verify", "a document imported in the middle of other tags was inserted as text", tag);
    return blocks.flatMap((b) => allW(b, "p")).flatMap((p) =>
      textRuns(allW(p, "t").map((t) => t.textContent).join("") + "\n", at.near, at.format));
  }

  private addImage(tag: Tag, data: Uint8Array): { rel: string; cx: number; cy: number } {
    let size;
    try {
      size = imageSize(data);
    } catch (error) {
      throw new DocgenError(`the picture for ${tag.raw} can't be read`, { cause: error });
    }
    const type = size.type ?? "";
    if (!IMAGE_TYPES[type]) throw new DocgenError(`the picture for ${tag.raw} is a ${type} file; use ${Object.keys(IMAGE_TYPES).join(", ")}`);
    const part = this.pkg.addPart(`word/media/docgen{}.${type}`, data, IMAGE_TYPES[type]);
    const scale = 914_400 / resolution(data, type);
    return {
      rel: this.pkg.addRel(this.story.part, R + "/image", "/" + part),
      cx: Math.max(Math.trunc(size.width * scale), 1), cy: Math.max(Math.trunc(size.height * scale), 1),
    };
  }

  private pictureRun(tag: Tag, data: Uint8Array, near: Element): Element {
    let { rel, cx, cy } = this.addImage(tag, data);
    const width = wholeNumber(tag, "width", 0) * EMU_PER_TWIP;
    const height = wholeNumber(tag, "height", 0) * EMU_PER_TWIP;
    const mode = tag.get("image-size");
    if (mode === "specified" && width && height) [cx, cy] = [width, height];
    else if (width && mode !== "specified-height") [cx, cy] = [width, Math.floor((cy * width) / cx)];
    else if (height) [cx, cy] = [Math.floor((cx * height) / cy), height];
    const run = parseXml(
      `<w:r xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:r="${R}"><w:drawing>` +
      `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="Picture"/>` +
      `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rel}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm>` +
      `<a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
      `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`);
    return near.ownerDocument!.importNode(run, true) as Element;
  }

  /** A tag in the alt text of a chart or picture. */
  protected async runDrawing(tag: Tag, frame: Element): Promise<void> {
    if (tag.name === "chart") return this.chart(tag, frame);
    if (tag.name !== "out" && tag.name !== "import") throw new DocgenError(`<wr:${tag.name}> can't be used on a drawing`);
    const value = await this.value(tag.select, tag);
    if (value === null) {
      const drawing = ancestor(frame, "drawing");
      if (drawing) remove(drawing);
      return;
    }
    const blip = all(frame, (el) => is(el, A, "blip"))[0];
    if (!blip) return this.issue("Verify", "the tagged drawing is not a picture", tag);
    let { rel, cx, cy } = this.addImage(tag, tag.name === "import" ? await this.load(toText(value)) : decode(tag, value));
    blip.setAttributeNS(R, "r:embed", rel);
    children(blip).filter((el) => is(el, A, "extLst")).forEach(remove);
    for (const crop of all(frame, (el) => is(el, A, "srcRect"))) for (const side of ["l", "t", "r", "b"]) crop.removeAttribute(side);
    const extent = child(frame, "extent", WP);
    if (extent && tag.get("image-size") !== "bitmap") { // fit inside the placeholder, keeping proportions
      const ratio = Math.min(Number(extent.getAttribute("cx")) / cx, Number(extent.getAttribute("cy")) / cy);
      [cx, cy] = [Math.trunc(cx * ratio), Math.trunc(cy * ratio)];
    }
    for (const el of all(frame, (e) => e === extent || (is(e, A, "ext") && e.hasAttribute("cx")))) {
      el.setAttribute("cx", String(cx));
      el.setAttribute("cy", String(cy));
    }
  }

  private async chart(tag: Tag, frame: Element): Promise<void> {
    const ref = all(frame, (el) => is(el, C, "chart"))[0];
    const rel = ref && this.pkg.rel(this.story.part, ref.getAttributeNS(R, "id") ?? "");
    if (!rel) return this.issue("Verify", "the chart tag is not on a Word chart, so it was left as it is", tag);
    if (tag.get("graph1-select")) this.issue("Verify", "only the first graph of a combined chart was filled", tag);
    const select = tag.get("graph0-select");
    const items = unwrapArray(await this.evaluate(select, tag, "query"));
    const source = this.sourceOf(select, tag);
    const saved = this.variables.get("series");
    const seriesSelect = tag.get("graph0-series-select");
    const totals = new Map<string, Map<string, number>>();
    for (let index = 0; index < items.length; index++) {
      this.variables.set("series", { items, index, source });
      const name = refsIn(seriesSelect).length ? toText(await this.value(seriesSelect, tag)) : "";
      const category = toText(await this.value(tag.get("graph0-data0-select"), tag));
      const amount = toNumber(await this.value(tag.get("graph0-data1-select"), tag));
      if (amount === null) continue;
      const points = totals.get(name) ?? new Map<string, number>();
      totals.set(name, points.set(category, (points.get(category) ?? 0) + amount));
    }
    if (saved) this.variables.set("series", saved);
    else this.variables.delete("series");
    if (!totals.size) this.issue("Select", "the chart has no data", tag);
    const series: Series[] = [...totals].map(([name, points]) => ({ name, points: [...points] }));

    // Every chart needs its own part, because a loop outputs the same drawing many times.
    const old = this.pkg.target(this.story.part, rel);
    const root = parseXml(this.pkg.bytes(old));
    fillChart(root, series.length ? series : [{ name: "", points: [] }], tag.get("graph0-data0-type").toLowerCase() === "date");
    const added = this.pkg.addPart("word/charts/docgen{}.xml", root, this.pkg.contentType(old)!);
    copyPartRels(this.pkg, old, this.pkg, added, (part) => part, "/package");
    ref.setAttributeNS(R, "r:id", this.pkg.addRel(this.story.part, R + "/chart", "/" + added));
  }

  // ---- tables ----------------------------------------------------------------------------------------------------

  /** Returns false when no row is left. */
  private async runTable(table: Element): Promise<boolean> {
    const rows = children(table).filter((c) => isW(c, "tr") || isW(c, "sdt"));
    rows.forEach(remove);
    const result = await this.runRows(rows);
    append(table, ...result);
    return result.length > 0;
  }

  private async runRows(rows: Element[]): Promise<Element[]> {
    const pending = [...rows];
    const out: Element[] = [];
    for (let row = pending.shift(); row; row = pending.shift()) {
      const current = row;
      const starts = markersIn(row).filter((m) => {
        const { group } = this.story.tag(m);
        return group?.inRows && markerId(group.open) === markerId(m) && ancestor(m, "tr") === current;
      });
      const here = new Set(markersIn(row).map(markerId));
      // Tags that go on in other rows come first; those that begin and end in this row are then done in each copy of it.
      const start = starts.find((m) => !here.has(markerId(this.story.tag(m).group!.close))) ?? starts[0];
      const group = start && this.story.tag(start).group;
      if (!group) {
        if (row.hasAttribute(SYNTHETIC)) continue;
        if (!isW(row, "tr") || (await this.runCells(row))) out.push(row);
        continue;
      }
      if (breakOf(group.tag)) this.issue("Verify", "a page break between the rows of a table was left out", group.tag);
      const region = [row];
      while (!markersIn(region.at(-1)!).some((m) => markerId(m) === markerId(group.close))) {
        const following = pending.shift();
        // The close tag is in a row that an enclosing tag handles separately.
        if (!following) throw new DocgenError(`${group.tag.raw} has its close tag in a table row that other tags repeat or remove separately`);
        region.push(following);
      }
      if (region.length === 1) {
        out.push(...(await this.oneRow(row, group)));
      } else {
        const { made, back } = await this.manyRows(region, group);
        out.push(...made);
        pending.unshift(...back);
      }
    }
    return out;
  }

  /** Open and close tag are in different cells of the same row. */
  private async oneRow(row: Element, group: Group): Promise<Element[]> {
    const { tag } = group;
    if (tag.name === "foreach" && tag.get("order").toLowerCase() === "column") return this.columns(row, group);
    const out: Element[] = [];
    let chosen = false;
    for await (const choice of this.choices(group)) {
      chosen = true;
      const piece = clone(row);
      if (group.separators.length) keepSegment(piece, group, choice);
      dropMarkers(piece, group);
      out.push(...(await this.runRows([piece])));
    }
    if (!chosen && tag.name !== "foreach") {
      // Only the row's other cells are left. If they are empty too, the row goes, unless the tag says deleteRow='false'.
      keepSegment(row, group, -1);
      dropMarkers(row, group);
      out.push(...(await this.runRows([row])).filter((r) => hasContent(r) || tag.get("deleterow").toLowerCase() === "false"));
    }
    return out;
  }

  private async columns(row: Element, group: Group): Promise<Element[]> {
    this.issue("Verify", "order='column' repeats the cells of this row only; other rows are not widened", group.tag);
    const cells = children(row).filter((c) => isW(c, "tc"));
    const holding = (id: string): number => cells.findIndex((c) => markersIn(c).some((m) => markerId(m) === id));
    const [from, to] = [holding(markerId(group.open)), holding(markerId(group.close))];
    dropMarkers(row, group);
    const done: Element[] = [];
    for (const cell of cells.slice(0, from)) await this.runCell(cell);
    for await (const _ of this.choices(group)) {
      for (const cell of cells.slice(from, to + 1).map(clone)) {
        await this.runCell(cell);
        done.push(cell);
      }
    }
    before(cells[from]!, ...done);
    cells.slice(from, to + 1).forEach(remove);
    for (const cell of cells.slice(to + 1)) await this.runCell(cell);
    return children(row).some((c) => isW(c, "tc")) ? [row] : [];
  }

  /**
   * Tags in different rows. Each row goes to the branch where its first content is. A row such as '[:forEach] Totals' has
   * content only after the close tag, so it is output once, after the region. Rows that hold nothing but tags are dropped,
   * except the row of a closing forEach, which stays as a blank row unless it says deleteRow='true'.
   */
  private async manyRows(region: Element[], group: Group): Promise<{ made: Element[]; back: Element[] }> {
    const ids = new Set(groupMarkers(group).map(markerId));
    const extra: Element[] = [];
    const back: Element[] = [];
    const segments: Element[][] = [[]];
    let place = "before" as Where;
    for (const row of region) {
      if (group.separators.some((m) => markersIn(row).some((el) => markerId(el) === markerId(m)))) {
        place = this.splitBranches(row, group, segments, place, extra, back);
        continue;
      }
      const places: Where[] = [];
      const inRow = new Set(markersIn(row).map(markerId));
      // The text in a pair that is all in this row counts by itself.
      const isEmptyPair = (el: Element): boolean => inRow.has(markerId(this.story.tag(el).group?.close ?? el)) && this.story.tag(el).group !== null;
      let closes = false;
      let tagged = false;
      for (const el of all(row, (e) => isMarker(e) || isW(e, "r"))) {
        if (isMarker(el) && ids.has(markerId(el))) {
          tagged = true;
          if (markerId(el) === markerId(group.close)) {
            closes = true;
            if (!places.some((p) => typeof p === "number")) this.moveClosers(row, el, segments.at(-1)!);
            place = "after";
          } else if (markerId(el) === markerId(group.open)) {
            place = 0;
          } else {
            place = segments.push([]) - 1;
          }
        } else if (hasContent(el) || (isMarker(el) && !this.story.tag(el).closing && !isEmptyPair(el))) {
          places.push(place);
        }
      }
      dropMarkers(row, group);
      const inside = places.filter((p) => typeof p === "number");
      if (new Set(inside).size > 1) {
        this.issue("Verify", "one table row belongs to two branches; it was kept in the first", group.tag);
      }
      if (inside.length || !tagged) {
        segments[inside[0] ?? (place as number)]!.push(row);
      } else if (places.includes("after")) {
        back.push(row);
      } else if (places.includes("before")) {
        extra.push(row); // e.g. a heading row that ends with [forEach]
      } else if (closes && group.tag.name === "foreach" && !row.hasAttribute(SYNTHETIC) &&
        this.story.tag(group.close).get("deleterow").toLowerCase() !== "true") {
        back.push(row);
      }
    }
    const made = await this.runRows(extra);
    for await (const choice of this.choices(group)) made.push(...(await this.runRows(segments[choice]!.map(clone))));
    return { made, back };
  }

  /**
   * A row with an 'else' or 'case' can hold the end of one branch and the start of the next, such as '[:forEach][else] None'.
   * Each branch gets a copy of the row with its own part, and tags alone get a row that is not output.
   */
  private splitBranches(row: Element, group: Group, segments: Element[][], start: Where, extra: Element[], back: Element[]): Where {
    let place = start;
    const things: { el: Element; place: Where }[] = [];
    /** The branches that have a part of this row, even an empty one. */
    const branches = new Set<number>(typeof start === "number" ? [start] : []);
    for (const el of all(row, (e) => isMarker(e) || isW(e, "r"))) {
      const id = isMarker(el) ? markerId(el) : "";
      if (id && id === markerId(group.close)) place = "after";
      else if (id && id === markerId(group.open)) place = segments.length - 1;
      else if (id && group.separators.some((m) => markerId(m) === id)) place = segments.push([]) - 1;
      else if (isMarker(el) || hasContent(el)) things.push({ el, place });
      if (typeof place === "number") branches.add(place);
    }
    const shows = (p: Where): boolean => things.some((t) => t.place === p && (!isMarker(t.el) || !this.story.tag(t.el).group));
    // Text outside the group is there whichever branch is chosen.
    const isShared = [...branches].some(shows) && (shows("before") || shows("after"));
    for (const branch of [...branches].filter((b) => isShared || things.some((t) => t.place === b))) {
      const mine = things.filter((t) => t.place === branch).map((t) => t.el);
      if (!shows(branch) && !isShared) {
        segments[branch]!.push(tagRow(mine.map(clone)));
        continue;
      }
      const piece = clone(row);
      const copies = all(piece, (e) => isMarker(e) || isW(e, "r"));
      all(row, (e) => isMarker(e) || isW(e, "r")).forEach((el, i) => {
        const thing = things.find((t) => t.el === el);
        if (thing && typeof thing.place === "number" && thing.place !== branch) remove(copies[i]!);
      });
      dropMarkers(piece, group);
      segments[branch]!.push(piece);
    }
    if (![...branches].some(shows) && things.some((t) => typeof t.place !== "number")) {
      for (const t of things) if (typeof t.place === "number") remove(t.el);
      dropMarkers(row, group);
      (shows("before") ? extra : back).push(row);
    }
    return place;
  }

  /** In '[:if][:forEach] Totals' the inner close tag must stay with the repeated rows, so it gets a row of its own. */
  private moveClosers(row: Element, close: Element, segment: Element[]): void {
    const markers = markersIn(row);
    const moved = markers.slice(0, markers.indexOf(close)).filter((m) => {
      const { group } = this.story.tag(m);
      return group?.inRows && !markers.some((o) => markerId(o) === markerId(group.open));
    });
    if (moved.length) segment.push(tagRow(moved));
  }

  /** Process the cells of a row. Returns false when a false 'if' left the row empty. */
  private async runCells(row: Element): Promise<boolean> {
    let falseIf = false;
    for (const cell of allW(row, "tc")) {
      // Cells of tables inside this row are reached through their own table.
      if (ancestor(cell, "tr") === row) falseIf = (await this.runCell(cell)) || falseIf;
    }
    return !falseIf || hasContent(row);
  }

  private async runCell(element: Element): Promise<boolean> {
    const cell: Cell = { element, falseIf: false };
    this.cells.push(cell);
    await this.runContainer(element);
    this.cells.pop();
    return cell.falseIf;
  }
}

/** Where something in a table row is: in a branch, or before or after the whole group. */
type Where = number | "before" | "after";

/** Where a tag stands: an element of the same document, the format of its text, and whether blocks may go there. */
export interface Place {
  near: Element;
  format: Element | null;
  blocksAllowed: boolean;
}

// ---- helpers ---------------------------------------------------------------------------------------------------------

const listed = (value: unknown): Item[] => (Array.isArray(value) ? flatten(value) : value === null || value === undefined ? [] : [value]);

/** A JsonPath that points at an array means its elements. */
const unwrapArray = (items: Item[]): Item[] => (items.length === 1 && Array.isArray(items[0]) ? items[0] : items);

function wholeNumber(tag: Tag, name: string, fallback: number): number {
  const text = tag.get(name);
  if (!text) return fallback;
  const n = toNumber(text);
  if (n === null) throw new DocgenError(`${name}='${text}' is not a number: ${tag.raw}`);
  return Math.trunc(n);
}

const QUERIES: Record<SourceKind, RegExp> = {
  sql: /^(select|with|exec|execute|call)\s/i,
  json: /^\$(\.|\[|$)/,
  xml: /^(\.{0,2}\/{1,2}[\w@*.]|\(+\s*\/|[a-z-]+\([^]*\)$)/,
};

/** Without a source, any kind of query counts, so that a missing source is reported. */
function looksLikeQuery(select: string, source: Source | null): boolean {
  return source ? QUERIES[source.kind].test(select) : Object.values(QUERIES).some((q) => q.test(select));
}

function decode(tag: Tag, value: unknown): Uint8Array {
  if (value instanceof Uint8Array) return value;
  const text = toText(value).replace(/\s+/g, "");
  if (!/^[A-Za-z0-9+/]*={0,2}$/.test(text) || text.length % 4) throw new DocgenError(`the data for ${tag.raw} is not base64`);
  return new Uint8Array(Buffer.from(text, "base64"));
}

/** Dots per inch as stored in a PNG or JPEG file; 96 when there is none. */
function resolution(data: Uint8Array, type: string): number {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  let dpi = 0;
  if (type === "png") {
    for (let at = 8; at + 21 <= data.length; at += 12 + view.getUint32(at)) {
      const chunk = String.fromCharCode(...data.subarray(at + 4, at + 8));
      if (chunk === "IDAT") break;
      if (chunk === "pHYs" && data[at + 16] === 1) dpi = view.getUint32(at + 8) * 0.0254;
    }
  } else if (type === "jpg" && data.length > 18 && String.fromCharCode(...data.subarray(6, 10)) === "JFIF") {
    dpi = view.getUint16(14) * (data[13] === 2 ? 2.54 : data[13] === 1 ? 1 : 0);
  }
  return dpi >= 20 && dpi <= 2400 ? dpi : 914_400 / EMU_PER_PIXEL;
}

const BREAKS: Record<string, string> = { page: "nextPage", odd: "oddPage", even: "evenPage" };
/** The kind of section that a loop starts for each record, or nothing. */
const breakOf = (tag: Tag): string | undefined => (tag.name === "foreach" ? BREAKS[tag.get("break").toLowerCase()] : undefined);

/** On a paragraph: the section ends here, and this is how the next one starts. */
const SECTION = "docgen-section";

function prependRun(p: Element, run: Element): void {
  const format = child(p, "pPr");
  if (format) after(format, run);
  else prepend(p, run);
}

/**
 * Make the section breaks that loops asked for. In Word the last paragraph of a section holds its settings, and those say
 * how that section starts. So a section that is split gets copies of its settings, and only the first keeps its old start.
 */
function addSections(body: Element): void {
  let waiting: { p: Element; start: string }[] = [];
  let hasBefore = false;
  for (const block of children(body)) {
    const start = block.getAttribute(SECTION);
    if (start) {
      block.removeAttribute(SECTION);
      let p = block;
      if (!hasContent(block)) {
        const above = previous(block);
        const isFree = isW(above, "p") && !waiting.some((w) => w.p === above) && !sectionOf(above!);
        if (isFree) p = above!;
        if (isFree || !hasBefore) remove(block); // an empty last line could become an empty page
      }
      if (hasBefore || hasContent(block)) waiting.push({ p, start });
      hasBefore = false;
      continue;
    }
    hasBefore ||= isW(block, "tbl") || hasContent(block);
    const settings = isW(block, "sectPr") ? block : sectionOf(block);
    if (!settings || !waiting.length) {
      if (settings) hasBefore = false;
      continue;
    }
    const template = copy(settings);
    waiting.forEach(({ p }, i) => putSection(p, startingWith(copy(template), i ? waiting[i - 1]!.start : null)));
    startingWith(settings, waiting.at(-1)!.start);
    waiting = [];
    hasBefore = false;
  }
}

const sectionOf = (p: Element): Element | null => {
  const format = isW(p, "p") ? child(p, "pPr") : null;
  return (format && child(format, "sectPr")) ?? null;
};

function putSection(p: Element, settings: Element): void {
  let format = child(p, "pPr");
  if (!format) {
    format = makeW(p, "pPr");
    prepend(p, format);
  }
  format.insertBefore(settings, child(format, "pPrChange") ?? null);
}

/** Set how a section starts; null leaves it as it was. Page numbers go on from the section before. */
function startingWith(settings: Element, start: string | null): Element {
  if (!start) return settings;
  for (const old of children(settings).filter((c) => isW(c, "type"))) remove(old);
  const later = children(settings).find((c) => !["headerReference", "footerReference", "footnotePr", "endnotePr"].includes(c.localName!));
  settings.insertBefore(makeW(settings, "type", { val: start }), later ?? null);
  child(settings, "pgNumType")?.removeAttributeNS(W, "start");
  return settings;
}

function isEquation(text: string): boolean {
  try {
    new Formula(text).check();
    return true;
  } catch {
    return false;
  }
}

/** Whether a condition is an XPath to a node, such as /a/b, ./b or ${a}/b, and not a variable alone. */
const isPath = (select: string): boolean => /^\s*\(*\s*(\.{0,2}\/|\$\{[^{}]*\}\s*[[/])/.test(select);

/** Remove the paragraphs that held only control tags, and leave the part valid. */
function finish(root: Element): void {
  for (const p of allW(root, "p")) {
    const onlyControl = p.hasAttribute(CONTROL) && !p.hasAttribute(OUTPUT);
    p.removeAttribute(CONTROL);
    p.removeAttribute(OUTPUT);
    if (onlyControl && !hasContent(p) && removable(p)) remove(p);
  }
  for (const cell of allW(root, "tc")) if (!isW(children(cell).at(-1), "p")) append(cell, makeW(cell, "p"));
  all(root, (el) => is(el, WP, "docPr")).forEach((props, i) => props.setAttribute("id", String(i + 1)));
}

function removable(p: Element): boolean {
  if (p.hasAttribute(SECTION)) return false;
  const format = child(p, "pPr");
  if (format && child(format, "sectPr")) return false;
  const [above, below, home] = [previous(p), next(p), parent(p)!];
  if (!isW(home, "body") && children(home).filter((c) => isW(c, "p")).length === 1) return false;
  if (!below && above && !isW(above, "p")) return false;
  return !(isW(above, "tbl") && isW(below, "tbl")); // two tables that touch would become one
}

function mark(el: Element, name: string): Element {
  el.setAttribute(name, "1");
  return el;
}

/** Copy an element for another output; ids that must be unique are dropped. */
function clone(el: Element): Element {
  const out = copy(el);
  for (const e of allW(out, "p", "tr")) for (const id of ["paraId", "textId"]) e.removeAttributeNS(W14, id);
  return out;
}

/** A paragraph with the same formatting and other content. */
function paragraphLike(p: Element, content: Element[]): Element {
  const out = copy(p, false);
  const format = child(p, "pPr");
  append(out, ...(format ? [copy(format)] : []), ...content);
  return out;
}

/** Split the blocks after an open tag into its segments, and what comes after the close tag. Takes them from following. */
function cutSegments(group: Group, rest: Element, following: Element[]): { segments: Element[][]; tail: Element } {
  const ends = new Set([...group.separators, group.close].map(markerId));
  const segments: Element[][] = [[]];
  let block = rest;
  for (;;) {
    const nodes = children(block);
    const hit = isW(block, "p") ? nodes.findIndex((n) => isMarker(n) && ends.has(markerId(n))) : -1;
    segments.at(-1)!.push(block);
    if (hit < 0) {
      const upcoming = following.shift();
      if (!upcoming) throw new DocgenError(`${group.tag.raw} has its close tag in a place that can't be combined with the tags around it`);
      block = upcoming;
      continue;
    }
    const tail = paragraphLike(block, nodes.slice(hit + 1));
    remove(nodes[hit]!);
    mark(block, CONTROL);
    if (markerId(nodes[hit]!) === markerId(group.close)) return { segments, tail };
    segments.push([]);
    block = mark(tail, CONTROL);
  }
}

/** Append b to a. As in Word, the paragraph mark that remains is b's, unless b is empty. */
function join(a: Element, b: Element): Element {
  if (!isW(b, "p")) throw new DocgenError("a tag region begins or ends in a place that can't be joined");
  const format = child(b, "pPr");
  const keepFirst = hasContent(a) && !hasContent(b) && !children(b).some(isMarker) && !(format && child(format, "sectPr"));
  const [into, from] = keepFirst ? [a, b] : [b, a];
  for (const name of [CONTROL, OUTPUT]) if (from.hasAttribute(name)) mark(into, name);
  const moved = children(from).filter((c) => !isW(c, "pPr"));
  const place = keepFirst ? null : children(b).find((c) => !isW(c, "pPr")) ?? null;
  for (const c of moved) into.insertBefore(c, place);
  return into;
}

function dropMarkers(row: Element, group: Group): void {
  const ids = new Set(groupMarkers(group).map(markerId));
  for (const m of markersIn(row)) {
    if (!ids.has(markerId(m))) continue;
    mark(ancestor(m, "p")!, CONTROL);
    remove(m);
  }
}

/** Blank the parts of a row that belong to the branches that weren't chosen. */
function keepSegment(row: Element, group: Group, choice: number): void {
  const starts = [group.open, ...group.separators].map(markerId);
  let segment: number | null = null;
  for (const el of all(row, (e) => isMarker(e) || isW(e, "r"))) {
    if (isMarker(el) && starts.includes(markerId(el))) segment = starts.indexOf(markerId(el));
    else if (isMarker(el) && markerId(el) === markerId(group.close)) segment = null;
    else if (segment !== null && segment !== choice) remove(el);
  }
}

function shade(cell: Element, color: string): void {
  let props = child(cell, "tcPr");
  if (!props) {
    props = makeW(cell, "tcPr");
    prepend(cell, props);
  }
  const old = child(props, "shd");
  if (old) remove(old);
  const later = ["noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark"];
  const follower = children(props).find((c) => later.includes(c.localName!)) ?? null;
  props.insertBefore(makeW(cell, "shd", { val: "clear", color: "auto", fill: color }), follower);
}

function textRuns(text: string, near: Element, format: Element | null, color?: string): Element[] {
  const clean = cleanText(text.replace(/\r\n?/g, "\n"));
  if (!clean) return [];
  const run = makeW(near, "r");
  const props = format ? copy(format) : color ? makeW(near, "rPr") : null;
  if (props) append(run, props);
  if (props && color) putProperty(props, "color", color);
  for (const part of clean.split(/([\n\t])/)) {
    if (part === "\n") append(run, makeW(near, "br"));
    else if (part === "\t") append(run, makeW(near, "tab"));
    else if (part) {
      const t = makeW(near, "t");
      setText(t, part);
      append(run, t);
    }
  }
  return [run];
}

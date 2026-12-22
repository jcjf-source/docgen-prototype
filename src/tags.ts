/**
 * Find the <wr:...> tags in a Word part and turn each one into a marker element.
 *
 * Windward's designer has stored tags in several ways. All of these are read:
 *   fields:           { AUTOTEXTLIST \t "<wr:out select='...'/>" }
 *   content controls: the tag is in the control's Tag property
 *   plain text:       <wr:out select='...'/> typed into the document
 *   drawings:         the tag is in the alt text of a chart or picture
 *
 * Blanks that have only a name, such as merge fields and {{name}}, are found too; see blanks.ts.
 */
import { decodeXML } from "entities";

import {
  after, all, allW, ancestor, append, before, child, children, copy, firstW, getW, is, isW, makeW, MC, next, parent, previous, remove,
  setText, W, WP, type Element,
} from "./dom.ts";
import { controlTag, FIELD, fieldTag, mayHaveBlanks, placeholders } from "./blanks.ts";
import { DocgenError } from "./errors.ts";
import type { TagStore } from "./tagstore.ts";

const MARKER_NS = "urn:docgen:marker";
/** On a drawing's properties: the number of the tag it carries. */
export const DRAWING_TAG = "docgen-tag";
/** On a paragraph: a control tag was here, or an out tag was here. */
export const CONTROL = "docgen-control";
export const OUTPUT = "docgen-output";
/** On a table row: the row only carries tags and is never output. */
export const SYNTHETIC = "docgen-synthetic";

const TAG = /<(\/?)wr:(\w+)((?:\s+[\w:.-]+\s*=\s*(?:'(?:\\'|[^'])*'|"(?:\\"|[^"])*"))*)\s*(\/?)>/y;
const ATTR = /([\w:.-]+)\s*=\s*(?:'((?:\\'|[^'])*)'|"((?:\\"|[^"])*)")/g;
const PAIRED = new Set(["foreach", "if", "switch", "link", "section"]);
const SEPARATORS: Record<string, string> = { else: "if", case: "switch", otherwise: "section" };
const BLOCKS = ["body", "tc", "txbxContent", "hdr", "ftr", "footnote", "endnote", "comment"];

export const isPaired = (tag: Tag): boolean => PAIRED.has(tag.name);
const closerOf = (tag: Tag): string =>
  tag.name !== "section" ? `</wr:${tag.name}>` : tag.raw.startsWith("{{") ? `{{/${tag.get("name")}}}` : `TableEnd:${tag.get("name")}`;
export const isMarker = (el: Element | null | undefined): el is Element => is(el, MARKER_NS, "tag");
export const markerId = (el: Element): string => el.getAttribute("id") ?? "";
export const markersIn = (el: Element): Element[] => all(el, isMarker);

export class Tag {
  readonly name: string;
  readonly attrs: ReadonlyMap<string, string>;
  readonly closing: boolean;
  /** The tag as it was written, for messages. */
  readonly raw: string;
  group: Group | null = null;

  constructor(name: string, attrs: Map<string, string>, closing: boolean, raw: string) {
    this.name = name;
    this.attrs = attrs;
    this.closing = closing;
    this.raw = raw;
  }

  get(name: string): string {
    return this.attrs.get(name.toLowerCase()) ?? "";
  }

  get select(): string {
    return this.attrs.get("select") ?? this.attrs.get("test") ?? this.get("value");
  }

  get enabled(): boolean {
    return !["off", "autotag-only", "false"].includes(this.get("enabled").toLowerCase());
  }
}

/** An open tag, its else or case tags, and its close tag. */
export interface Group {
  tag: Tag;
  open: Element;
  separators: Element[];
  close: Element;
  /** The tags sit in different cells of one table, so whole rows are repeated or removed. */
  inRows: boolean;
}

export const groupMarkers = (g: Group): Element[] => [g.open, ...g.separators, g.close];

/** Word turns straight quotes into curly ones while typing. */
const straighten = (text: string): string => text.replace(/[\u2018\u2019]/g, "'").replace(/[\u201c\u201d]/g, '"').replace(/\u00a0/g, " ");

export const UNREAD = "this tag can't be read, so it stays in the document";

export interface FoundTag {
  index: number;
  length: number;
  tag: Tag;
}

/** The tags in a text, and the text of those that can't be read. */
export function findTags(text: string): { found: FoundTag[]; unread: { index: number; text: string }[] } {
  const found: FoundTag[] = [];
  const unread: { index: number; text: string }[] = [];
  const plain = straighten(text);
  let done = 0;
  for (const { index } of plain.matchAll(/<\/?wr:\w/g)) {
    if (index < done) continue; // inside the value of the tag before
    TAG.lastIndex = index;
    const m = TAG.exec(plain);
    const unescaped = (a: RegExpExecArray): string => a[2]?.replaceAll("\\'", "'") ?? a[3]?.replaceAll('\\"', '"') ?? "";
    const strict = m && { end: TAG.lastIndex, closing: Boolean(m[1]), name: m[2]!, attrs: [...m[3]!.matchAll(ATTR)].map((a): [string, string] => [a[1]!, unescaped(a)]) };
    const read = strict ?? readLoosely(plain, index);
    if (!read) {
      unread.push({ index, text: plain.slice(index, index + 500) });
      continue;
    }
    done = read.end;
    const attrs = new Map(read.attrs.map(([name, value]) => [name.toLowerCase(), decodeXML(value)]));
    found.push({ index, length: done - index, tag: new Tag(read.name.toLowerCase(), attrs, read.closing, plain.slice(index, done)) });
  }
  return { found, unread };
}

export const parseTags = (text: string): Tag[] => findTags(text).found.map((f) => f.tag);

/**
 * Read a tag whose values have quotes in them that should have been escaped, as in select='/a[b='x']' or nickname='Jo's'.
 * A value ends at the first quote that is followed by the next attribute or the end of the tag.
 */
function readLoosely(text: string, index: number): { end: number; closing: boolean; name: string; attrs: [string, string][] } | null {
  const start = /<(\/?)wr:(\w+)/y;
  start.lastIndex = index;
  const [, slash, name] = start.exec(text)!;
  const attrs: [string, string][] = [];
  const end = /\s*\/?>/y;
  const attr = /\s*([\w:.-]+)\s*=\s*(?:(['"])|([^\s'"<>]+))/y;
  let at = start.lastIndex;
  for (;;) {
    end.lastIndex = attr.lastIndex = at;
    if (end.test(text)) return { end: end.lastIndex, closing: Boolean(slash), name: name!, attrs };
    const m = attr.exec(text);
    if (!m) return null;
    at = attr.lastIndex;
    if (!m[2]) {
      attrs.push([m[1]!, m[3]!]);
      continue;
    }
    const close = m[2] === "'" ? /'(?=\s*(?:\/?>|[\w:.-]+\s*=\s*['"]))/g : /"(?=\s*(?:\/?>|[\w:.-]+\s*=\s*['"]))/g;
    close.lastIndex = at;
    const last = close.exec(text);
    if (!last || text.slice(at, last.index).includes("<wr:")) return null;
    attrs.push([m[1]!, text.slice(at, last.index).replaceAll("\\" + m[2], m[2])]);
    at = last.index + 1;
  }
}

/** A complex field that is being read. */
interface Field {
  runs: Element[];
  code: string;
  inResult: boolean;
  format?: Element;
}

const unescapeField = (text: string): string => text.replace(/\\([\\"])/g, "$1");

/** One document part, with its tags found, paired and put where the engine can process them. */
export class Story {
  readonly root: Element;
  readonly part: string;
  private readonly store: TagStore | null;
  readonly tags = new Map<string, Tag>();
  /** What was in the document before a blank became a marker, by the number of its tag. */
  readonly originals = new Map<string, Element[]>();
  readonly problems: { tag: Tag; message: string }[] = [];
  /** Tags that can't be read, as they are written. */
  readonly unread: string[] = [];
  /** Other things that could be the cause when tags don't match up. */
  private readonly other: string[] = [];
  private readonly groups: Group[] = [];
  /** Where each marker was in the template. */
  private readonly order = new Map<Element, number>();
  /** Markers, or the paragraphs made for them, that were moved out of an element: that element and the marker. */
  private readonly moved = new Map<Element, { from: Element; marker: Element }>();

  /**
   * fillControls: treat content controls that have a name, but no <wr:...> tag, as blanks.
   * Without pair, tags are only found, not matched up, so a template with mistakes can be looked at too.
   */
  constructor(root: Element, part: string, fillControls: boolean, store: TagStore | null = null, pair = true) {
    this.root = root;
    this.store = store;
    this.part = part;
    this.dropFallbacks();
    this.fields();
    this.contentControls(fillControls);
    for (const p of allW(root, "p")) this.plainText(p);
    this.drawings();
    this.unwrap();
    if (!pair) return;
    markersIn(this.root).forEach((m, i) => this.order.set(m, i));
    this.pair();
    this.splitAtTables();
    for (const group of this.groups) this.place(group);
    this.checkNesting();
    for (const shared of this.groups.flatMap((group) => this.sharedRows(group))) shared.split();
    for (const row of allW(this.root, "tr")) this.spill(row);
  }

  tag(marker: Element): Tag {
    return this.tags.get(markerId(marker))!;
  }

  // ---- finding tags

  private read(text: string): Tag[] {
    return this.complete(text).found.map((f) => f.tag);
  }

  /** The tags in a text. One of which only the beginning is there is looked up. */
  private complete(text: string): { found: FoundTag[] } {
    const { found, unread } = findTags(text);
    for (const { index, text: raw } of unread) {
      const end = /\.\.\.|…/.exec(raw);
      const shown = end ? raw.slice(0, end.index + end[0].length) : raw;
      const whole = end && this.store?.find([], shown);
      const tag = whole ? parseTags(whole)[0] : undefined;
      if (tag) found.push({ index, length: shown.length, tag });
      else this.unread.push(raw);
    }
    return { found };
  }

  private marker(tag: Tag, format?: Element | null): Element {
    const el = this.root.ownerDocument!.createElementNS(MARKER_NS, "wrm:tag");
    const id = String(this.tags.size + 1);
    el.setAttribute("id", id);
    this.tags.set(id, tag);
    if (format) el.appendChild(copy(format));
    return el;
  }

  /** A text box is stored twice; keep one copy when it has tags, so they run once. */
  private dropFallbacks(): void {
    for (const alt of all(this.root, (el) => is(el, MC, "AlternateContent"))) {
      const fallback = child(alt, "Fallback", MC);
      if (child(alt, "Choice", MC) && fallback?.toString().includes("wr:")) remove(fallback);
    }
  }

  private fields(): void {
    for (const simple of allW(this.root, "fldSimple")) {
      const code = getW(simple, "instr");
      const tags = this.read(unescapeField(code));
      const blank = tags.length ? null : fieldTag(code);
      if (blank) tags.push(blank);
      if (!tags.length) continue;
      const run = child(simple, "r");
      const markers = tags.map((t) => this.marker(t, run && child(run, "rPr")));
      before(simple, ...markers);
      remove(simple);
      if (blank) this.originals.set(markerId(markers[0]!), [simple]);
    }
    const codes = allW(this.root, "instrText").map((t) => t.textContent).join("");
    if (!codes.includes("wr:") && !FIELD.test(codes)) return;
    for (const run of allW(this.root, "r")) if (child(run, "fldChar") || child(run, "instrText")) splitRun(run);
    const open: Field[] = [];
    for (const run of allW(this.root, "r")) {
      const char = child(run, "fldChar");
      const kind = char ? getW(char, "fldCharType") : "";
      if (kind === "begin") open.push({ runs: [], code: "", inResult: false });
      for (const field of open) field.runs.push(run);
      const top = open.at(-1);
      if (!top) continue;
      if (kind === "separate") {
        top.inResult = true;
      } else if (kind === "end") {
        open.pop();
        const tags = this.read(unescapeField(top.code));
        if (!tags.length && !top.code.includes("wr:") && /AUTOTEXTLIST/i.test(top.code)) this.other.push("a field without a tag");
        if (tags.length) this.replaceField(top.runs, tags, top.format);
        else this.blankField(top, open.at(-1));
      } else if (top.inResult) {
        top.format ??= child(run, "rPr");
      } else {
        top.code += allW(run, "instrText").map((t) => t.textContent).join("");
      }
    }
  }

  private blankField({ runs, code, format }: Field, around?: Field): void {
    const tag = fieldTag(code, runs[0]);
    if (!tag) return;
    if (around && !around.inResult) {
      this.problems.push({ tag, message: `'${tag.get("name")}' is inside another Word field, such as IF, so it was not filled` });
      return;
    }
    const home = ancestor(runs[0]!, "p");
    if (runs.some((r) => ancestor(r, "p") !== home)) return;
    const marker = this.marker(tag, format ?? child(runs[0]!, "rPr"));
    before(runs[0]!, marker);
    runs.forEach(remove);
    this.originals.set(markerId(marker), runs);
  }

  private replaceField(runs: Element[], tags: Tag[], format?: Element): void {
    const begin = runs[0]!;
    before(begin, ...tags.map((t) => this.marker(t, format ?? child(begin, "rPr"))));
    const home = ancestor(begin, "p");
    for (const run of runs) {
      if (!run.parentNode) continue;
      const p = ancestor(run, "p");
      remove(run);
      if (p && p !== home && p.parentNode && !firstW(p, "r") && !markersIn(p).length) remove(p);
    }
  }

  private contentControls(fillControls: boolean): void {
    for (const control of allW(this.root, "sdt")) {
      const props = child(control, "sdtPr");
      if (!props || !control.parentNode) continue;
      const values = children(props).filter((el) => isW(el, "tag") || isW(el, "alias")).map((el) => getW(el, "val"));
      const id = child(props, "id");
      const whole = this.store?.find([...values, ...(id ? [getW(id, "val")] : [])], values.find((v) => v.includes("<wr:")) ?? "");
      const tags = [...values, whole ?? ""].map(parseTags).find((t) => t.length) ?? this.controlTags(control, values);
      if (!tags) {
        const blank = fillControls && controlTag(control);
        if (blank) {
          const marker = this.marker(blank);
          before(control, marker);
          remove(control);
          this.originals.set(markerId(marker), [control]);
        }
        continue;
      }
      const content = child(control, "sdtContent");
      const run = content && firstW(content, "r");
      const markers = tags.map((t) => this.marker(t, run && child(run, "rPr")));
      if (isBlock(parent(control))) {
        const p = makeW(control, "p");
        const format = content && firstW(content, "pPr");
        append(p, ...(format ? [copy(format)] : []), ...markers);
        before(control, p);
      } else {
        before(control, ...markers);
      }
      remove(control);
    }
  }

  /** Tags in the text that a control shows. A control that seems to hold a tag which can't be read is reported. */
  private controlTags(control: Element, values: string[]): Tag[] | undefined {
    const shortened = values.find((v) => v.includes("<wr:"));
    if (!shortened) return undefined;
    const shown = child(control, "sdtContent")?.textContent ?? "";
    const tags = parseTags(shown);
    if (tags.length === 1 && shown.trim() === tags[0]!.raw) return tags;
    if (!shown.includes("<wr:")) this.unread.push(shortened); // otherwise its text is read later
    return undefined;
  }

  private plainText(p: Element): void {
    const texts = (): Element[] => allW(p, "t").filter((t) => ancestor(t, "p") === p);
    const text = texts().map((t) => t.textContent).join("");
    if (!text.includes("wr:") && !mayHaveBlanks(text)) return;
    for (const run of allW(p, "r")) if (ancestor(run, "p") === p) splitRun(run);
    const nodes = texts();
    const whole = straighten(nodes.map((t) => t.textContent).join(""));
    const { found } = this.complete(whole);
    let rest = whole;
    for (const { index, length } of found) rest = rest.slice(0, index) + " ".repeat(length) + rest.slice(index + length);
    const others = placeholders(rest);
    for (const m of [...found, ...others].sort((a, b) => b.index - a.index)) {
      const end = m.index + m.length;
      const hit: { t: Element; at: number }[] = [];
      let at = 0;
      for (const t of nodes) {
        const length = t.textContent!.length;
        if (at < end && at + length > m.index) hit.push({ t, at });
        at += length;
      }
      const start = hit[0]!;
      const last = hit.at(-1)!;
      const run = ancestor(start.t, "r")!;
      const tail = last.t.textContent!.slice(end - last.at);
      const rest = copy(ancestor(last.t, "r")!);
      const head = start.t.textContent!.slice(0, m.index - start.at);
      for (const { t } of hit) setText(t, "");
      setText(start.t, head);
      const marker = this.marker(m.tag, child(run, "rPr"));
      after(run, marker);
      if (tail) {
        setText(child(rest, "t")!, tail);
        after(marker, rest);
      }
    }
    for (const t of texts()) if (!t.textContent) remove(ancestor(t, "r")!);
  }

  private drawings(): void {
    for (const props of all(this.root, (el) => is(el, WP, "docPr"))) {
      for (const name of ["descr", "title"]) {
        const tag = this.read(props.getAttribute(name) ?? "")[0];
        if (!tag) continue;
        const id = String(this.tags.size + 1);
        this.tags.set(id, tag);
        props.setAttribute(DRAWING_TAG, id);
        props.removeAttribute(name);
        break;
      }
    }
  }

  /** Ordinary content controls and tracked insertions that contain tags are replaced by their content. */
  private unwrap(): void {
    const tagged = (el: Element): boolean => markersIn(el).length > 0;
    for (const control of allW(this.root, "sdt").reverse()) {
      if (!tagged(control) && !all(control, (el) => el.hasAttribute(DRAWING_TAG)).length) continue;
      const content = child(control, "sdtContent");
      if (content) before(control, ...children(content));
      remove(control);
    }
    for (const wrapper of allW(this.root, "ins", "smartTag", "customXml").reverse()) {
      if (!tagged(wrapper)) continue;
      before(wrapper, ...children(wrapper).filter((c) => !c.localName!.endsWith("Pr")));
      remove(wrapper);
    }
  }

  // ---- pairing and placing

  private pair(): void {
    const open: { tag: Tag; open: Element; separators: Element[] }[] = [];
    for (const marker of markersIn(this.root)) {
      const top = open.at(-1);
      if (top && this.tag(marker).closing) this.sortClosers(marker, top.tag.name);
      const tag = this.tag(marker);
      if (tag.closing) {
        if (top?.tag.name !== tag.name) {
          throw new DocgenError(`${tag.raw} doesn't match: expected ${top ? `${closerOf(top.tag)} for ${top.tag.raw}` : "no closing tag"}${this.hints()}`);
        }
        open.pop();
        const group: Group = { ...top, close: marker, inRows: false };
        if (group.tag.enabled) {
          this.groups.push(group);
          for (const m of groupMarkers(group)) this.tag(m).group = group;
        } else {
          groupMarkers(group).forEach(remove); // a disabled pair behaves as if the tags weren't there
        }
      } else if (SEPARATORS[tag.name]) {
        if (top?.tag.name !== SEPARATORS[tag.name]) throw new DocgenError(`${tag.raw} is outside its ${tag.name === "otherwise" ? "{{#...}}" : `<wr:${SEPARATORS[tag.name]}>`}`);
        top!.separators.push(marker);
      } else if (isPaired(tag)) {
        open.push({ tag, open: marker, separators: [] });
      }
    }
    const left = open.at(-1);
    if (left) throw new DocgenError(`${left.tag.raw} has no ${closerOf(left.tag)}`);
  }

  /** What else is in the document that could explain why a tag seems to be missing. */
  private hints(): string {
    const deleted = allW(this.root, "delInstrText").filter((t) => t.textContent!.includes("wr:")).length;
    if (deleted) this.other.push(`${deleted} tags in tracked deletions`);
    const seen = [...new Set(this.other)].map((o) => `${this.other.filter((x) => x === o).length} x ${o}`);
    return seen.length ? ` (also found: ${seen.join(", ")})` : "";
  }

  /** In '[:if][:forEach]' with nothing between them, the order of the two makes no difference, so either is accepted. */
  private sortClosers(marker: Element, expected: string): void {
    if (this.tag(marker).name === expected) return;
    const things = all(this.root, (el) => isMarker(el) || (isW(el, "r") && hasContent(el)));
    for (const other of things.slice(things.indexOf(marker) + 1)) {
      if (!isMarker(other) || !this.tag(other).closing) return;
      if (this.tag(other).name !== expected) continue;
      const [a, b] = [markerId(marker), markerId(other)];
      marker.setAttribute("id", b);
      other.setAttribute("id", a);
      return;
    }
  }

  /**
   * An 'if' can begin before a table and end between its rows, or begin between rows and end after the table. The rest of
   * the table isn't its business, so it becomes two: one for the rows and one for what is outside the table.
   */
  private splitAtTables(): void {
    /** Paragraphs that were put beside a table, with the place in the template of the tag they are for. */
    const placed = new Map<Element, { table: Element; order: number }>();
    const beside = (table: Element, isAfter: boolean, order: number, markers: Element[]): void => {
      const p = makeW(table, "p");
      p.setAttribute(CONTROL, "1");
      append(p, ...markers);
      const step = isAfter ? next : previous;
      let at = table;
      for (let n = step(at); n && placed.get(n)?.table === table && placed.get(n)!.order < order === isAfter; n = step(at)) at = n;
      if (isAfter) after(at, p);
      else before(at, p);
      placed.set(p, { table, order });
    };
    const twin = (m: Element): Element => {
      const made = this.marker(this.tag(m));
      this.order.set(made, this.order.get(m)!);
      return made;
    };
    const replace = (i: number, ...parts: Group[]): void => {
      parts.forEach((part) => this.retag(part));
      this.groups.splice(i, 1, ...parts);
    };
    // First '[if] a [else] b [:if]' becomes '[if] a [:if][if][else] b [:if]' where a table has only some of the three.
    for (let i = 0; i < this.groups.length; i++) {
      const group = this.groups[i]!;
      const [middle] = group.separators;
      if (group.tag.name !== "if" || !middle || ![group.open, group.close].some((m) => tableAround(m, middle) || tableAround(middle, m))) continue;
      const [close, open] = [twin(group.close), twin(group.open)];
      this.order.set(close, this.order.get(middle)! - 0.2);
      this.order.set(open, this.order.get(middle)! - 0.1);
      before(middle, close, open);
      replace(i, { ...group, separators: [], close }, { ...group, open });
      i += 1;
    }
    const isBefore = (a: Element, b: Element): boolean => this.order.get(a)! < this.order.get(b)!;
    for (let i = 0; i < this.groups.length; i++) {
      const group = this.groups[i]!;
      const closing = tableAround(group.close, group.open);
      const table = closing ?? tableAround(group.open, group.close);
      if (!table) continue;
      const marker = closing ? group.close : group.open;
      const order = this.order.get(marker)!;
      const things = all(table, (el) => el === marker || (isMarker(el) && !this.tag(el).group) || (isW(el, "r") && hasContent(el)));
      const at = things.indexOf(marker);
      if (at === 0 || at === things.length - 1) {
        beside(table, at === things.length - 1, order, closing ? [marker] : [marker, ...(group.tag.name === "if" ? group.separators : [])]);
        i -= 1; // it can be inside another table still
        continue;
      }
      // Other pairs are about the whole table; place() does that. So is an 'if' around the beginning or end of one.
      const inside = new Set(markersIn(table));
      const isStuck = (g: Group): boolean => g.tag.name !== "if" && inside.has(g.open) !== inside.has(g.close) && isBefore(group.open, g.open) && isBefore(g.close, group.close);
      if (group.tag.name !== "if" || this.groups.some(isStuck)) continue;

      const [open, close] = [twin(group.open), twin(group.close)];
      const again = group.separators.map((m) => twin(m));
      const ps = allW(table, "tc").filter((c) => ancestor(c, "tbl") === table).flatMap(children).filter((c) => isW(c, "p"));
      if (closing) {
        beside(table, false, order, [close]);
        const start = children(ps[0]!).find((c) => !isW(c, "pPr")) ?? null;
        for (const m of [open, ...again]) ps[0]!.insertBefore(m, start);
      } else {
        append(ps.at(-1)!, close);
        beside(table, true, order, [open, ...again]);
      }
      replace(i, { ...group, close }, { ...group, open, separators: again });
      i -= 1; // the parts can cross other tables
    }
    markersIn(this.root).forEach((m, i) => this.order.set(m, i));
  }

  /** Give the markers of a group tags of their own, that know the group. */
  private retag(group: Group): void {
    for (const m of groupMarkers(group)) {
      const { name, attrs, closing, raw } = this.tag(m);
      const tag = new Tag(name, new Map(attrs), closing, raw);
      tag.group = group;
      this.tags.set(markerId(m), tag);
      if (m === group.open) group.tag = tag;
    }
  }

  /** Move markers so that a group's tags sit side by side in one paragraph, block or table. */
  private place(group: Group): void {
    const markers = groupMarkers(group);
    let common = commonAncestor(markers);
    while (!isBlock(common) && !["p", "hyperlink", "tbl"].some((n) => isW(common, n))) common = parent(common)!;
    if (isW(common, "tbl")) {
      group.inRows = true;
      for (const m of markers) {
        let cell = ancestor(m, "tc")!;
        while (ancestor(cell, "tbl") !== common) cell = ancestor(cell, "tc")!;
        this.lift(m, cell, m === group.close);
      }
    } else if (isBlock(common)) {
      for (const m of markers) this.lift(m, common, m === group.close);
    } else {
      for (const m of markers) this.moveOut(m, childOf(common, m), m === group.close);
    }
  }

  /** Make the marker a direct child of a paragraph that is a direct child of block. */
  private lift(marker: Element, block: Element, isClose: boolean): void {
    const holder = childOf(block, marker);
    if (isW(holder, "p")) {
      this.moveOut(marker, childOf(holder, marker), isClose);
    } else {
      const p = makeW(holder, "p");
      this.putBeside(holder, p, marker, this.goesAfter(marker, holder, isClose));
      append(p, marker);
    }
  }

  private moveOut(marker: Element, wrapper: Element, isClose: boolean): void {
    if (wrapper !== marker) this.putBeside(wrapper, marker, marker, this.goesAfter(marker, wrapper, isClose));
  }

  /**
   * On which side of an element a tag inside it belongs. An 'if' in the last row of a table, with nothing after it, is
   * about what follows the table. With something on both sides, the whole element goes with the tag's group.
   */
  private goesAfter(marker: Element, wrapper: Element, isClose: boolean): boolean {
    const things = all(wrapper, (el) => el === marker || (isMarker(el) && !this.tag(el).group) || (isW(el, "r") && hasContent(el)));
    const at = things.indexOf(marker);
    const [hasBefore, hasAfter] = [at > 0, at < things.length - 1];
    return hasBefore && hasAfter ? isClose : !hasAfter;
  }

  /** Put el before or after from. Markers that were moved out of the same element keep their order. */
  private putBeside(from: Element, el: Element, marker: Element, isAfter: boolean): void {
    const precedes = (other: Element): boolean => {
      const moved = this.moved.get(other);
      return moved?.from === from && (this.order.get(moved.marker)! < this.order.get(marker)!) === isAfter;
    };
    const step = isAfter ? next : previous;
    let at = from;
    for (let n = step(at); n && precedes(n); n = step(at)) at = n;
    if (isAfter) after(at, el);
    else before(at, el);
    this.moved.set(el, { from, marker });
  }

  /**
   * In a row such as 'text [:if] | [forEach] text', where the 'if' began and the 'forEach' ends in other rows, each would
   * claim the row. The same goes for text that is not in the 'if'. An 'if' can be asked twice, so it becomes two: one for its other rows and one for its part of this row.
   * Returns what to do, because the other tag may have to be split as well.
   */
  private sharedRows(group: Group): { row: Element; split: () => void }[] {
    if (!group.inRows || group.tag.name !== "if") return [];
    const [first, last] = [rowOf(group.open), rowOf(group.close)];
    if (first === last || parent(first) !== parent(last)) return [];
    return [last, first].flatMap((row) => {
      const atEnd = row === last;
      const edge = atEnd ? group.close : group.open;
      const things = all(row, (el) => isMarker(el) || (isW(el, "r") && hasContent(el)));
      const at = things.indexOf(edge);
      const [above, below] = [things.slice(0, at), things.slice(at + 1)];
      const [mine, others] = atEnd ? [above, below] : [below, above];
      const groupOf = (el: Element): Group | null => (isMarker(el) ? this.tag(el).group : null);
      // A pair inside this one is wholly in the row, or is split as well.
      const isWhole = (el: Element): boolean => {
        const other = groupOf(el);
        if (!other || groupMarkers(other).every((m) => mine.includes(m))) return true;
        const isInner = this.order.get(group.open)! < this.order.get(other.open)! && this.order.get(other.close)! < this.order.get(group.close)!;
        return isInner && this.sharedRows(other).some((s) => s.row === row);
      };
      const isClaimed = others.some((el) => {
        const other = groupOf(el);
        if (!other) return true; // text, which would otherwise come and go with the 'if'
        return other?.inRows && el === (atEnd ? other.open : other.close) && rowOf(other.open) !== rowOf(other.close);
      });
      // With an 'else' in this row, it has parts of two branches.
      if (!isClaimed || !mine.some((el) => !groupOf(el)) || !mine.every(isWhole) || group.separators.some((m) => rowOf(m) === row)) return [];
      return [{ row, split: () => this.splitOff(group, row, atEnd) }];
    });
  }

  /** Give the part of a row that belongs to an 'if' tags of its own. */
  private splitOff(group: Group, row: Element, atEnd: boolean): void {
    const edge = atEnd ? group.close : group.open;
    const twin = (tag: Tag): Element => this.marker(new Tag(tag.name, new Map(tag.attrs), tag.closing, tag.raw));
    const [open, close] = [twin(group.tag), twin(this.tag(group.close))];
    // The end of a row below the 'else' belongs to the 'else'.
    const separators = atEnd ? group.separators.map((m) => twin(this.tag(m))) : [];
    const part: Group = { tag: this.tag(open), open, separators, close, inRows: false };
    for (const m of groupMarkers(part)) this.tag(m).group = part;
    if (atEnd) {
      const p = paragraphsOf(row)[0]!;
      const start = children(p).find((c) => !isW(c, "pPr")) ?? null;
      for (const m of [open, ...separators]) p.insertBefore(m, start);
      before(edge, close);
      before(row, tagRow([edge]));
    } else {
      before(edge, open);
      append(paragraphsOf(row).at(-1)!, close);
      after(row, tagRow([edge]));
    }
    markersIn(this.root).forEach((m, i) => this.order.set(m, i));
    this.moved.clear();
    this.groups.push(part);
    this.place(part);
  }

  /**
   * A row can end with tags for the rows below it, as in 'Phone | 123 [:if][if]'. The second 'if' is about the next row,
   * not this one, so such tags get a row of their own.
   */
  private spill(row: Element): void {
    const things = all(row, (el) => isMarker(el) || (isW(el, "r") && hasContent(el)));
    const spansRows = (el: Element): boolean => {
      const group = isMarker(el) ? this.tag(el).group : null;
      return Boolean(group?.inRows) && ancestor(el, "tr") === row &&
        ancestor(group!.open, "tr") !== ancestor(group!.close, "tr");
    };
    const last = things.findLastIndex((el) => !spansRows(el));
    const end = things.slice(last + 1);
    if (last >= 0 && end.some((m) => this.tag(m).group!.open === m)) after(row, tagRow(end));
  }

  /** Report pairs that overlap, for example when one closes and another opens in the same cell of a table. */
  private checkNesting(): void {
    const open: Group[] = [];
    for (const marker of markersIn(this.root)) {
      const { group } = this.tag(marker);
      if (!group) continue;
      if (marker === group.open) open.push(group);
      else if (open.at(-1) !== group) throw overlap(open.at(-1)?.tag ?? group.tag, group.tag);
      else if (marker === group.close) open.pop();
    }
  }
}

/** The outermost table that has the marker but not the other one. */
function tableAround(marker: Element, other: Element): Element | null {
  let found: Element | null = null;
  for (let el = parent(marker); el; el = parent(el)) if (isW(el, "tbl") && !markersIn(el).includes(other)) found = el;
  return found;
}

const rowOf = (marker: Element): Element => ancestor(marker, "tr")!;
/** The paragraphs of a row's own cells, without those of tables inside them. */
const paragraphsOf = (row: Element): Element[] => children(row).flatMap(children).filter((c) => isW(c, "p"));

/** Move markers into a new row that has nothing else. */
export function tagRow(markers: Element[]): Element {
  const [row, cell, p] = ["tr", "tc", "p"].map((name) => makeW(markers[0]!, name)) as [Element, Element, Element];
  row.setAttribute(SYNTHETIC, "1");
  append(row, cell);
  append(cell, p);
  for (const m of markers) {
    ancestor(m, "p")?.setAttribute(CONTROL, "1");
    append(p, m);
  }
  return row;
}

const CONTENT = new Set(["drawing", "pict", "object", "sym", "br", "tab", "fldChar", "footnoteReference", "endnoteReference", "ptab", "cr"]);

/** Whether something would be visible: text, a picture, a break and so on. */
export function hasContent(el: Element): boolean {
  return all(el).some((e) => (isW(e, "t") && Boolean(e.textContent)) || (e.namespaceURI === W && CONTENT.has(e.localName!) && !isW(parent(e), "tabs")));
}

/** The error for two pairs of tags that can't be processed one inside the other. */
export function overlap(a: Tag, b: Tag): DocgenError {
  return new DocgenError(`${a.raw} and ${b.raw} overlap: one begins or ends in a table row or cell that the other only partly covers. ` +
    "Move the opening and closing tags of each into the same row, or both outside the table");
}

const isBlock = (el: Element | null): boolean => BLOCKS.some((n) => isW(el, n));

function childOf(ancestorEl: Element, el: Element): Element {
  while (parent(el) !== ancestorEl) el = parent(el)!;
  return el;
}

function commonAncestor(elements: Element[]): Element {
  const chains = elements.map((el) => {
    const chain: Element[] = [];
    for (let p = parent(el); p; p = parent(p)) chain.push(p);
    return chain;
  });
  return chains[0]!.find((a) => chains.every((c) => c.includes(a)))!;
}

/** Give each child of a run its own run. */
function splitRun(run: Element): void {
  const format = child(run, "rPr");
  for (const part of children(run).filter((c) => c !== format).slice(1).reverse()) {
    const single = copy(run, false);
    append(single, ...(format ? [copy(format)] : []), part);
    after(run, single);
  }
}

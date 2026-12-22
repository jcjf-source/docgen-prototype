/**
 * Blanks that Word itself or other tools make, without <wr:...> tags: merge fields, form fields, content controls, and
 * placeholders such as {{name}}. Each becomes a 'blank' tag, which is filled with the data that has its name.
 */
import { decodeXML } from "entities";

import {
  allW, append, before, child, children, copy, firstW, getW, isW, makeW, parent, remove, setW, W14, type Element,
} from "./dom.ts";
import { DocgenError } from "./errors.ts";
import { formatDate, formatNumber, toDate, toNumber, toText } from "./formats.ts";
import { isYes } from "./names.ts";
import { Tag } from "./tags.ts";

/** {{name}}, <<name>>, «name» and ${name}. {{#name}}...{{/name}} repeats for each record, or shows its content if name is true. */
const PLACEHOLDER = /\{\{\s*([^{}]{1,100}?)\s*\}\}|<<\s*([^<>]{1,100}?)\s*>>|«\s*([^«»]{1,100}?)\s*»|\$\{\s*([\p{L}_][\p{L}\p{N} _.-]{0,99}?)\s*\}/gu;
export const mayHaveBlanks = (text: string): boolean => /\{\{|<<|«|\$\{/.test(text);

/** Fields that are blanks. Runs of other fields don't have to be looked at. */
export const FIELD = /MERGEFIELD|DOCVARIABLE|FORMTEXT|FORMCHECKBOX|FORMDROPDOWN/i;

function nameTag(name: string, raw: string, attrs: Record<string, string> = {}): Tag {
  const make = (type: string, select: string, closing = false, more: Record<string, string> = {}): Tag =>
    new Tag(type, new Map(Object.entries({ ...more, name: select })), closing, raw);
  const region = /^(TableStart|BeginGroup|TableEnd|EndGroup):(.+)$/i.exec(name);
  if (region) return make("section", region[2]!, /end/i.test(region[1]!));
  if (raw.startsWith("{{")) {
    const m = /^([#^/])\s*(?:(each|if|unless)\b\s*)?(.*)$/.exec(name);
    if (m) return make("section", m[3]!, m[1] === "/", m[1] === "^" || m[2] === "unless" ? { inverse: "true" } : {});
    if (name === "else") return make("otherwise", "");
  }
  return make("blank", name, false, attrs);
}

/** Placeholders in a text, with their positions. */
export function placeholders(text: string): { index: number; length: number; tag: Tag }[] {
  return [...text.matchAll(PLACEHOLDER)].map((m) => ({
    index: m.index, length: m[0].length, tag: nameTag((m[1] ?? m[2] ?? m[3] ?? m[4])!, m[0]),
  }));
}

/** The tag for a field code, or null when the field is not a blank. begin is the run that starts the field. */
export function fieldTag(code: string, begin?: Element): Tag | null {
  const m = /^\s*(?:MERGEFIELD|DOCVARIABLE)\s+(?:"([^"]+)"|([^\s\\"]+))([^]*)$/i.exec(code);
  if (m) {
    const attrs: Record<string, string> = {};
    for (const s of m[3]!.matchAll(/\\([@#*bf])\s*(?:"([^"]*)"|([^\s\\]+))/gi)) {
      const value = s[2] ?? s[3] ?? "";
      if (s[1] !== "*") attrs[s[1]!.toLowerCase()] = value;
      else if (!/^(mergeformat|charformat)$/i.test(value)) attrs["*"] = value.toLowerCase();
    }
    const name = m[1] ?? m[2]!;
    return nameTag(name, `MERGEFIELD ${name}`, attrs);
  }
  const form = /^\s*(FORMTEXT|FORMCHECKBOX|FORMDROPDOWN)\b/i.exec(code)?.[1]?.toUpperCase();
  const label = begin && firstW(begin, "ffData") && child(firstW(begin, "ffData")!, "name");
  const name = label ? getW(label, "val") : "";
  return form && name ? new Tag("blank", new Map([["name", name], ["form", form]]), false, `${form} ${name}`) : null;
}

/** Contents that are more than a blank to fill. */
const NOT_BLANK = ["picture", "group", "docPartObj", "docPartList", "equation", "citation", "bibliography", "repeatingSection", "repeatingSectionItem"];

/**
 * The tag for a content control, by its Tag or Title. The control is first moved inside its paragraph, if it is around
 * it. Returns null for controls without a name, and for those that hold more than one paragraph of text.
 */
export function controlTag(control: Element): Tag | null {
  const props = child(control, "sdtPr");
  const content = child(control, "sdtContent");
  if (!props || !content || children(props).some((c) => NOT_BLANK.includes(c.localName!))) return null;
  const [name = "", title = ""] = ["tag", "alias"].map((n) => child(props, n)).map((el) => (el ? decodeXML(getW(el, "val")).trim() : ""));
  if (!name && !title) return null;
  if (allW(content, "sdt", "tbl", "tr", "fldChar", "fldSimple", "drawing", "pict").length || allW(content, "p").length > 1) return null;
  if (children(content).some((c) => c.namespaceURI === "urn:docgen:marker") || mayHaveBlanks(content.textContent ?? "")) return null;
  const p = firstW(content, "p");
  if (p) {
    before(control, children(content)[0]!); // the paragraph, or the table cell with it
    const inside = children(p).filter((c) => !isW(c, "pPr"));
    append(p, control);
    children(content).forEach(remove);
    append(content, ...inside);
  } else if (!isW(parent(control), "p") && !isW(parent(control), "hyperlink")) {
    return null;
  }
  return new Tag("blank", new Map([["name", name || title], ["title", title], ["control", "true"]]), false, `content control '${title || name}'`);
}

/** The text for a value, by the switches of a merge field. */
export function blankText(tag: Tag, value: unknown): string {
  const date = tag.get("@") ? toDate(value) : null;
  const number = tag.get("#") ? toNumber(value) : null;
  let text = date ? formatDate(date, tag.get("@")) : number !== null ? formatNumber(number, tag.get("#")).text : toText(value);
  const style = tag.get("*");
  if (style === "upper") text = text.toUpperCase();
  else if (style === "lower") text = text.toLowerCase();
  else if (style === "firstcap") text = text.charAt(0).toUpperCase() + text.slice(1);
  else if (style === "caps") text = text.replace(/(^|\s)(\p{L})/gu, (all) => all.toUpperCase());
  return text && tag.get("b") + text + tag.get("f");
}

type Runs = (text: string, format: Element | null) => Element[];

function choose(options: { text: string; value: string }[], value: unknown): number {
  const wanted = toText(value).trim().toLowerCase();
  return options.findIndex((o) => [o.text, o.value].some((t) => t.trim().toLowerCase() === wanted));
}

/** Fill a content control in place. */
export function fillControl(control: Element, value: unknown, runs: Runs): void {
  const props = child(control, "sdtPr")!;
  const content = child(control, "sdtContent")!;
  const list = child(props, "dropDownList") ?? child(props, "comboBox");
  const date = child(props, "date");
  const box = child(props, "checkbox", W14);
  let text = toText(value);
  if (box) {
    const state = (name: string, usual: string): string => {
      const code = child(box, name, W14)?.getAttributeNS(W14, "val");
      return String.fromCodePoint(parseInt(code || usual, 16));
    };
    const on = isYes(value);
    let checked = child(box, "checked", W14);
    if (!checked) {
      checked = box.ownerDocument!.createElementNS(W14, "w14:checked");
      box.insertBefore(checked, box.firstChild);
    }
    checked.setAttributeNS(W14, "w14:val", on ? "1" : "0");
    text = on ? state("checkedState", "2612") : state("uncheckedState", "2610");
  } else if (list && text) {
    const options = allW(list, "listItem").map((o) => ({ value: getW(o, "value"), text: getW(o, "displayText") || getW(o, "value") }));
    const found = options[choose(options, value)];
    if (!found && isW(list, "dropDownList")) throw new DocgenError(`'${text}' is not one of its choices (${options.map((o) => o.text).join(", ")})`);
    text = found?.text ?? text;
  } else if (date) {
    const day = toDate(value);
    if (text && !day) throw new DocgenError(`'${text}' is not a date`);
    const format = child(date, "dateFormat");
    if (day) {
      setW(date, "fullDate", day.toISOString().slice(0, 19) + "Z");
      text = formatDate(day, (format && getW(format, "val")) || "M/d/yyyy");
    }
  }
  const prompt = child(props, "showingPlcHdr");
  const run = firstW(content, "r");
  const old = (!prompt && run && child(run, "rPr")) || child(props, "rPr");
  // Word would put the linked value back when it opens the file.
  children(props).filter((c) => c.localName === "dataBinding" || c === prompt).forEach(remove);
  children(content).forEach(remove);
  append(content, ...runs(text, old ? copy(old) : null));
}

/** Fill a form field in place. nodes are its runs, each with one thing in it. */
export function fillFormField(nodes: Element[], kind: string, value: unknown, runs: Runs): Element[] {
  const data = firstW(nodes[0]!, "ffData")!;
  if (kind === "FORMCHECKBOX") {
    const box = child(data, "checkBox") ?? makeW(data, "checkBox");
    if (!parent(box)) append(data, box);
    allW(box, "checked").forEach(remove);
    append(box, makeW(box, "checked", { val: isYes(value) ? "1" : "0" }));
    return nodes;
  }
  let text = toText(value);
  if (kind === "FORMDROPDOWN") {
    const list = child(data, "ddList");
    const options = list ? allW(list, "listEntry").map((o) => ({ text: getW(o, "val"), value: getW(o, "val") })) : [];
    const index = choose(options, value);
    if (!list || index < 0) throw new DocgenError(`'${text}' is not one of its choices (${options.map((o) => o.text).join(", ")})`);
    allW(list, "result").forEach(remove);
    list.insertBefore(makeW(list, "result", { val: String(index) }), list.firstChild);
    return nodes;
  }
  const at = (type: string): number => nodes.findIndex((r) => allW(r, "fldChar").some((c) => getW(c, "fldCharType") === type));
  const [separate, end] = [at("separate"), at("end")];
  const old = separate >= 0 ? nodes.slice(separate + 1, end) : [];
  const format = child(old[0] ?? nodes[0]!, "rPr") ?? null;
  const head = nodes.slice(0, separate >= 0 ? separate + 1 : end);
  if (separate < 0) {
    const run = makeW(nodes[0]!, "r");
    append(run, makeW(run, "fldChar", { fldCharType: "separate" }));
    head.push(run);
  }
  return [...head, ...runs(text, format ? copy(format) : null), nodes[end]!];
}


/**
 * Windward keeps a list of tags in document variables named WR_TAGS0, WR_TAGS1 and so on: compressed XML, as in
 * '<14.0.282.0:62>eJyz...'. Where Word leaves too little room for a whole tag, the document has only its beginning, as in
 * "<wr:if select='/a/b[(c...", and the whole tag has to come from somewhere else in the file.
 *
 * The layout of that list is not documented, so entries are found by what they contain: a whole tag, and any other value
 * that a content control refers to.
 */
import { inflateSync, constants } from "node:zlib";

import { all, allW, attributesOf, children, getW, parseXml, type Element } from "./dom.ts";
import type { Package } from "./package.ts";

/** Room for tags: more than a template could need, and little enough to unpack. */
const MAX_SIZE = 100 * 1024 * 1024;

export interface StoredTag {
  /** The tag as it is written in a document. */
  text: string;
  /** The other values of its entry, such as an id. */
  keys: Set<string>;
}

export const isShortened = (text: string): boolean => /(\.\.\.|…)\s*$/.test(text);

export class TagStore {
  readonly tags: StoredTag[] = [];
  /** What the list looks like, without any of its values, for when a tag isn't found. */
  readonly shape: string;

  constructor(pkg: Package) {
    const shapes = new Set<string>();
    for (const settings of pkg.related(pkg.main, "/settings")) {
      if (!pkg.has(settings)) continue;
      const parts = allW(pkg.xml(settings), "docVar")
        .map((v) => ({ number: Number(/^WR_TAGS(\d+)$/.exec(getW(v, "name"))?.[1] ?? NaN), text: getW(v, "val") }))
        .filter((v) => !Number.isNaN(v.number)).sort((a, b) => a.number - b.number).map((v) => v.text);
      for (const root of unpack(parts)) {
        if (!root) {
          shapes.add("not readable");
          continue;
        }
        for (const el of all(root)) {
          this.add(el);
          shapes.add(pathOf(el));
        }
      }
    }
    this.shape = [...shapes].slice(0, 12).join(", ");
  }

  private add(el: Element): void {
    // The tag itself can be the element, or its text or one of its attributes.
    const own = [...attributesOf(el), ...(children(el).length ? [] : [el.textContent ?? ""])].filter(Boolean);
    const text = own.find((v) => /^\s*<\/?wr:\w/.test(v));
    if (text === undefined || isShortened(text)) return;
    const near = [el, el.parentNode as Element | null].filter((e) => e?.nodeType === 1 && (e === el || children(e!).filter((c) => c.localName === el.localName).length === 1));
    const values = near.flatMap((e) => [...attributesOf(e!), ...children(e!).filter((c) => !children(c).length).map((c) => c.textContent ?? "")]);
    this.tags.push({ text: text.trim(), keys: new Set([...own, ...values].map((v) => v.trim()).filter((v) => v && v !== text.trim())) });
  }

  /** The whole tag for one of these keys, or for the beginning of a tag. Nothing if it isn't clear which one it is. */
  find(keys: string[], beginning = ""): string | null {
    const byKey = this.tags.filter((t) => keys.some((k) => t.keys.has(k)));
    const start = same(beginning.replace(/(&\w*)?(\.\.\.|…)\s*$/, ""));
    const fits = (t: StoredTag): boolean => !start || same(t.text).startsWith(start);
    for (const list of [byKey, start ? this.tags : []]) {
      const texts = new Set(list.filter(fits).map((t) => t.text));
      if (texts.size === 1) return [...texts][0]!;
    }
    return null;
  }
}

const same = (text: string): string => text.replace(/[‘’]/g, "'").replace(/[“”]/g, '"').replace(/&apos;/g, "'").replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&").replace(/\s+/g, " ").trim();

function pathOf(el: Element): string {
  const names: string[] = [];
  for (let e: Element | null = el; e?.nodeType === 1; e = e.parentNode as Element | null) names.unshift(e.nodeName);
  return `${names.join("/")}[${Array.from(el.attributes).map((a) => `${a.name}:${a.value.length}`).join(" ")}]${children(el).length ? "" : `(${(el.textContent ?? "").length})`}`
    .replace(/\d+/g, (n) => (n.length > 2 ? "99+" : n));
}

/** One long list can be spread over several variables, or each can have a list of its own. */
function unpack(parts: string[]): (Element | null)[] {
  const header = /^\s*<[\d.]+:\d+>/;
  const lists: string[] = [];
  for (const part of parts) {
    if (header.test(part) || !lists.length) lists.push(part);
    else lists[lists.length - 1] += part;
  }
  return lists.map((list) => {
    try {
      const packed = Buffer.from(list.replace(header, ""), "base64");
      // Some versions leave out the end of the compressed data.
      const xml = inflateSync(packed, { finishFlush: constants.Z_SYNC_FLUSH, maxOutputLength: MAX_SIZE });
      return parseXml(new Uint8Array(xml));
    } catch {
      return null;
    }
  });
}

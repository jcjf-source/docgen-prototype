/** Turn the simple HTML that data often contains into Word runs. */
import { Parser } from "htmlparser2";

import { append, child, children, cleanText, copy, makeW, R, remove, setText, type Element } from "./dom.ts";

// Order of these elements inside w:rPr, from the schema.
const ORDER = ("rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid " +
  "vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang " +
  "eastAsianLayout specVanish oMath").split(" ");
const STYLES: Record<string, [string, string?]> = {
  b: ["b"], strong: ["b"], i: ["i"], em: ["i"], u: ["u", "single"], s: ["strike"], strike: ["strike"], del: ["strike"],
  sup: ["vertAlign", "superscript"], sub: ["vertAlign", "subscript"],
  h1: ["b"], h2: ["b"], h3: ["b"], h4: ["b"], h5: ["b"], h6: ["b"],
};
const BLOCKS = new Set("p div ul ol li tr table h1 h2 h3 h4 h5 h6 blockquote".split(" "));
const SKIPPED = new Set(["script", "style", "head", "title"]);

export const isUrl = (url: string): boolean => /^(https?|mailto|ftp|tel):/i.test(url);

/** Set a property in w:rPr, keeping the order that the schema asks for. */
export function putProperty(format: Element, name: string, value?: string): void {
  const old = child(format, name);
  if (old) remove(old);
  const el = makeW(format, name, value === undefined ? {} : { val: value });
  const later = children(format).find((c) => ORDER.indexOf(c.localName!) > ORDER.indexOf(name));
  format.insertBefore(el, later ?? null);
}

export function htmlRuns(html: string, near: Element, format: Element | null, addLink: (url: string) => string): Element[] {
  const out: Element[] = [];
  const open: { tag: string; href?: string; color?: string }[] = [];
  const lists: { ordered: boolean; count: number }[] = [];
  let pendingBreak = false;
  let anyText = false;
  let buffer = "";

  const addRun = (content: Element): void => {
    const run = makeW(near, "r");
    const props = format ? copy(format) : makeW(near, "rPr");
    let url: string | undefined;
    for (const { tag, href, color } of open) {
      const style = STYLES[tag];
      if (style) putProperty(props, ...style);
      if (color) putProperty(props, "color", color);
      if (tag === "a" && isUrl(href ?? "")) {
        url = href;
        putProperty(props, "color", "0563C1");
        putProperty(props, "u", "single");
      }
    }
    if (children(props).length) append(run, props);
    if (pendingBreak) append(run, makeW(near, "br"));
    pendingBreak = false;
    append(run, content);
    if (!url) {
      out.push(run);
      return;
    }
    const link = makeW(near, "hyperlink");
    link.setAttributeNS(R, "r:id", addLink(url));
    append(link, run);
    out.push(link);
  };
  const addText = (text: string): void => {
    const t = makeW(near, "t");
    setText(t, text);
    addRun(t);
    anyText = true;
  };
  const flush = (): void => {
    const text = buffer.replace(/[ \t\r\n]+/g, " ");
    buffer = "";
    if (open.some((o) => SKIPPED.has(o.tag))) return;
    const atStart = pendingBreak || !anyText;
    if (text.trim() || (text && !atStart)) addText(atStart ? text.trimStart() : text);
  };

  const parser = new Parser({
    ontext: (text) => {
      buffer += text;
    },
    onopentag: (tag, attrs) => {
      flush();
      if (tag === "br") addRun(makeW(near, "br"));
      if (["br", "img", "hr", "input", "meta", "link"].includes(tag)) return;
      if (BLOCKS.has(tag)) pendingBreak = anyText;
      if (tag === "ul" || tag === "ol") lists.push({ ordered: tag === "ol", count: 0 });
      const color = /(?<![-\w])color\s*:\s*#([0-9a-f]{6})/i.exec(attrs["style"] ?? "")?.[1]?.toUpperCase();
      open.push({ tag, href: attrs["href"], color });
      const list = lists.at(-1);
      if (tag === "li" && list) addText(list.ordered ? `${++list.count}. ` : "\u2022 ");
    },
    onclosetag: (tag) => {
      flush();
      const at = open.findLastIndex((o) => o.tag === tag);
      if (at >= 0) open.length = at;
      if (tag === "ul" || tag === "ol") lists.pop();
      if (BLOCKS.has(tag)) pendingBreak = anyText;
    },
  });
  parser.end(cleanText(html));
  flush();
  return out;
}

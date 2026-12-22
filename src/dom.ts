/** XML helpers, and the namespaces used inside Word files. */
import { DOMParser, XMLSerializer, type Document, type Element, type Node } from "@xmldom/xmldom";

import { DocgenError, errorMessage } from "./errors.ts";

export type { Document, Element, Node };

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
export const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
export const PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
export const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
export const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
export const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
export const TYPES = "http://schemas.openxmlformats.org/package/2006/content-types";
const XML = "http://www.w3.org/XML/1998/namespace";

export function parseXml(text: string | Uint8Array): Element {
  let source = typeof text === "string" ? text : decodeXml(text);
  source = source.replace(/^\ufeff/, "").trimStart();
  try {
    const doc = new DOMParser({
      onError: (level, message) => {
        if (level !== "warning") throw new Error(message);
      },
    }).parseFromString(source, "text/xml");
    if (!doc.documentElement) throw new Error("it is empty");
    return doc.documentElement;
  } catch (error) {
    throw new DocgenError(errorMessage(error).split("\n")[0] ?? "it is not XML", { cause: error });
  }
}

/** Decode by byte order mark, then by the encoding named in the XML declaration. */
function decodeXml(data: Uint8Array): string {
  if (data[0] === 0xff && data[1] === 0xfe) return new TextDecoder("utf-16le").decode(data);
  if (data[0] === 0xfe && data[1] === 0xff) return new TextDecoder("utf-16be").decode(data);
  const head = new TextDecoder("latin1").decode(data.subarray(0, 200));
  const name = /^\s*<\?xml[^>]*encoding\s*=\s*["']([\w-]+)["']/.exec(head)?.[1] ?? "utf-8";
  try {
    return new TextDecoder(name).decode(data);
  } catch {
    throw new DocgenError(`the encoding '${name}' is not supported`);
  }
}

export function serializeXml(root: Element): string {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(root);
}

export function isElement(node: unknown): node is Element {
  return typeof node === "object" && node !== null && (node as Node).nodeType === 1;
}

export function is(node: Node | null | undefined, ns: string, name: string): node is Element {
  return isElement(node) && node.localName === name && node.namespaceURI === ns;
}

export const isW = (node: Node | null | undefined, name: string): node is Element => is(node, W, name);

export function children(el: Element): Element[] {
  const out: Element[] = [];
  for (let n = el.firstChild; n; n = n.nextSibling) if (isElement(n)) out.push(n);
  return out;
}

export function child(el: Element, name: string, ns = W): Element | undefined {
  return children(el).find((c) => is(c, ns, name));
}

/** The element and everything below it, in document order, as it is now. */
export function all(root: Element, test: (el: Element) => boolean = () => true): Element[] {
  const out: Element[] = [];
  const visit = (el: Element): void => {
    if (test(el)) out.push(el);
    for (let n = el.firstChild; n; n = n.nextSibling) if (isElement(n)) visit(n);
  };
  visit(root);
  return out;
}

export const allW = (root: Element, ...names: string[]): Element[] =>
  all(root, (el) => el.namespaceURI === W && names.includes(el.localName ?? ""));

export function firstW(root: Element, name: string): Element | undefined {
  return allW(root, name).find((el) => el !== root);
}

export function next(el: Element): Element | null {
  let n: Node | null = el.nextSibling;
  while (n && !isElement(n)) n = n.nextSibling;
  return n;
}

export function previous(el: Element): Element | null {
  let n: Node | null = el.previousSibling;
  while (n && !isElement(n)) n = n.previousSibling;
  return n;
}

export function parent(el: Node): Element | null {
  return isElement(el.parentNode) ? el.parentNode : null;
}

export function ancestor(el: Node, name: string, ns = W): Element | null {
  let p = parent(el);
  while (p && !is(p, ns, name)) p = parent(p);
  return p;
}

export function remove(el: Node): void {
  el.parentNode?.removeChild(el);
}

export function before(ref: Element, ...nodes: Element[]): void {
  for (const n of nodes) ref.parentNode!.insertBefore(n, ref);
}

export function after(ref: Element, node: Element): void {
  ref.parentNode!.insertBefore(node, ref.nextSibling);
}

export function append(el: Element, ...nodes: Element[]): void {
  for (const n of nodes) el.appendChild(n);
}

export function prepend(el: Element, node: Element): void {
  el.insertBefore(node, el.firstChild);
}

export function copy(el: Element, deep = true): Element {
  return el.cloneNode(deep) as Element;
}

/** Make a w: element in the same document as near. */
export function makeW(near: Node, name: string, attrs: Record<string, string> = {}): Element {
  const doc = (near.nodeType === 9 ? near : near.ownerDocument) as Document;
  const el = doc.createElementNS(W, "w:" + name);
  for (const [k, v] of Object.entries(attrs)) setW(el, k, v);
  return el;
}

export const getW = (el: Element, name: string): string => el.getAttributeNS(W, name) ?? "";
export const setW = (el: Element, name: string, value: string): void => el.setAttributeNS(W, "w:" + name, value);

export function setText(t: Element, text: string): void {
  t.textContent = text;
  t.setAttributeNS(XML, "xml:space", "preserve");
}

/** Characters that XML can't hold are dropped. */
export function cleanText(text: string): string {
  return text.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, "").toWellFormed();
}

export const attributesOf = (el: Element): string[] => Array.from(el.attributes).map((a) => a.value);

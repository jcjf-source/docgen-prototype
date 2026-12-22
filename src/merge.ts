/** Copy the content of one Word document into another. */
import { after, all, allW, append, before, child, children, firstW, getW, isW, parseXml, R, remove, setW, W, type Element } from "./dom.ts";
import { Package, WORD_TYPES } from "./package.ts";

/** Return the guest's body blocks, with everything they refer to added to the host. */
export function importBlocks(guest: Package, host: Package, hostPart: string): Element[] {
  const document = host.xml(hostPart).ownerDocument!;
  const holder = document.createElement("holder");
  const body = child(guest.xml(guest.main), "body");
  for (const block of body ? children(body) : []) {
    if (!isW(block, "sectPr")) holder.appendChild(document.importNode(block, true));
  }
  // Section settings, notes and comments stay behind.
  allW(holder, "sectPr", "footnoteReference", "endnoteReference", "commentReference", "commentRangeStart", "commentRangeEnd")
    .forEach(remove);
  const numbers = copyNumbering(guest, host);
  copyStyles(guest, host, numbers);
  renumber(holder, numbers);
  copyRelationships(holder, guest, host, hostPart, new Map());
  return children(holder);
}

function renumber(root: Element, numbers: Map<string, string>): void {
  for (const el of allW(root, "numId")) setW(el, "val", numbers.get(getW(el, "val")) ?? getW(el, "val"));
}

/** Add styles the host lacks. A style that both have keeps the host's look. */
function copyStyles(guest: Package, host: Package, numbers: Map<string, string>): void {
  const from = guest.related(guest.main, "/styles")[0];
  const to = host.related(host.main, "/styles")[0];
  if (!from || !to) return;
  const root = host.xml(to);
  const have = new Set(allW(root, "style").map((s) => getW(s, "styleId")));
  for (const style of allW(guest.xml(from), "style")) {
    if (have.has(getW(style, "styleId"))) continue;
    const added = root.ownerDocument!.importNode(style, true) as Element;
    added.removeAttributeNS(W, "default");
    renumber(added, numbers);
    append(root, added);
  }
}

/** Copy list definitions under new numbers. Returns old number to new number. */
function copyNumbering(guest: Package, host: Package): Map<string, string> {
  const numbers = new Map<string, string>();
  const from = guest.related(guest.main, "/numbering")[0];
  if (!from) return numbers;
  let to = host.related(host.main, "/numbering")[0];
  if (!to) {
    to = host.addPart("word/numbering{}.xml", parseXml(`<w:numbering xmlns:w="${W}"/>`), WORD_TYPES + "numbering+xml");
    host.addRel(host.main, R + "/numbering", "/" + to);
  }
  const root = host.xml(to);
  const highest = (name: string, id: string, none: number): number =>
    Math.max(none, ...children(root).filter((c) => isW(c, name)).map((c) => Number(getW(c, id))));
  let nextAbstract = highest("abstractNum", "abstractNumId", -1) + 1;
  let nextNumber = highest("num", "numId", 0) + 1;
  const renamed = new Map<string, string>();
  for (const el of children(guest.xml(from))) {
    const added = root.ownerDocument!.importNode(el, true) as Element;
    if (isW(added, "abstractNum")) {
      renamed.set(getW(el, "abstractNumId"), String(nextAbstract));
      setW(added, "abstractNumId", String(nextAbstract++));
      for (const c of children(added)) if (isW(c, "nsid") || isW(c, "tmpl")) remove(c); // Word merges lists that share these
      const firstNumber = child(root, "num");
      if (firstNumber) before(firstNumber, added);
      else append(root, added);
    } else if (isW(added, "num")) {
      numbers.set(getW(el, "numId"), String(nextNumber));
      setW(added, "numId", String(nextNumber++));
      const ref = firstW(added, "abstractNumId");
      if (ref) setW(ref, "val", renamed.get(getW(ref, "val")) ?? "0");
      const last = children(root).findLast((c) => isW(c, "num"));
      if (last) after(last, added);
      else append(root, added);
    }
  }
  return numbers;
}

function copyRelationships(root: Element, guest: Package, host: Package, hostPart: string, copied: Map<string, string>): void {
  for (const el of all(root)) {
    for (const attr of Array.from(el.attributes)) {
      if (attr.namespaceURI !== R) continue;
      const rel = guest.rel(guest.main, attr.value);
      if (!rel) continue;
      const external = rel.getAttribute("TargetMode") === "External";
      const target = external ? rel.getAttribute("Target")! : "/" + copyPart(guest, guest.target(guest.main, rel), host, copied);
      el.setAttributeNS(R, attr.name, host.addRel(hostPart, rel.getAttribute("Type")!, target, external));
    }
  }
}

function copyPart(guest: Package, name: string, host: Package, copied: Map<string, string>): string {
  const done = copied.get(name);
  if (done) return done;
  const dot = name.lastIndexOf(".");
  const pattern = name.slice(0, dot).replace(/[{}]/g, "") + "_i{}" + name.slice(dot);
  const added = host.addPart(pattern, guest.bytes(name), guest.contentType(name) ?? "application/octet-stream");
  copied.set(name, added);
  copyPartRels(guest, name, host, added, (target) => copyPart(guest, target, host, copied));
  return added;
}

/** Give a copied part the same relationships as the original. */
export function copyPartRels(from: Package, name: string, to: Package, added: string, target: (part: string) => string, skip = ""): void {
  for (const rel of from.rels(name)) {
    if (skip && rel.getAttribute("Type")?.endsWith(skip)) continue;
    const attrs = Object.fromEntries(Array.from(rel.attributes).map((a) => [a.name, a.value]));
    if (attrs["TargetMode"] !== "External") attrs["Target"] = "/" + target(from.target(name, rel));
    to.putRel(added, attrs);
  }
}


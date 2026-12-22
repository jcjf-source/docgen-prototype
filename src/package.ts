/** Read and write the parts of a .docx file. */
import { posix } from "node:path";

import { strToU8, unzipSync, zipSync } from "fflate";

import { all, allW, children, is, parseXml, RELS, remove, serializeXml, TYPES, type Element } from "./dom.ts";
import { DocgenError, errorMessage } from "./errors.ts";

const MAX_UNZIPPED = 500 * 1024 * 1024;
const TYPES_PART = "[Content_Types].xml";
export const WORD_TYPES = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
const DOCUMENT_TYPE = WORD_TYPES + "document.main+xml";
const WORD_MAIN = new Set([
  DOCUMENT_TYPE,
  WORD_TYPES + "template.main+xml",
  "application/vnd.ms-word.document.macroEnabled.main+xml",
  "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
]);

export class Package {
  /** The name of the main document part, normally word/document.xml. */
  readonly main: string;
  private readonly parts = new Map<string, Uint8Array>();
  private readonly trees = new Map<string, Element>();

  constructor(data: Uint8Array) {
    let size = 0;
    let files;
    try {
      files = unzipSync(data, {
        filter: (file) => {
          size += file.originalSize;
          if (size > MAX_UNZIPPED) throw new DocgenError("the template is too large");
          return !file.name.endsWith("/");
        },
      });
    } catch (error) {
      if (error instanceof DocgenError) throw error;
      throw new DocgenError("the template is not a Word .docx file", { cause: error });
    }
    for (const [name, content] of Object.entries(files)) this.parts.set(name, content);
    const main = this.parts.has(TYPES_PART) ? this.related("", "/officeDocument")[0] : undefined;
    if (!main || !this.has(main) || !WORD_MAIN.has(this.contentType(main) ?? "")) {
      throw new DocgenError("only Word templates (.docx, .dotx, .docm) are supported");
    }
    this.main = main;
  }

  names(): string[] {
    return [...new Set([...this.parts.keys(), ...this.trees.keys()])];
  }

  has(name: string): boolean {
    return this.parts.has(name) || this.trees.has(name);
  }

  /** The root element of an XML part. Changes to it are saved. */
  xml(name: string): Element {
    let root = this.trees.get(name);
    if (!root) {
      try {
        root = parseXml(this.parts.get(name) ?? "");
      } catch (error) {
        throw new DocgenError(`the template part ${name} is damaged: ${errorMessage(error)}`, { cause: error });
      }
      this.trees.set(name, root);
    }
    return root;
  }

  setXml(name: string, root: Element): void {
    this.trees.set(name, root);
  }

  bytes(name: string): Uint8Array {
    const root = this.trees.get(name);
    if (root) return strToU8(serializeXml(root));
    const data = this.parts.get(name);
    if (!data) throw new DocgenError(`the template refers to a part that is missing: ${name}`);
    return data;
  }

  contentType(name: string): string | null {
    const types = children(this.xml(TYPES_PART));
    const own = types.find((t) => t.localName === "Override" && t.getAttribute("PartName") === "/" + name);
    const ending = name.split(".").at(-1)!.toLowerCase();
    const usual = types.find((t) => t.localName === "Default" && t.getAttribute("Extension")?.toLowerCase() === ending);
    return (own ?? usual)?.getAttribute("ContentType") ?? null;
  }

  setType(name: string, contentType: string): void {
    const types = this.xml(TYPES_PART);
    let el = children(types).find((t) => t.getAttribute("PartName") === "/" + name);
    if (!el) {
      el = types.ownerDocument!.createElementNS(TYPES, "Override");
      el.setAttribute("PartName", "/" + name);
      types.appendChild(el);
    }
    el.setAttribute("ContentType", contentType);
  }

  private static relsName(part: string): string {
    return posix.join(posix.dirname(part), "_rels", posix.basename(part) + ".rels");
  }

  private relsRoot(part: string): Element {
    const name = Package.relsName(part);
    if (!this.has(name)) this.trees.set(name, parseXml(`<Relationships xmlns="${RELS}"/>`));
    return this.xml(name);
  }

  rels(part: string): Element[] {
    return this.has(Package.relsName(part)) ? children(this.relsRoot(part)).filter((r) => is(r, RELS, "Relationship")) : [];
  }

  rel(part: string, id: string): Element | undefined {
    return this.rels(part).find((r) => r.getAttribute("Id") === id);
  }

  /** The part that an internal relationship points to. */
  target(part: string, rel: Element): string {
    const target = rel.getAttribute("Target") ?? "";
    return target.startsWith("/") ? target.slice(1) : posix.join(posix.dirname(part), target);
  }

  related(part: string, typeEnding: string): string[] {
    return this.rels(part)
      .filter((r) => r.getAttribute("Type")?.endsWith(typeEnding) && r.getAttribute("TargetMode") !== "External")
      .map((r) => this.target(part, r));
  }

  /** Add a relationship, or find the one that is there, and return its id. */
  addRel(part: string, type: string, target: string, external = false): string {
    const rels = this.rels(part);
    const same = rels.find((r) => r.getAttribute("Type") === type && r.getAttribute("Target") === target);
    if (same) return same.getAttribute("Id")!;
    const used = rels.map((r) => Number(/^rId(\d+)$/.exec(r.getAttribute("Id") ?? "")?.[1] ?? 0));
    const id = `rId${Math.max(0, ...used) + 1}`;
    this.putRel(part, { Id: id, Type: type, Target: target, ...(external ? { TargetMode: "External" } : {}) });
    return id;
  }

  putRel(part: string, attrs: Record<string, string>): void {
    const root = this.relsRoot(part);
    const el = root.ownerDocument!.createElementNS(RELS, "Relationship");
    for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
    root.appendChild(el);
  }

  /** Add a part under a free name; '{}' in the pattern becomes a number. */
  addPart(pattern: string, content: Uint8Array | Element, contentType: string): string {
    let n = 1;
    while (this.has(pattern.replace("{}", String(n)))) n += 1;
    const name = pattern.replace("{}", String(n));
    if (content instanceof Uint8Array) this.parts.set(name, content);
    else this.trees.set(name, content);
    if (this.contentType(name) !== contentType) this.setType(name, contentType);
    return name;
  }

  /** Save as an ordinary .docx. Macros are left out. */
  save(): Uint8Array {
    if (this.contentType(this.main) !== DOCUMENT_TYPE) {
      this.setType(this.main, DOCUMENT_TYPE);
      this.dropMacros();
    }
    const names = new Set([TYPES_PART, ...this.parts.keys(), ...this.trees.keys()]);
    return zipSync(Object.fromEntries([...names].map((name) => [name, this.bytes(name)])));
  }

  private dropMacros(): void {
    for (const rel of this.rels(this.main)) {
      if (!/vbaProject|keyMapCustomizations/.test(rel.getAttribute("Type") ?? "")) continue;
      const name = this.target(this.main, rel);
      const gone = [name, ...this.related(name, "wordVbaData"), Package.relsName(name)];
      remove(rel);
      for (const part of gone) {
        this.parts.delete(part);
        this.trees.delete(part);
        for (const t of children(this.xml(TYPES_PART))) if (t.getAttribute("PartName") === "/" + part) remove(t);
      }
    }
  }
}

/** Whether a template was made for Windward. */
export function hasWindwardTags(pkg: Package): boolean {
  return storyParts(pkg).some((part) => {
    const root = pkg.xml(part);
    const text = allW(root, "t", "instrText").map((t) => t.textContent).join("");
    const inAttribute = (el: Element): boolean => Array.from(el.attributes).some((a) => a.value.includes("<wr:"));
    return /<wr:/.test(text) || all(root, inAttribute).length > 0;
  });
}

/** The parts of a document that can hold tags. The body is first, so headers can use its variables. */
export function storyParts(pkg: Package): string[] {
  const endings = ["/header", "/footer", "/footnotes", "/endnotes"];
  return [...new Set([pkg.main, ...endings.flatMap((e) => pkg.related(pkg.main, e))])];
}

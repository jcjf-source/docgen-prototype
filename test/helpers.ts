/** Small builders for templates, in the forms Windward's designer writes. */
import { strToU8, zipSync } from "fflate";

import { all, allW, children, isW, type Element } from "../src/dom.ts";
import { Engine, makeSource, type EngineOptions, type Result, type Source } from "../src/index.ts";
import { Package } from "../src/package.ts";

export const NAMESPACES =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const RELATIONS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const WORD = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

export const escape = (text: string): string => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
export const run = (text: string): string => `<w:r><w:t xml:space="preserve">${escape(text)}</w:t></w:r>`;

/** The field form: { AUTOTEXTLIST \t "<wr:...>" }. */
export function field(tag: string): string {
  const inside = [
    '<w:fldChar w:fldCharType="begin"/>', `<w:instrText xml:space="preserve">${escape(` AUTOTEXTLIST  \\t "${tag}" `)}</w:instrText>`,
    '<w:fldChar w:fldCharType="separate"/>', "<w:t>[tag]</w:t>", '<w:fldChar w:fldCharType="end"/>',
  ];
  return inside.map((x) => `<w:r>${x}</w:r>`).join("");
}

/** Text, or a list in which anything that starts with a tag becomes a field. */
export type Parts = string | string[];
export type Block = Parts | { rows: Parts[][] } | { xml: string };

export function paragraph(parts: Parts): string {
  const made = [parts].flat().map((part) => (/^<\/?wr:/.test(part) ? field(part) : run(part)));
  return `<w:p>${made.join("")}</w:p>`;
}

function blockXml(block: Block): string {
  if (typeof block === "string" || Array.isArray(block)) return paragraph(block);
  if ("xml" in block) return block.xml;
  const rows = block.rows.map((row) => `<w:tr>${row.map((cell) => `<w:tc><w:tcPr/>${paragraph(cell)}</w:tc>`).join("")}</w:tr>`);
  return `<w:tbl><w:tblPr/><w:tblGrid/>${rows.join("")}</w:tbl>`;
}

export interface Extra {
  /** Relationship id, type, part name under word/, content type and content. */
  parts?: { id: string; type: string; name: string; contentType: string; data: string | Uint8Array }[];
  section?: string;
}

export function template(blocks: Block[], { parts = [], section = "" }: Extra = {}): Uint8Array {
  const rel = (id: string, type: string, target: string): string => `<Relationship Id="${id}" Type="${RELATIONS}${type}" Target="${target}"/>`;
  const rels = (inside: string): string => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${inside}</Relationships>`;
  const files: Record<string, string | Uint8Array> = {
    "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WORD}document.main+xml"/>` +
      parts.map((p) => `<Override PartName="/word/${p.name}" ContentType="${p.contentType}"/>`).join("") + "</Types>",
    "_rels/.rels": rels(rel("rId1", "officeDocument", "word/document.xml")),
    "word/document.xml": `<w:document ${NAMESPACES}><w:body>${blocks.map(blockXml).join("")}<w:sectPr>${section}</w:sectPr></w:body></w:document>`,
    "word/_rels/document.xml.rels": rels(parts.map((p) => rel(p.id, p.type, p.name)).join("")),
  };
  for (const p of parts) files["word/" + p.name] = p.data;
  return zipSync(Object.fromEntries(Object.entries(files).map(([name, data]) => [name, typeof data === "string" ? strToU8(data) : data])));
}

export interface RenderOptions extends EngineOptions {
  xml?: string;
  json?: string;
}

export async function render(data: Uint8Array, { xml, json, ...options }: RenderOptions = {}): Promise<Result> {
  const sources: Record<string, Source> = { ...options.sources };
  if (xml !== undefined) sources[""] = await makeSource({ type: "xml", data: xml });
  if (json !== undefined) sources[""] = await makeSource({ type: "json", data: json });
  return new Engine({ ...options, sources }).render(data);
}

export function open(data: Uint8Array): { pkg: Package; body: Element } {
  const pkg = new Package(data);
  return { pkg, body: children(pkg.xml(pkg.main))[0]! };
}

export function textOf(el: Element): string {
  return all(el).map((e) => (isW(e, "t") ? e.textContent : isW(e, "br") ? "\n" : isW(e, "tab") ? "\t" : "")).join("");
}

export type Line = string | string[][];

/** Body content in order: a string for each paragraph, and a list of rows for each table. */
export function lines(result: { data: Uint8Array }): Line[] {
  return children(open(result.data).body).flatMap((block): Line[] => {
    if (isW(block, "p")) return [textOf(block)];
    if (isW(block, "tbl")) return [allW(block, "tr").map((row) => allW(row, "tc").map(textOf))];
    return [];
  });
}

/** A picture of one colour; 40 by 20 pixels. */
export const PNG = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAACgAAAAUCAIAAABwJOjsAAAAJElEQVR4nO3NMQEAAAgDILV/5xljDxRgMx1XesVisVgsFosLHjCnASdq4S4eAAAAAElFTkSuQmCC", "base64");

/** Describe a template without running it: its data sources, variables and tags. */
import { TagStore } from "./tagstore.ts";
import { refsIn } from "./datasources.ts";
import { DocgenError } from "./errors.ts";
import { all, parseXml, serializeXml, type Element } from "./dom.ts";
import { hasWindwardTags, Package, storyParts } from "./package.ts";
import { isPdf, pdfFieldNames } from "./pdf.ts";
import { DRAWING_TAG, isMarker, isPaired, markerId, Story, type Tag } from "./tags.ts";

function templateTags(template: Uint8Array): Tag[] {
  const pkg = new Package(template);
  const fillControls = !hasWindwardTags(pkg);
  return storyParts(pkg).flatMap((part) => {
    const story = new Story(pkg.xml(part), part, fillControls, new TagStore(pkg));
    return all(story.root).flatMap((el) => {
      const id = el.getAttribute(DRAWING_TAG) ?? (isMarker(el) ? markerId(el) : "");
      return story.tags.get(id) ?? [];
    });
  });
}

export interface Metrics {
  /** Names of the data sources that tags use. */
  datasources: string[];
  /** Variables that the template uses but doesn't set, so the caller has to supply them. */
  parameters: string[];
  /** Names of merge fields, form fields, content controls, placeholders and PDF fields. */
  blanks: string[];
}

export async function metrics(template: Uint8Array): Promise<Metrics> {
  if (isPdf(template)) return { datasources: [], parameters: [], blanks: await pdfFieldNames(template) };
  const blanks = new Set<string>();
  const datasources = new Set<string>();
  const defined = new Set(["series"]);
  const used = new Set<string>();
  for (const tag of templateTags(template)) {
    if (["blank", "section"].includes(tag.name)) {
      if (!tag.closing) blanks.add(tag.get("name"));
      continue;
    }
    if (tag.attrs.has("datasource")) datasources.add(tag.get("datasource"));
    defined.add(tag.get("var")).add(tag.get("varstatus"));
    for (const value of tag.attrs.values()) {
      for (const ref of refsIn(value)) {
        const name = /^\s*@?([\w-]+)/.exec(ref)?.[1];
        if (name) used.add(name);
      }
    }
  }
  return { datasources: [...datasources], parameters: [...used].filter((n) => !defined.has(n)), blanks: [...blanks] };
}

/** An XML document with one element for each tag, nested as in the template. */
export function tagTree(template: Uint8Array): Uint8Array {
  if (isPdf(template)) throw new DocgenError("a PDF form has no tag tree; ask for its metrics instead");
  const root = parseXml("<tags/>");
  const open: Element[] = [root];
  for (const tag of templateTags(template)) {
    if (tag.closing) {
      if (open.length > 1) open.pop();
      continue;
    }
    const el = root.ownerDocument!.createElement("tag");
    el.setAttribute("type", tag.name);
    for (const [key, value] of tag.attrs) if (/^[a-z_][\w.-]*$/i.test(key)) el.setAttribute(key === "type" ? "data-type" : key, value);
    open.at(-1)!.appendChild(el);
    if (isPaired(tag)) open.push(el);
  }
  return new TextEncoder().encode(serializeXml(root));
}

/** Fill the native Word chart that a chart tag is attached to. */
import { after, all, append, before, C, child, children, copy, is, remove, type Element } from "./dom.ts";
import { DocgenError } from "./errors.ts";
import { toDate, toNumber, toSerial, toText } from "./formats.ts";

export interface Series {
  name: string;
  points: [category: string, value: number][];
}

/** The styling comes from the template's chart: each series is a copy of the sample one. */
export function fillChart(root: Element, series: Series[], dates: boolean): void {
  const make = (into: Element, name: string, attrs: Record<string, string> = {}, text?: string): Element => {
    const el = root.ownerDocument!.createElementNS(C, "c:" + name);
    for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
    if (text !== undefined) el.textContent = text;
    into.appendChild(el);
    return el;
  };
  const values = (name: string, kind: "strRef" | "numRef", cells: string, data: string[], format = "General"): Element => {
    const el = make(root, name);
    remove(el);
    const ref = make(el, kind);
    make(ref, "f", {}, "Sheet1!" + cells);
    const cache = make(ref, kind === "strRef" ? "strCache" : "numCache");
    if (kind === "numRef") make(cache, "formatCode", {}, format);
    make(cache, "ptCount", { val: String(data.length) });
    data.forEach((v, i) => make(make(cache, "pt", { idx: String(i) }), "v", {}, v));
    return el;
  };

  const plot = all(root, (el) => is(el, C, "plotArea"))[0];
  const kinds = plot ? children(plot).filter((el) => el.localName!.endsWith("Chart")) : [];
  const kind = kinds.find((k) => child(k, "ser", C));
  if (!kind) throw new DocgenError("the chart in the template has no sample series to copy");
  const samples = children(kind).filter((el) => is(el, C, "ser"));
  const place = root.ownerDocument!.createElementNS(C, "c:place");
  before(samples[0]!, place);
  for (const k of kinds) for (const s of children(k)) if (is(s, C, "ser")) remove(s);

  const scatter = ["scatterChart", "bubbleChart"].includes(kind.localName!);
  series.forEach(({ name, points }, i) => {
    const ser = copy(samples[Math.min(i, samples.length - 1)]!);
    const replaced = ["tx", "cat", "val", "xVal", "yVal", "bubbleSize", "extLst"];
    if (i >= samples.length) replaced.push("spPr"); // let Word pick the next theme colour
    for (const c of children(ser)) if (replaced.includes(c.localName!)) remove(c);
    child(ser, "idx", C)!.setAttribute("val", String(i));
    child(ser, "order", C)!.setAttribute("val", String(i));
    const column = String.fromCharCode(66 + (i % 25));
    const end = points.length + 1;
    if (name) after(child(ser, "order", C)!, values("tx", "strRef", `$${column}$1`, [name]));

    const cells = `$A$2:$A$${end}`;
    const names = points.map((p) => p[0]);
    const days = dates ? names.map(toDate) : [];
    const axis = scatter ? "xVal" : "cat";
    const categories = dates && days.every((d) => d !== null)
      ? values(axis, "numRef", cells, days.map((d) => toText(toSerial(d!))), "m/d/yyyy")
      : scatter ? values(axis, "numRef", cells, names.map((v) => toText(toNumber(v) ?? 0)))
        : values(axis, "strRef", cells, names);
    const amounts = values(scatter ? "yVal" : "val", "numRef", `$${column}$2:$${column}$${end}`, points.map((p) => toText(p[1])));
    // Schema order: ... dLbls, trendline, errBars, cat, val, smooth, shape, extLst
    const tail = children(ser).find((el) => el.localName === "smooth" || el.localName === "shape");
    if (tail) before(tail, categories, amounts);
    else append(ser, categories, amounts);
    before(place, ser);
  });
  remove(place);
  for (const c of children(root)) if (is(c, C, "externalData")) remove(c);
}

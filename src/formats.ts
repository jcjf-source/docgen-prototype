/** Number and date formatting with the Excel-style patterns stored in format='...'. */

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
  "November", "December"];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const COLORS: Record<string, string> = {
  red: "FF0000", blue: "0000FF", green: "008000", black: "000000", white: "FFFFFF", yellow: "FFFF00",
  magenta: "FF00FF", cyan: "00FFFF",
};
const DAY_MS = 86_400_000;
const EPOCH = Date.UTC(1899, 11, 30);

/*
 * A date in a document has no time zone, so dates are kept as Date objects whose UTC fields hold the wall-clock
 * time. Always read them with the getUTC... methods.
 */
export function makeDate(y: number, m: number, d: number, h = 0, mi = 0, s = 0, ms = 0): Date {
  const date = new Date(0);
  date.setUTCFullYear(y, m - 1, d);
  date.setUTCHours(h, mi, s, ms);
  return date;
}

export function now(): Date {
  const n = new Date();
  return makeDate(n.getFullYear(), n.getMonth() + 1, n.getDate(), n.getHours(), n.getMinutes(), n.getSeconds());
}

export const toSerial = (d: Date): number => (d.getTime() - EPOCH) / DAY_MS;

/** A number, or null when the value isn't numeric. */
export function toNumber(value: unknown): number | null {
  if (typeof value === "boolean") return Number(value);
  if (typeof value === "number") return value;
  if (typeof value === "bigint") return Number(value);
  if (typeof value !== "string") return null;
  let text = value.trim();
  const negative = text.startsWith("(") && text.endsWith(")");
  text = text.replace(/^\(+|\)+$/g, "").replace(/[,$]/g, "");
  const percent = text.endsWith("%");
  text = text.replace(/%+$/, "");
  if (!/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(text)) return null;
  let number = Number(text);
  if (percent) number /= 100;
  return negative ? -number : number;
}

function checkedDate(y: number, m: number, d: number, h = 0, mi = 0, s = 0, ms = 0): Date | null {
  if (m < 1 || m > 12 || d < 1 || d > new Date(Date.UTC(2000 + (y % 400), m, 0)).getUTCDate()) return null;
  return h > 23 || mi > 59 || s > 59 ? null : makeDate(y, m, d, h, mi, s, ms);
}

/** A date, or null when the value isn't one. Numbers count days, as in Excel. */
export function toDate(value: unknown): Date | null {
  if (value instanceof Date) return value;
  if (typeof value === "number") {
    const d = new Date(EPOCH + Math.round(value * DAY_MS));
    return Number.isNaN(d.getTime()) ? null : d;
  }
  if (typeof value !== "string") return null;
  const text = value.trim();
  let m = /^(\d{4})-?(\d\d)-?(\d\d)(?:[T ](\d\d):?(\d\d)(?::?(\d\d)(?:[.,](\d+))?)?)?\s*(?:Z|[+-]\d\d:?\d\d)?$/.exec(text);
  if (m) {
    const [y, mo, d, h, mi, s] = m.slice(1, 7).map((p) => Number(p ?? 0)) as [number, number, number, number, number, number];
    return checkedDate(y, mo, d, h, mi, s, Number((m[7] ?? "0").padEnd(3, "0").slice(0, 3)));
  }
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4}|\d{2})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*([AP])M)?)?$/i.exec(text);
  if (m) {
    let year = Number(m[3]);
    if (m[3]!.length === 2) year += year < 69 ? 2000 : 1900;
    let hour = Number(m[4] ?? 0);
    if (m[7]) hour = (hour % 12) + (m[7].toUpperCase() === "P" ? 12 : 0);
    return checkedDate(year, Number(m[1]), Number(m[2]), hour, Number(m[5] ?? 0), Number(m[6] ?? 0));
  }
  m = /^([A-Za-z]+) (\d{1,2}), (\d{4})$/.exec(text);
  const n = /^(\d{1,2}) ([A-Za-z]+) (\d{4})$/.exec(text);
  const [name, day, year] = m ? [m[1]!, m[2], m[3]] : n ? [n[2]!, n[1], n[3]] : ["", "", ""];
  const month = MONTHS.findIndex((x) => [x, x.slice(0, 3)].some((f) => f.toLowerCase() === name.toLowerCase()));
  return month < 0 ? null : checkedDate(Number(year), month + 1, Number(day));
}

/** Write a number without an exponent. */
function plain(value: number): string {
  const text = String(value);
  const m = /^(-?)(\d)(?:\.(\d+))?e([+-]\d+)$/.exec(text);
  if (!m) return text;
  return m[1] + shiftPoint(m[2]! + (m[3] ? "." + m[3] : ""), Number(m[4]));
}

/** Move the decimal point of an unsigned decimal string: exact, unlike multiplying. */
function shiftPoint(text: string, places: number): string {
  const [whole = "", frac = ""] = text.split(".");
  let digits = whole + frac;
  let point = whole.length + places;
  if (point <= 0) {
    digits = "0".repeat(1 - point) + digits;
    point = 1;
  }
  digits = digits.padEnd(point, "0");
  const left = digits.slice(0, point).replace(/^0+(?=\d)/, "");
  const right = digits.slice(point);
  return right ? `${left}.${right}` : left;
}

/** Round an unsigned decimal string half up. */
function roundText(text: string, places: number): string {
  const [whole = "0", frac = ""] = text.split(".");
  if (frac.length <= places) return places ? `${whole}.${frac.padEnd(places, "0")}` : whole;
  let digits = BigInt(whole + frac.slice(0, places));
  if (frac[places]! >= "5") digits += 1n;
  const out = digits.toString().padStart(places + 1, "0");
  return places ? `${out.slice(0, -places)}.${out.slice(-places)}` : out;
}

export function roundHalfUp(value: number, places: number): number {
  if (!Number.isFinite(value)) return value;
  const shifted = shiftPoint(plain(Math.abs(value)), Math.min(places, 0));
  const rounded = Number(shiftPoint(roundText(shifted, Math.max(places, 0)), Math.max(-places, 0)));
  return value < 0 ? -rounded : rounded;
}

/** Default text for a value that has no format. */
export function toText(value: unknown): string {
  if (value === null || value === undefined) return "";
  if (typeof value === "number") return Number.isFinite(value) ? plain(Number(value.toPrecision(15))) : String(value);
  if (value instanceof Date) {
    return formatDate(value, value.getTime() % DAY_MS === 0 ? "m/d/yyyy" : "m/d/yyyy h:mm AM/PM");
  }
  if (value instanceof Uint8Array) return new TextDecoder().decode(value);
  if (Array.isArray(value)) return toText(value[0]);
  return String(value);
}

/**
 * Read 'category:currency;format:$#,##0_)~[Red]($#,##0);'. Sections of the pattern are separated by '~' there,
 * because ';' separates the settings.
 */
export function parseFormat(spec: string): Record<string, string> {
  const out: Record<string, string> = {};
  if (spec.trim() && !/(^|;)\s*(category|format|type|decimals|negformat|currency)\s*:/i.test(spec)) {
    // The pattern on its own, such as format='#,##0.00' or format='dd/MM/yyyy HH:mm'.
    return { format: spec.trim(), category: /[#0]/.test(spec) ? "number" : "date" };
  }
  for (const piece of spec.split(";")) {
    const at = piece.indexOf(":");
    if (at > 0) out[piece.slice(0, at).trim()] ??= piece.slice(at + 1);
  }
  if (out["format"]) out["format"] = out["format"].replaceAll("~", ";");
  return out;
}

function splitSections(pattern: string): string[] {
  const sections = [""];
  let quoted = false;
  for (const [part] of pattern.matchAll(/\\.|[^]/g)) {
    if (part === '"') quoted = !quoted;
    if (part === ";" && !quoted) sections.push("");
    else sections[sections.length - 1] += part;
  }
  return sections;
}

type Token = ["lit" | "digit" | "point" | "comma" | "pct" | "text", string];

function tokenize(section: string): Token[] {
  const out: Token[] = [];
  // '_x' is a space as wide as x and '*x' fills the cell: they only align columns in Excel.
  for (const [part] of section.matchAll(/\\.|"[^"]*"?|[_*].?|[^]/g)) {
    const c = part[0]!;
    if (c === "\\" && part.length > 1) out.push(["lit", part[1]!]);
    else if (c === '"') out.push(["lit", part.replaceAll('"', "")]);
    else if (c === "_" || c === "*") continue;
    else if ("0#?".includes(c)) out.push(["digit", c]);
    else if (c === ".") out.push(["point", c]);
    else if (c === ",") out.push(["comma", c]);
    else if (c === "%") out.push(["pct", c]);
    else if (c === "@") out.push(["text", c]);
    else out.push(["lit", c]);
  }
  return out;
}

/** Format a number. The colour, such as [Red], is returned beside the text. */
export function formatNumber(value: number, pattern: string): { text: string; color?: string } {
  if (!pattern || pattern.trim().toLowerCase() === "general" || !Number.isFinite(value)) return { text: toText(value) };
  const sections = splitSections(pattern);
  const negative = value < 0;
  let section = sections[0]!;
  let showMinus = negative;
  if (negative && sections[1]) {
    section = sections[1];
    showMinus = false;
  } else if (value === 0 && sections.length > 2) {
    section = sections[2]!;
  }
  let color: string | undefined;
  for (const m of section.matchAll(/\[([^\]]*)\]/g)) color = COLORS[m[1]!.toLowerCase()] ?? color;
  section = section
    .replace(/\[\$([^\]-]*)[^\]]*\]/g, (_, symbol: string) => symbol.replace(/[^]/g, "\\$&"))
    .replace(/\[[^\]]*\]/g, "");

  const tokens = tokenize(section);
  const first = tokens.findIndex(([kind]) => kind === "digit");
  if (first < 0) return { text: tokens.map(([k, t]) => (k === "text" ? toText(value) : t)).join(""), color };
  const last = tokens.findLastIndex(([kind]) => kind === "digit");
  let point = tokens.findIndex(([kind]) => kind === "point");
  if (point < 0) point = Infinity;
  const wholeSpec = tokens.filter(([k], i) => k === "digit" && i < point).map(([, t]) => t).join("");
  const fracSpec = tokens.filter(([k], i) => k === "digit" && i > point).map(([, t]) => t).join("");
  let grouping = false;
  let shift = 0;
  tokens.forEach(([kind], i) => {
    if (kind === "pct") shift += 2;
    else if (kind === "comma" && i > last) shift -= 3;
    else if (kind === "comma" && i > first && i < point) grouping = true;
  });
  const digits = roundText(shiftPoint(plain(Math.abs(value)), shift), fracSpec.length);
  if (!/[1-9]/.test(digits)) showMinus = false;
  let [whole = "", frac = ""] = digits.split(".");
  whole = whole.replace(/^0+/, "").padStart(wholeSpec.split("0").length - 1, "0");
  if (grouping) whole = whole.replace(/(?<=\d)(?=(\d{3})+$)/g, ",");
  while (frac && fracSpec[frac.length - 1] === "#" && frac.endsWith("0")) frac = frac.slice(0, -1);
  const body = whole + (frac ? "." + frac : "");

  let text = "";
  let done = false;
  tokens.forEach(([kind, part], i) => {
    if (kind === "digit" || kind === "point") {
      if (!done) text += body;
      done = true;
    } else if (kind !== "comma" && !(kind === "lit" && i > first && i < last)) {
      text += part; // literals inside the digits, such as phone masks, aren't supported
    }
  });
  return { text: (showMinus ? "-" : "") + text.trimEnd(), color };
}

export function formatDate(value: Date, pattern: string): string {
  if (!pattern) return toText(value);
  const clean = splitSections(pattern)[0]!.replace(/\[[^\]]*\]/g, "");
  const parts = clean.match(/\\.|"[^"]*"|AM\/PM|am\/pm|A\/P|tt|y+|Y+|M+|m+|d+|D+|h+|H+|s+|S+|[^]/g) ?? [];
  const capitalMonth = parts.some((p) => p[0] === "M");
  const twelveHour = parts.some((p) => ["AM/PM", "am/pm", "A/P", "tt"].includes(p));
  const unit = (p: string): boolean => /^[ymdhs]/i.test(p) && !["am/pm"].includes(p);
  const isMinutes = (i: number): boolean => {
    if (parts[i]![0] !== "m") return false;
    if (capitalMonth) return true;
    const earlier = parts.slice(0, i).findLast(unit)?.[0] ?? "";
    const later = parts.slice(i + 1).find(unit)?.[0] ?? "";
    return /h/i.test(earlier) || /s/i.test(later);
  };
  const pad = (n: number, width: number): string => String(n).padStart(Math.min(width, 2), "0");
  const hours = value.getUTCHours();
  const named = (names: string[], i: number, n: number): string => (n === 3 ? names[i]!.slice(0, 3) : names[i]!);
  return parts.map((p, i) => {
    const c = p[0]!;
    const n = p.length;
    if (p === "AM/PM" || p === "tt") return hours < 12 ? "AM" : "PM";
    if (p === "am/pm") return hours < 12 ? "am" : "pm";
    if (p === "A/P") return hours < 12 ? "A" : "P";
    if (c === "\\") return p.slice(1);
    if (c === '"') return p.replaceAll('"', "");
    if (/y/i.test(c)) {
      const year = value.getUTCFullYear();
      return n <= 2 ? pad(year % 100, 2) : String(year).padStart(4, "0");
    }
    if (/m/i.test(c)) {
      if (isMinutes(i)) return pad(value.getUTCMinutes(), n);
      const month = value.getUTCMonth();
      if (n === 5) return MONTHS[month]![0]!;
      return n >= 3 ? named(MONTHS, month, n) : pad(month + 1, n);
    }
    if (/d/i.test(c)) return n <= 2 ? pad(value.getUTCDate(), n) : named(DAYS, value.getUTCDay(), n);
    if (/h/i.test(c)) return pad(twelveHour && c === "h" ? hours % 12 || 12 : hours, n);
    if (/s/i.test(c)) return pad(value.getUTCSeconds(), n);
    return c === "@" ? "" : p;
  }).join("").trim();
}

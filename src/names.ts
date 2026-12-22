/**
 * Find data by name alone, for templates that say what goes in a blank but not where in the data it is.
 *
 * Upper and lower case, spaces and punctuation don't matter, so 'First Name', 'first_name' and 'FirstName' are the same.
 * A name can be a path, such as 'Customer.Name'. A name that is found deeper in the data also counts, as long as only
 * one place has it.
 */
import { isJsonContainer, Row, type Item } from "./datasources.ts";
import { children, isElement } from "./dom.ts";
import { DocgenError } from "./errors.ts";

/** Where names are looked up: a value and what it is called. */
export interface Scope {
  name?: string;
  items: Item[];
}

interface Entry {
  path: string[];
  item: Item;
}

/** Stands for a list that is there but has nothing in it. */
const EMPTY = Symbol("empty list");
const cache = new WeakMap<object, Entry[]>();

const key = (text: string): string => text.toLowerCase().replace(/[^\p{L}\p{N}]/gu, "");
const pathOf = (name: string): string[] => name.replace(/\[\d*\]/g, "").split(/[./\\:]/).map(key).filter(Boolean);

/** Whether an item holds other values, instead of being one. */
export const isContainer = (item: Item): boolean =>
  item instanceof Row || isJsonContainer(item) || (isElement(item) && (children(item).length > 0));

/** Everything below an item, with its path. */
function entries(item: Item): Entry[] {
  if (typeof item !== "object" || item === null) return [];
  let found = cache.get(item);
  if (!found) {
    found = [];
    collect(item, [], found);
    cache.set(item, found);
  }
  return found;
}

function collect(item: Item, path: string[], out: Entry[]): void {
  const add = (name: string, value: Item): void => {
    const at = [...path, key(name)];
    const values = Array.isArray(value) ? (value.length ? value : [EMPTY]) : [value];
    for (const v of values) {
      out.push({ path: at, item: v });
      collect(v, at, out);
    }
  };
  if (isElement(item)) {
    for (const attr of Array.from(item.attributes)) if (!attr.name.startsWith("xmlns")) add(attr.localName ?? attr.name, attr.value);
    for (const c of children(item)) add(c.localName!, c);
  } else if (item instanceof Row) {
    for (const [name, value] of item.values) add(name, value);
  } else if (Array.isArray(item)) {
    for (const v of item) collect(v, path, out);
  } else if (isJsonContainer(item)) {
    for (const [name, value] of Object.entries(item)) add(name, value);
  }
}

function match(all: Entry[], path: string[], name: string): Item[] | null {
  const joined = path.join("");
  let hits = all.filter((e) => e.path.length === path.length && e.path.every((p, i) => p === path[i]));
  if (!hits.length) hits = all.filter((e) => e.path.join("") === joined);
  if (!hits.length) {
    hits = all.filter((e) => e.path.length > path.length && path.every((p, i) => p === e.path[e.path.length - path.length + i]));
    const depth = Math.min(...hits.map((e) => e.path.length));
    hits = hits.filter((e) => e.path.length === depth);
    const places = new Set(hits.map((e) => e.path.join(".")));
    if (places.size > 1) {
      throw new DocgenError(`'${name}' is in more than one place in the data (${[...places].join(", ")}); use a longer name, such as '${[...places][0]}'`);
    }
  }
  return hits.length ? hits.map((e) => e.item).filter((item) => item !== EMPTY) : null;
}

/** The values with this name in the first scope that has it, or null. Throws when the name is ambiguous. */
export function findByName(name: string, scopes: Scope[]): Item[] | null {
  if (/^(\.|this)$/i.test(name.trim())) return scopes[0]?.items ?? null;
  const path = pathOf(name);
  if (!path.length) return null;
  for (const scope of scopes) {
    const below = scope.items.length === 1 ? entries(scope.items[0]) : scope.items.flatMap(entries);
    const first = scope.items[0];
    const names = [scope.name, isElement(first) ? first.localName : null].flatMap((n) => (n ? [key(n)] : []));
    if (names.includes(path.join(""))) return scope.items;
    const found = (names.includes(path[0]!) ? match(below, path.slice(1), name) : null) ?? match(below, path, name);
    if (found) return found;
  }
  return null;
}

/** The records that a repeated section goes through. A list may be wrapped, as in <items><item/><item/></items>. */
export function records(items: Item[]): Item[] {
  const only = items.length === 1 ? items[0] : null;
  if (Array.isArray(only)) return only;
  if (!isElement(only)) return items;
  const inside = children(only);
  const isList = inside.length > 0 && inside.every((c) => c.localName === inside[0]!.localName) &&
    (inside.length > 1 || children(inside[0]!).length > 0);
  return isList ? inside : items;
}

/** What people write in data for a ticked box. */
export const isYes = (value: unknown): boolean => /^(1|true|yes|y|x|on|checked)$/i.test(String(value ?? "").trim());

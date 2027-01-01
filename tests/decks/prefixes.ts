/**
 * Writes the XML of a deck again with other prefixes and the same meaning. Office always gives a namespace the same prefix and declares
 * it on the first element. The standard allows any prefix, declared anywhere, and an inner element can give one of the outer ones another
 * meaning. The reader here shares nothing with the package, so both can't have the same mistake.
 */
import { readZip, writeZip } from "../zip.ts";

interface Attribute {
  readonly space: string;
  readonly name: string;
  readonly value: string;
}
interface Element {
  readonly space: string;
  readonly name: string;
  readonly attributes: ReadonlyArray<Attribute>;
  /** What each prefix means here. */
  readonly scope: ReadonlyMap<string, string>;
  readonly inside: Array<Element | string>;
}

const XML = "http://www.w3.org/XML/1998/namespace";
const TYPES = "http://www.w3.org/2001/XMLSchema-instance";
const FORMS = "http://schemas.openxmlformats.org/markup-compatibility/2006";
/** Attributes of `FORMS` whose value is a list of prefixes, or of names with one. */
const LISTS = new Set(
  "Ignorable ProcessContent MustUnderstand PreserveElements PreserveAttributes".split(
    " ",
  ),
);

const NAMED: Readonly<Record<string, string>> = {
  lt: "<",
  gt: ">",
  amp: "&",
  quot: '"',
  apos: "'",
};
const unescaped = (text: string) =>
  text.replace(
    /&(?:#x([\da-fA-F]+)|#(\d+)|(\w+));/g,
    (all, hex, digits, name) =>
      typeof hex === "string"
        ? String.fromCodePoint(Number.parseInt(hex, 16))
        : typeof digits === "string"
          ? String.fromCodePoint(Number(digits))
          : (NAMED[String(name)] ?? String(all)),
  );
const escaped = (text: string) =>
  text.replace(
    /[&<>"\t\n\r]/g,
    (letter) => `&#${String(letter.codePointAt(0))};`,
  );
/** A line end in the words of a document stays one, and `\r` would become `\n`. */
const escapedText = (text: string) =>
  text.replace(/[&<>\r]/g, (letter) => `&#${String(letter.codePointAt(0))};`);

const TAG =
  /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<\/[^>]*>|<([^\s/>]+)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g;
const VALUE = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

/** Reads XML that the package has taken already. */
export function parse(xml: string): Element {
  const top: Element = {
    space: "",
    name: "",
    attributes: [],
    scope: new Map([
      ["xml", XML],
      ["", ""],
    ]),
    inside: [],
  };
  const open = [top];
  const add = (text: string) => {
    const { inside } = open.at(-1) ?? top;
    const last = inside.at(-1);
    if (text === "") return;
    if (typeof last === "string") inside[inside.length - 1] = last + text;
    else inside.push(text);
  };
  let done = 0;
  for (const found of xml.matchAll(TAG)) {
    const [tag, data, name, values = "", end] = found;
    add(unescaped(xml.slice(done, found.index).replace(/\r\n?/g, "\n")));
    done = found.index + tag.length;
    if (data !== undefined) add(data);
    if (tag.startsWith("</")) open.pop();
    if (name === undefined) continue;
    const { scope: outer } = open.at(-1) ?? top;
    const pairs = [...values.matchAll(VALUE)].map(([, key = "", a, b]) => ({
      key,
      value: unescaped((a ?? b ?? "").replace(/\r\n|[\r\n\t]/g, " ")),
    }));
    const own = pairs.flatMap(({ key, value }): Array<[string, string]> =>
      key === "xmlns"
        ? [["", value]]
        : key.startsWith("xmlns:")
          ? [[key.slice(6), value]]
          : [],
    );
    const scope = own.length === 0 ? outer : new Map([...outer, ...own]);
    const split = (full: string, bare: string) => {
      const at = full.indexOf(":");
      if (at < 0) return { space: bare, name: full };
      const space = scope.get(full.slice(0, at));
      if (space === undefined) throw new Error(`${full} has no namespace`);
      return { space, name: full.slice(at + 1) };
    };
    const element: Element = {
      ...split(name, scope.get("") ?? ""),
      attributes: pairs
        .filter(({ key }) => key !== "xmlns" && !key.startsWith("xmlns:"))
        .map(({ key, value }) => ({ ...split(key, ""), value })),
      scope,
      inside: [],
    };
    (open.at(-1) ?? top).inside.push(element);
    if (end === "") open.push(element);
  }
  const root = top.inside.find((x) => typeof x !== "string");
  if (root === undefined || open.length !== 1)
    throw new Error("The XML doesn't end");
  return root;
}

/** Changes each prefix in the value of an attribute that holds some. */
const inValue = (
  element: Element,
  { space, name, value }: Attribute,
  change: (prefix: string) => string,
) => {
  const isList =
    (space === FORMS && LISTS.has(name)) ||
    (element.space === FORMS && space === "" && name === "Requires");
  if (!isList && !(space === TYPES && name === "type")) return value;
  return value
    .split(/\s+/)
    .filter(Boolean)
    .map((word) => {
      const [prefix = "", ...rest] = word.split(":");
      return [change(prefix), ...rest].join(":");
    })
    .join(" ");
};

/** The same text for all XML that means the same. */
export function meaning(element: Element): string {
  const attributes = element.attributes
    .map((attribute) => {
      const value = inValue(
        element,
        attribute,
        (prefix) => `{${element.scope.get(prefix) ?? prefix}}`,
      );
      return `{${attribute.space}}${attribute.name}=${JSON.stringify(value)}`;
    })
    .toSorted();
  const inside = element.inside.map((x) =>
    typeof x === "string" ? JSON.stringify(x) : meaning(x),
  );
  return `<{${element.space}}${[element.name, ...attributes].join(" ")}>${inside.join("")}</>`;
}

/** Names that are usual, that hide a usual one, that begin alike, and that hold every kind of letter. */
const PREFIXES =
  "a p r p14 mc a16 x xm A _ é zz a1 same_beginning same_beginnings same_be same_b prefix-with.dots".split(
    " ",
  );

/** Writes an element with prefixes that a die has chosen. `roll` gives a number below another one. */
function write(
  element: Element,
  outer: ReadonlyMap<string, string>,
  roll: (below: number) => number,
  out: Array<string>,
) {
  const own = new Map<string, string>();
  const used = new Set<string>();
  const meansNow = (prefix: string) => own.get(prefix) ?? outer.get(prefix);
  const free = () => {
    for (;;) {
      const prefix = PREFIXES[roll(PREFIXES.length)] ?? "a";
      if (!own.has(prefix) && !used.has(prefix)) return prefix;
    }
  };
  /** A prefix that means `space` here: often one that is there, and else a new one. */
  const prefixOf = (space: string, mayBeBare: boolean) => {
    if (space === XML) return "xml";
    const there = [...new Set([...outer.keys(), ...own.keys()])].filter(
      (prefix) => meansNow(prefix) === space && (mayBeBare || prefix !== ""),
    );
    let prefix = roll(4) > 0 ? there[roll(there.length || 1)] : undefined;
    if (prefix === undefined) {
      const isBare =
        mayBeBare && !own.has("") && !used.has("") && roll(5) === 0;
      prefix = isBare ? "" : free();
      own.set(prefix, space);
    }
    used.add(prefix);
    return prefix;
  };
  if (element.space === "") {
    if (meansNow("") !== "") own.set("", "");
    used.add("");
  }
  const prefix = element.space === "" ? "" : prefixOf(element.space, true);
  const tag = prefix === "" ? element.name : `${prefix}:${element.name}`;
  const values = element.attributes.map((attribute) => {
    const value = inValue(element, attribute, (old) => {
      const space = element.scope.get(old);
      return space === undefined ? old : prefixOf(space, false);
    });
    const name =
      attribute.space === ""
        ? attribute.name
        : `${prefixOf(attribute.space, false)}:${attribute.name}`;
    return `${name}="${escaped(value)}"`;
  });
  if (roll(6) === 0) own.set(free(), `urn:nothing:${String(roll(9))}`);
  for (const [name, space] of own)
    values.splice(
      roll(values.length + 1),
      0,
      `xmlns${name === "" ? "" : `:${name}`}="${escaped(space)}"`,
    );
  out.push(
    `<${tag}`,
    ...values.map((value) => `${roll(9) === 0 ? "\n  " : " "}${value}`),
  );
  if (element.inside.length === 0) {
    out.push(roll(5) === 0 ? `></${tag}>` : "/>");
    return;
  }
  out.push(">");
  const scope = own.size === 0 ? outer : new Map([...outer, ...own]);
  for (const x of element.inside)
    if (typeof x === "string") out.push(escapedText(x));
    else write(x, scope, roll, out);
  out.push(`</${tag}>`);
}

/** The XML of a part, whichever of the three encodings it has, or nothing for a part that holds something else. */
export const xmlOf = (name: string, bytes: Buffer) => {
  if (!/\.(xml|rels)$/i.test(name)) return undefined;
  const isWide = bytes[0] === 0xff || bytes[0] === 0xfe;
  const encoding = !isWide
    ? "utf-8"
    : bytes[0] === 0xff
      ? "utf-16le"
      : "utf-16be";
  const text = new TextDecoder(encoding).decode(bytes);
  // One deck has parts for custom data that only their names call XML.
  return text.trimStart().startsWith("<") ? text : undefined;
};

/** The same deck with other prefixes in all of its XML, up to `MOST` for one part. */
export function respelled(deck: Buffer, roll: (below: number) => number) {
  return writeZip(
    readZip(deck).map((entry) => {
      const bytes = entry.bytes();
      const xml = bytes.length > MOST ? undefined : xmlOf(entry.name, bytes);
      if (xml === undefined) return { name: entry.name, data: bytes };
      const out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'];
      const scope = new Map([
        ["xml", XML],
        ["", ""],
      ]);
      write(parse(xml), scope, roll, out);
      return { name: entry.name, data: out.join("") };
    }),
  );
}
/** What is larger takes too long here, and has nothing that smaller ones don't. */
const MOST = 2_000_000;

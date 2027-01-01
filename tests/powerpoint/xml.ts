/**
 * Reads XML that nobody has looked at yet, and throws at everything that a reader could take in two ways: two roots, two attributes with one
 * name, a part whose encoding isn't clear. `parse` in `tests/decks/prefixes.ts` is for XML that the package has taken already.
 */

export interface Element {
  readonly space: string;
  readonly name: string;
  /** By its name, or by `{namespace}name` when it has a prefix. */
  readonly attributes: ReadonlyMap<string, string>;
  readonly inside: Array<Element | string>;
  /** The namespaces that `mc:Ignorable` names here or further out. */
  readonly ignorable: ReadonlySet<string>;
}

const XML = "http://www.w3.org/XML/1998/namespace";
const XMLNS = "http://www.w3.org/2000/xmlns/";
export const FORMS =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";

/** The namespaces of the standard, in both forms. */
const OURS =
  /^http:\/\/(?:schemas\.openxmlformats\.org|purl\.oclc\.org\/ooxml)\//;

const NAME = String.raw`[\p{L}_][\p{L}\p{N}\p{M}_.\-·]*`;
const FULL = String.raw`(?:${NAME}:)?${NAME}`;
const SPACE = String.raw`[ \t\r\n]`;
const VALUE = String.raw`"[^"<]*"|'[^'<]*'`;
/** One piece of a document: a comment, an instruction, CDATA, an end, a start with its attributes, or text. */
const PIECE = new RegExp(
  String.raw`<!--(?<comment>(?:(?!--)[^])*)-->|<\?(?<instruction>${NAME})(?:${SPACE}(?:(?!\?>)[^])*)?\?>|<!\[CDATA\[(?<data>(?:(?!\]\]>)[^])*)\]\]>|</(?<end>${FULL})${SPACE}*>|<(?<start>${FULL})(?<values>(?:${SPACE}+${FULL}${SPACE}*=${SPACE}*(?:${VALUE}))*)${SPACE}*(?<empty>/?)>|(?<text>[^<]+)`,
  "uy",
);
const ATTRIBUTE = new RegExp(
  String.raw`(${FULL})${SPACE}*=${SPACE}*(${VALUE})`,
  "gu",
);
const DECLARATION = new RegExp(
  String.raw`^<\?xml${SPACE}+version${SPACE}*=${SPACE}*(?:"1\.0"|'1\.0')(?:${SPACE}+encoding${SPACE}*=${SPACE}*(?:"([\w.-]+)"|'([\w.-]+)'))?(?:${SPACE}+standalone${SPACE}*=${SPACE}*(?:"(?:yes|no)"|'(?:yes|no)'))?${SPACE}*\?>`,
);
/** Anything but the letters that XML allows. */
const FORBIDDEN =
  /[^\t\n\r\u{20}-\u{D7FF}\u{E000}-\u{FFFD}\u{10000}-\u{10FFFF}]/u;
const ONLY_SPACE = /^[ \t\r\n]*$/;

const NAMED = new Map([
  ["lt", "<"],
  ["gt", ">"],
  ["amp", "&"],
  ["quot", '"'],
  ["apos", "'"],
]);

const unescaped = (text: string) =>
  text.replace(/&([^;&]*)(;?)/g, (all, name: string, end: string) => {
    const number = /^#(?:x([\da-fA-F]{1,6})|(\d{1,7}))$/.exec(name);
    const code =
      number === null
        ? undefined
        : Number.parseInt(
            number[1] ?? number[2] ?? "",
            number[1] === undefined ? 10 : 16,
          );
    const letter =
      code === undefined
        ? NAMED.get(name)
        : code <= 0x10ffff
          ? String.fromCodePoint(code)
          : undefined;
    if (end === "" || letter === undefined || FORBIDDEN.test(letter))
      throw new Error(`${all} isn't a letter of XML`);
    return letter;
  });

/** The text of a part. Only UTF-8 and UTF-16 with its mark are clear. */
export function decoded(bytes: Uint8Array): string {
  const wide =
    bytes[0] === 0xff && bytes[1] === 0xfe
      ? "utf-16le"
      : bytes[0] === 0xfe && bytes[1] === 0xff
        ? "utf-16be"
        : undefined;
  const text = new TextDecoder(wide ?? "utf-8", { fatal: true }).decode(bytes);
  const found = DECLARATION.exec(text);
  const named = (found?.[1] ?? found?.[2])?.toLowerCase();
  if (
    named !== undefined &&
    !(wide === undefined ? ["utf-8"] : ["utf-16", wide]).includes(named)
  )
    throw new Error(`The part says ${named}, and that isn't its encoding`);
  return text;
}

interface Open {
  readonly full: string;
  readonly scope: ReadonlyMap<string, string>;
  readonly element: Element;
}

/** The root of a document that is well-formed, with its namespaces. */
export function parseStrict(bytes: Uint8Array): Element {
  const text = decoded(bytes);
  const wrong = FORBIDDEN.exec(text);
  if (wrong !== null)
    throw new Error(`The XML has a forbidden letter at ${String(wrong.index)}`);
  const top: Open = {
    full: "",
    scope: new Map([["xml", XML]]),
    element: {
      space: "",
      name: "",
      attributes: new Map(),
      inside: [],
      ignorable: new Set(),
    },
  };
  const open = [top];
  let at = DECLARATION.exec(text)?.[0].length ?? 0;
  while (at < text.length) {
    PIECE.lastIndex = at;
    const groups = PIECE.exec(text)?.groups;
    if (groups === undefined)
      throw new Error(`The XML isn't well-formed at ${String(at)}`);
    at = PIECE.lastIndex;
    const outer = open.at(-1) ?? top;
    const {
      instruction,
      data,
      end,
      start,
      values,
      empty,
      text: words,
    } = groups;
    if (instruction?.toLowerCase() === "xml")
      throw new Error("The XML has a second declaration");
    if (data !== undefined || words !== undefined) {
      if (words?.includes("]]>") === true)
        throw new Error("The XML has the end of a CDATA without its start");
      if (outer === top) {
        if (data !== undefined || !ONLY_SPACE.test(words ?? ""))
          throw new Error("The XML has text outside of its root");
        continue;
      }
      const lines = (data ?? words ?? "").replace(/\r\n?/g, "\n");
      outer.element.inside.push(data === undefined ? unescaped(lines) : lines);
    } else if (end !== undefined) {
      if (open.length === 1 || outer.full !== end)
        throw new Error(`</${end}> ends nothing`);
      open.pop();
    } else if (start !== undefined) {
      if (outer === top && top.element.inside.length > 0)
        throw new Error("The XML has two roots");
      const next = started(start, values ?? "", outer);
      outer.element.inside.push(next.element);
      if (empty === "") open.push(next);
    }
  }
  const [root] = top.element.inside;
  if (open.length > 1)
    throw new Error(`<${open.at(-1)?.full ?? ""}> has no end`);
  if (root === undefined || typeof root === "string")
    throw new Error("The XML has no root");
  return root;
}

function started(full: string, values: string, outer: Open): Open {
  const pairs = [...values.matchAll(ATTRIBUTE)].map(
    ([, key = "", quoted = ""]) =>
      [
        key,
        unescaped(quoted.slice(1, -1).replace(/\r\n|[\r\n\t]/g, " ")),
      ] as const,
  );
  const scope = new Map(outer.scope);
  const declared = new Set<string>();
  for (const [key, value] of pairs) {
    if (key !== "xmlns" && !key.startsWith("xmlns:")) continue;
    const prefix = key.slice(6);
    if (
      declared.has(key) ||
      (prefix !== "" && value === "") ||
      prefix === "xmlns" ||
      (prefix === "xml") !== (value === XML) ||
      value === XMLNS
    )
      throw new Error(`${key} isn't a namespace, or is there twice`);
    declared.add(key);
    scope.set(prefix, value);
  }
  const split = (name: string, bare: string) => {
    const colon = name.indexOf(":");
    if (colon < 0) return { space: bare, name };
    const space = scope.get(name.slice(0, colon));
    if (space === undefined) throw new Error(`${name} has no namespace`);
    return { space, name: name.slice(colon + 1) };
  };
  const attributes = new Map<string, string>();
  for (const [key, value] of pairs) {
    if (declared.has(key)) continue;
    const { space, name } = split(key, "");
    const whole = space === "" ? name : `{${space}}${name}`;
    if (attributes.has(whole))
      throw new Error(`<${full}> has the attribute ${key} twice`);
    attributes.set(whole, value);
  }
  for (const key of attributes.keys())
    if (
      key.startsWith(`{${FORMS}}`) &&
      key !== `{${FORMS}}Ignorable` &&
      key !== `{${FORMS}}PreserveAttributes`
    )
      throw new Error(`<${full}> has ${key}, which this reader doesn't know`);
  const listOf = (name: string) =>
    (attributes.get(`{${FORMS}}${name}`) ?? "")
      .split(/\s+/)
      .filter((word) => word !== "");
  const ignored = listOf("Ignorable").map(
    (prefix) => split(`${prefix}:x`, "").space,
  );
  // This only tells a program that saves the file to keep attributes that it ignored.
  for (const word of listOf("PreserveAttributes")) {
    const { space } = split(word, "");
    if (!ignored.includes(space) && !outer.element.ignorable.has(space))
      throw new Error(`<${full}> wants to keep ${word}, and doesn't ignore it`);
  }
  // Office ignores only what it doesn't know, so a reader that ignored one of these would see less than Office does.
  const known = ignored.find((space) => OURS.test(space));
  if (known !== undefined)
    throw new Error(`<${full}> wants ${known} to be ignored`);
  return {
    full,
    scope,
    element: {
      ...split(full, scope.get("") ?? ""),
      attributes,
      inside: [],
      ignorable:
        ignored.length === 0
          ? outer.element.ignorable
          : new Set([...outer.element.ignorable, ...ignored]),
    },
  };
}

/** The elements inside of another one, without those in a namespace that may be ignored. */
export const elements = (element: Element): ReadonlyArray<Element> =>
  element.inside.filter(
    (x): x is Element => typeof x !== "string" && !x.ignorable.has(x.space),
  );

/**
 * The entries of a list in which nothing may be ignored, such as the one of the types. An entry has only these attributes, and nothing inside.
 */
export function listed(
  element: Element,
  entries: Readonly<Record<string, ReadonlyArray<string>>>,
): ReadonlyArray<Element> {
  only(element, ...Object.keys(entries));
  const all = element.inside.filter((x) => typeof x !== "string");
  if (all.length !== elements(element).length)
    throw new Error(`<${element.name}> has an element that may be ignored`);
  for (const x of all) {
    if (x.inside.some((y) => typeof y !== "string" || !ONLY_SPACE.test(y)))
      throw new Error(`<${x.name}> has something inside`);
    for (const key of x.attributes.keys())
      if (entries[x.name]?.includes(key) !== true)
        throw new Error(`<${x.name}> has the unknown attribute ${key}`);
  }
  return all;
}

/** Every element below another one, in the order of the document. */
export function* below(element: Element): Generator<Element> {
  for (const x of element.inside)
    if (typeof x !== "string") {
      yield x;
      yield* below(x);
    }
}

/** The elements with a name. Something that stands there in two forms could hold another one, and that is a fault. */
export function named(element: Element, name: string): ReadonlyArray<Element> {
  const all = elements(element);
  for (const x of all)
    if (
      (x.name === name && x.space !== element.space) ||
      (x.space === FORMS && [...below(x)].some((inner) => inner.name === name))
    )
      throw new Error(`<${element.name}> has a <${name}> in another form`);
  return all.filter((x) => x.name === name);
}

export function one(element: Element, name: string): Element {
  const [first, ...more] = named(element, name);
  if (first === undefined || more.length > 0)
    throw new Error(
      `<${element.name}> has ${String(first === undefined ? 0 : more.length + 1)} <${name}> in place of one`,
    );
  return first;
}

/** Throws when an element holds anything but these, and text only when it holds no elements. */
export function only(element: Element, ...names: ReadonlyArray<string>) {
  for (const x of elements(element))
    if (x.space !== element.space || !names.includes(x.name))
      throw new Error(
        `<${element.name}> has a <${x.name}> that this reader doesn't know`,
      );
  if (
    names.length > 0 &&
    element.inside.some((x) => typeof x === "string" && !ONLY_SPACE.test(x))
  )
    throw new Error(`<${element.name}> has text between its elements`);
  return element;
}

/** The text of an element that holds nothing else. */
export const textOf = (element: Element) =>
  only(element)
    .inside.filter((x) => typeof x === "string")
    .join("");

export function attribute(element: Element, name: string): string {
  const value = element.attributes.get(name);
  if (value === undefined)
    throw new Error(`<${element.name}> has no attribute ${name}`);
  return value;
}

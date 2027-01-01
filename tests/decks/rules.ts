/**
 * What has to hold for a deck after a change, and what no validator asks. It reads the files with `tests/zip.ts`, never
 * with Blood. A fault that the deck had before doesn't count.
 */
import * as path from "node:path";
import { plainName, readZip } from "../zip.ts";
import type { Entry } from "../zip.ts";

interface Relation {
  readonly id: string;
  /** The last step of its kind, such as `slide`. */
  readonly kind: string;
  /** The name of a part, or nothing for an address outside of the file. */
  readonly to: string;
}

const PRESENTATION = [
  "http://schemas.openxmlformats.org/presentationml/2006/main",
  "http://purl.oclc.org/ooxml/presentationml/main",
];
const RELATIONS = [
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  "http://purl.oclc.org/ooxml/officeDocument/relationships",
];
const SECTIONS = ["http://schemas.microsoft.com/office/powerpoint/2010/main"];

const unescaped = (value: string) =>
  value
    .replace(/&#(\d+);/g, (_, n: string) => String.fromCodePoint(Number(n)))
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&amp;", "&");

const attribute = (tag: string, name: string) => {
  const found = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(
    tag,
  );
  return found === null ? "" : unescaped(found[1] ?? found[2] ?? "");
};

/** The prefixes, each with its colon, that a part gives to one of some namespaces. */
const prefixes = (xml: string, spaces: ReadonlyArray<string>) => [
  ...new Set(
    [...xml.matchAll(/\sxmlns(?::([\w.-]+))?\s*=\s*["']([^"']*)["']/g)]
      .filter(([, , space]) => spaces.includes(space ?? ""))
      .map(([, prefix]) => (prefix === undefined ? "" : `${prefix}:`)),
  ),
];

class Deck {
  readonly parts: ReadonlyMap<string, Entry>;
  readonly main: string;
  constructor(file: Buffer) {
    this.parts = new Map(
      readZip(file)
        .filter(({ name }) => !name.endsWith("/"))
        .map((entry) => [plainName(entry.name), entry]),
    );
    this.main =
      this.relations("").find(({ kind }) => kind === "officeDocument")?.to ??
      "";
  }
  text(name: string) {
    const bytes = this.parts.get(name)?.bytes() ?? Buffer.alloc(0);
    if (bytes[0] === 0xff && bytes[1] === 0xfe)
      return new TextDecoder("utf-16le").decode(bytes);
    if (bytes[0] === 0xfe && bytes[1] === 0xff)
      return new TextDecoder("utf-16be").decode(bytes);
    return new TextDecoder().decode(bytes);
  }
  relations(source: string): ReadonlyArray<Relation> {
    const folder = path.posix.dirname(source);
    const list = this.text(
      plainName(
        path.posix.join(folder, "_rels", `${path.posix.basename(source)}.rels`),
      ),
    );
    return [...list.matchAll(/<(?:[\w.-]+:)?Relationship\s[^>]*>/g)].map(
      ([tag]) => {
        const target = attribute(tag, "Target").trim().split("#")[0] ?? "";
        const is_outside = attribute(tag, "TargetMode") === "External";
        const way = target.startsWith("/")
          ? target
          : path.posix.join("/", folder, target.replaceAll("\\", "/"));
        return {
          id: attribute(tag, "Id"),
          kind: attribute(tag, "Type").split("/").at(-1) ?? "",
          to:
            is_outside || target === ""
              ? ""
              : plainName(decodeURIComponent(way)),
        };
      },
    );
  }
  /** The parts that one can get to from the start of the file. */
  reached() {
    const seen = new Set<string>();
    const open = [""];
    for (let at = open.pop(); at !== undefined; at = open.pop())
      for (const { to } of this.relations(at))
        if (to !== "" && !seen.has(to) && this.parts.has(to)) {
          seen.add(to);
          open.push(to);
        }
    return seen;
  }
  slides() {
    const xml = this.text(this.main);
    const relations = this.relations(this.main);
    const [ids, list] = [prefixes(xml, RELATIONS), prefixes(xml, PRESENTATION)];
    return list.flatMap((p) =>
      [...xml.matchAll(new RegExp(`<${p}sldId\\s[^>]*>`, "g"))].map(
        ([tag]) => ({
          number: attribute(tag, "id"),
          part:
            relations.find(({ id }) =>
              ids.some((r) => attribute(tag, `${r}id`) === id),
            )?.to ?? "",
        }),
      ),
    );
  }
  /** The numbers of the slides that the sections name. */
  members() {
    const xml = this.text(this.main);
    return prefixes(xml, SECTIONS).flatMap((p) =>
      [...xml.matchAll(new RegExp(`<${p}sldId\\s[^>]*>`, "g"))].map(([tag]) =>
        attribute(tag, "id"),
      ),
    );
  }
  /** The numbers of the masters and of their layouts, and `""` for one that has none. */
  pages() {
    const masters = this.relations(this.main)
      .filter(({ kind }) => kind === "slideMaster")
      .map(({ to }) => to);
    return [this.main, ...new Set(masters)].flatMap((name) => {
      const xml = this.text(name);
      return prefixes(xml, PRESENTATION).flatMap((p) =>
        [
          ...xml.matchAll(
            new RegExp(`<${p}sld(?:Master|Layout)Id\\s[^>]*>`, "g"),
          ),
        ].map(([tag]) => attribute(tag, "id")),
      );
    });
  }
}

const twice = (all: ReadonlyArray<string>) =>
  all.filter((x, i) => all.indexOf(x) !== i);

/** One sentence for each fault of a deck, and whether it had it before is up to the caller. */
function faults(deck: Deck, parts: ReadonlySet<string>): ReadonlyArray<string> {
  const out: Array<string> = [];
  const reached = deck.reached();
  for (const name of deck.parts.keys())
    if (
      !reached.has(name) &&
      !name.endsWith(".rels") &&
      name !== "[content_types].xml"
    )
      out.push(`nothing leads to ${name}`);
  for (const name of deck.parts.keys()) {
    const [, folder, source] = /^(.*?)_rels\/([^/]*)\.rels$/.exec(name) ?? [];
    if (folder === undefined || source === undefined) continue;
    if (source !== "" && !deck.parts.has(folder + source))
      out.push(`${name} belongs to no part`);
    for (const { id, to } of deck.relations(folder + source))
      if (to !== "" && !deck.parts.has(to))
        out.push(`${name} ${id} leads to ${to}, which isn't there`);
  }
  const slides = deck.slides();
  for (const x of twice(slides.map(({ number }) => number)))
    out.push(`two slides have the number ${x}`);
  for (const x of twice(slides.map(({ part }) => part)))
    out.push(`${x} is a slide twice`);
  const listed = new Set(slides.map(({ part }) => part));
  for (const name of ["", ...reached])
    for (const { kind, to } of deck.relations(name))
      if (kind === "slide" && deck.parts.has(to) && !listed.has(to))
        out.push(`${name} leads to ${to}, which the deck doesn't list`);
  const numbers = new Set(slides.map(({ number }) => number));
  const members = deck.members();
  for (const x of members)
    if (!numbers.has(x)) out.push(`a section names slide ${x}, which is gone`);
  for (const x of twice(members)) out.push(`slide ${x} is in two sections`);
  if (members.length > 0)
    for (const x of numbers)
      if (!members.includes(x)) out.push(`slide ${x} is in no section`);
  for (const x of twice(deck.pages().filter(Boolean)))
    out.push(`two masters or layouts have the number ${x}`);
  const own = slides.flatMap(({ part }) => deck.relations(part));
  for (const kind of ["notesSlide", "chart"])
    for (const x of twice(own.filter((r) => r.kind === kind).map((r) => r.to)))
      out.push(`two slides share ${x}`);
  const types = deck.text("[content_types].xml");
  const named = [...types.matchAll(/<(?:[\w.-]+:)?Override\s[^>]*>/g)].map(
    ([tag]) => plainName(decodeURIComponent(attribute(tag, "PartName"))),
  );
  for (const x of twice(named)) out.push(`${x} has two types`);
  for (const x of named)
    if (!deck.parts.has(x)) out.push(`${x} has a type and isn't there`);
  // Reading each part would take too long, and the others are the same as before.
  for (const name of parts) {
    if (!/\.(xml|vml)$/.test(name) || !deck.parts.has(name)) continue;
    const xml = deck.text(name);
    const known = new Set(deck.relations(name).map(({ id }) => id));
    for (const r of prefixes(xml, RELATIONS))
      if (r !== "")
        for (const [, value] of xml.matchAll(
          new RegExp(`\\s${r}[\\w]+\\s*=\\s*["']([^"']+)["']`, "g"),
        ))
          if (!known.has(unescaped(value ?? "")))
            out.push(`${name} uses ${value ?? ""}, which no relation has`);
  }
  return out;
}

/**
 * PowerPoint gives a master or a layout without a number the next free one when it opens the deck. It calls the deck damaged when a new one
 * has that number, and no other judge notices.
 */
function taken(a: Deck, b: Deck): ReadonlyArray<string> {
  const old = a.pages();
  const numbers = old.filter(Boolean).map(Number);
  const highest = numbers.reduce((x, y) => Math.max(x, y), 2147483647);
  const last = highest + old.length - numbers.length;
  const known = new Set(numbers);
  return b
    .pages()
    .filter((x) => x !== "" && !known.has(Number(x)))
    .filter((x) => Number(x) > highest && Number(x) <= last)
    .map((x) => `PowerPoint gives the number ${x} to another layout`);
}

export interface Verdict {
  /** The parts of the old file that are different. */
  readonly changed: ReadonlyArray<string>;
  readonly gone: ReadonlyArray<string>;
  readonly added: ReadonlyArray<string>;
  readonly faults: ReadonlyArray<string>;
}

/**
 * Compares a deck with what came out of a change. `said` are the parts that the package calls changed. When slides came from another deck,
 * that is `from`, and what was wrong there doesn't count either. Its parts can have other numbers in their names now.
 */
export function judge(
  before: Buffer,
  after: Buffer,
  said: ReadonlyArray<string>,
  from?: Buffer,
): Verdict {
  const [a, b] = [new Deck(before), new Deck(after)];
  const changed = [...a.parts]
    .filter(([name, old]) => {
      const now = b.parts.get(name);
      return (
        now !== undefined &&
        !(old.record.equals(now.record) && old.entry.equals(now.entry))
      );
    })
    .map(([name]) => name);
  const gone = [...a.parts.keys()].filter((name) => !b.parts.has(name));
  const added = [...b.parts.keys()].filter((name) => !a.parts.has(name));
  const told = new Set(said.map(plainName));
  const really = new Set([...changed, ...gone, ...added]);
  // A new list of relations can change what the unchanged XML beside it means.
  const looked = new Set(
    [...really].map((name) => name.replace(/_rels\/([^/]*)\.rels$/, "$1")),
  );
  const old = faults(a, looked);
  // A copy of a slide whose drawing was missing before lacks it too.
  const missing = (fault: string) =>
    / leads to (.*), which isn't there$/.exec(fault)?.[1] ?? fault;
  const known = new Set([...old, ...old.map(missing)]);
  const alike = (fault: string) => missing(fault).replace(/\d+/g, "#");
  const other = from === undefined ? undefined : new Deck(from);
  const there = new Set(
    other === undefined
      ? []
      : faults(other, new Set(other.parts.keys())).map(alike),
  );
  return {
    changed,
    gone,
    added,
    faults: [
      ...[...really]
        .filter((name) => !told.has(name))
        .map((name) => `${name} changed, and nobody said so`),
      ...[...told]
        .filter((name) => !really.has(name))
        .map((name) => `${name} is said to be changed, and isn't`),
      ...faults(b, looked).filter(
        (fault) =>
          !known.has(fault) &&
          !known.has(missing(fault)) &&
          !there.has(alike(fault)),
      ),
      ...taken(a, b),
    ],
  };
}

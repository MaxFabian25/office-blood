/**
 * What the file of a deck itself says about its charts: the numbers that each one keeps, and the cells of the workbook behind it. It reads
 * with the second readers of the tests, never with Blood.
 *
 * A value is a text with its kind in front, as `open.ps1` writes it: `n:1.5`, `t:word`, `b:True`, `e:#N/A`, or `-` for nothing.
 */
import * as path from "node:path";
import { parse } from "../decks/prefixes.ts";
import { plainName, readZip } from "../zip.ts";

type Element = ReturnType<typeof parse>;

const CHART = [
  "http://schemas.openxmlformats.org/drawingml/2006/chart",
  "http://purl.oclc.org/ooxml/drawingml/chart",
];
const SLIDES = [
  "http://schemas.openxmlformats.org/presentationml/2006/main",
  "http://purl.oclc.org/ooxml/presentationml/main",
];
const SHEETS = [
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  "http://purl.oclc.org/ooxml/spreadsheetml/main",
  // From a trial version of Office 2007. The three workbooks of deck 01 are in it.
  "http://schemas.openxmlformats.org/spreadsheetml/2006/5/main",
];
const RELATIONS = [
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  "http://purl.oclc.org/ooxml/officeDocument/relationships",
];
const FORMS = "http://schemas.openxmlformats.org/markup-compatibility/2006";

const children = (element: Element) =>
  element.inside.filter((one) => typeof one !== "string");
const child = (
  element: Element | undefined,
  spaces: ReadonlyArray<string>,
  ...names: ReadonlyArray<string>
) =>
  element === undefined
    ? undefined
    : children(element).find(
        (one) => spaces.includes(one.space) && names.includes(one.name),
      );
const text = (element: Element | undefined): string =>
  element === undefined
    ? ""
    : element.inside
        .map((one) => (typeof one === "string" ? one : text(one)))
        .join("");
/** All elements below one, in their order. What Office reads only when it doesn't know the newer form is left out. */
const below = (element: Element): ReadonlyArray<Element> =>
  children(element).flatMap((one) =>
    one.space === FORMS && one.name === "Fallback" ? [] : [one, ...below(one)],
  );
const attribute = (
  element: Element | undefined,
  name: string,
  spaces: ReadonlyArray<string> = [""],
) =>
  element?.attributes.find(
    (one) => one.name === name && spaces.includes(one.space),
  )?.value;

interface Relation {
  readonly kind: string;
  readonly target: string;
  readonly outside: boolean;
}

/** A map that never lets a later row take the place of an earlier one. */
function once<V>(
  rows: Iterable<readonly [string, V]>,
  what: string,
): ReadonlyMap<string, V> {
  const all = new Map<string, V>();
  for (const [key, value] of rows) {
    if (all.has(key)) throw new Error(`${what} "${key}" is there twice`);
    all.set(key, value);
  }
  return all;
}

/** An Office file as its parts, whose names are compared as Office does. */
function open(bytes: Buffer) {
  const parts = once(
    readZip(bytes).map((entry) => [plainName(entry.name), entry] as const),
    "the part",
  );
  const read = (name: string) => {
    const entry = parts.get(plainName(name));
    if (entry === undefined) throw new Error(`the file has no ${name}`);
    return entry.bytes();
  };
  const words = (name: string) => {
    const data = read(name);
    const kind =
      data[0] === 0xff && data[1] === 0xfe
        ? "utf-16le"
        : data[0] === 0xfe && data[1] === 0xff
          ? "utf-16be"
          : "utf-8";
    return new TextDecoder(kind).decode(data);
  };
  const xml = (name: string) => parse(words(name));
  const relations = (of: string): ReadonlyMap<string, Relation> => {
    const { dir, base } = path.posix.parse(of);
    const name = path.posix.join(dir, "_rels", `${base}.rels`);
    if (!parts.has(plainName(name))) return new Map();
    return once(
      children(xml(name)).map((one) => {
        const outside = attribute(one, "TargetMode") === "External";
        const target = attribute(one, "Target") ?? "";
        return [
          attribute(one, "Id") ?? "",
          {
            kind: path.posix.basename(attribute(one, "Type") ?? ""),
            target: outside
              ? target
              : path.posix.resolve("/", dir, decodeURI(target)).slice(1),
            outside,
          },
        ] as const;
      }),
      `${name}: the relation`,
    );
  };
  const main = [...relations("").values()].find(
    ({ kind }) => kind === "officeDocument",
  );
  if (main === undefined) throw new Error("the file names no main part");
  /** Whether any part names macros, whatever the part with them is called. */
  const macros = [...parts.keys()].some(
    (name) =>
      /(?:^|\/)vbaproject[^/]*$/.test(name) ||
      (/(?:\.rels|^\[content_types\]\.xml)$/.test(name) &&
        /vbaProject|macroEnabled/i.test(words(name))),
  );
  return { parts, read, xml, relations, macros, main: main.target };
}

/** The relation that an element names, when it is of a kind that belongs there. */
function linked(
  all: ReadonlyMap<string, Relation>,
  element: Element | undefined,
  ...kinds: ReadonlyArray<string>
): Relation | undefined {
  const found = all.get(attribute(element, "id", RELATIONS) ?? "");
  if (found !== undefined && !kinds.includes(found.kind))
    throw new Error(
      `a relation of the kind "${found.kind}" stands where "${kinds[0] ?? ""}" belongs`,
    );
  return found;
}

/** `$B$2:$C$3` as numbers of rows and columns from 1. */
function corners(area: string) {
  const found = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/.exec(
    area,
  );
  if (found === null) return undefined;
  const column = (letters: string) =>
    Array.from(letters).reduce(
      (sum, letter) => sum * 26 + (letter.codePointAt(0) ?? 0) - 64,
      0,
    );
  const [, left = "", top = "", right = left, bottom = top] = found;
  return {
    left: column(left),
    top: Number(top),
    right: column(right),
    bottom: Number(bottom),
  };
}

/** The cells of a workbook, each by its sheet, row and column. */
function cellsOf(bytes: Buffer) {
  const book = open(bytes);
  const links = book.relations(book.main);
  const [shared, ...more] = [...links.values()].filter(
    ({ kind }) => kind === "sharedStrings",
  );
  if (more.length > 0) throw new Error("the workbook has two lists of texts");
  const words = (of: Element) =>
    below(of)
      .filter((one) => one.name === "t" && SHEETS.includes(one.space))
      .map(text)
      .join("");
  const texts =
    shared === undefined ? [] : children(book.xml(shared.target)).map(words);
  const sheets = once(
    children(child(book.xml(book.main), SHEETS, "sheets") ?? NOTHING).map(
      (one) => [attribute(one, "name") ?? "", one] as const,
    ),
    "the sheet",
  );
  const valueOf = (cell: Element) => {
    const value = child(cell, SHEETS, "v");
    const raw = text(value);
    const kind = attribute(cell, "t") ?? "n";
    if (kind === "inlineStr") return `t:${words(cell)}`;
    if (value === undefined) return "-";
    if (kind === "e") return `e:${raw}`;
    if (kind === "str" || kind === "d") return `t:${raw}`;
    const shown =
      kind === "n" && isNumber(raw)
        ? `n:${raw.trim()}`
        : kind === "b" && /^[01]$/.test(raw.trim())
          ? `b:${raw.trim() === "1" ? "True" : "False"}`
          : kind === "s" && /^\d+$/.test(raw.trim())
            ? texts[Number(raw)]
            : undefined;
    if (shown === undefined)
      throw new Error(
        `the cell ${attribute(cell, "r") ?? ""} says "${raw}", which is no value of the kind "${kind}"`,
      );
    return kind === "s" ? `t:${shown}` : shown;
  };
  const read = new Map<string, ReadonlyMap<string, string>>();
  const sheet = (name: string) => {
    const known = read.get(name);
    if (known !== undefined) return known;
    const part = linked(links, sheets.get(name), "worksheet")?.target;
    if (part === undefined)
      throw new Error(`the workbook has no sheet "${name}"`);
    const values = once(
      below(book.xml(part))
        .filter((one) => one.name === "c" && SHEETS.includes(one.space))
        .map((cell) => {
          const at = corners(attribute(cell, "r") ?? "");
          if (at === undefined)
            throw new Error("a cell of the workbook has no place");
          return [
            `${String(at.top)}:${String(at.left)}`,
            valueOf(cell),
          ] as const;
        }),
      "the cell in the row and column",
    );
    read.set(name, values);
    return values;
  };
  return ({ sheet: name, area }: Area) => {
    const at = corners(area);
    if (at === undefined) throw new Error(`"${area}" is no area`);
    const values = sheet(name);
    const all: Array<string> = [];
    for (let row = at.top; row <= at.bottom; row++)
      for (let column = at.left; column <= at.right; column++)
        all.push(values.get(`${String(row)}:${String(column)}`) ?? "-");
    return all;
  };
}
const NOTHING: Element = {
  space: "",
  name: "",
  attributes: [],
  scope: new Map(),
  inside: [],
};

export interface Area {
  readonly sheet: string;
  readonly area: string;
}
interface Kept {
  readonly area: Area | undefined;
  readonly values: ReadonlyArray<string>;
}
export interface Series {
  readonly name: string;
  readonly nameAt: Area | undefined;
  readonly numbers: Kept;
  /** What is wrong with its points. */
  readonly faults: ReadonlyArray<string>;
}
export interface Chart {
  /** The slide from 1, and the place among the charts of that slide from 0. */
  readonly slide: number;
  readonly index: number;
  readonly outside: boolean;
  readonly series: ReadonlyArray<Series>;
  /** What is wrong with it in the file already. */
  readonly faults: ReadonlyArray<string>;
}

/** The sheet and the cells of a formula such as `'My sheet'!$B$2:$B$5`. */
function areaOf(formula: string): Area | undefined {
  const found = /^(?:'((?:[^']|'')+)'|([^'!()]+))!([^!]+)$/.exec(
    formula.trim(),
  );
  const area = found?.[3] ?? "";
  if (found === null || corners(area) === undefined) return undefined;
  return { sheet: (found[1] ?? found[2] ?? "").replaceAll("''", "'"), area };
}

/** A number as XML writes it. JavaScript also takes an empty text for 0, and "0x10" for 16. */
const isNumber = (value: string) =>
  /^\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?\s*$/i.test(value) &&
  Number.isFinite(Number(value));

/** The points of a series. `ptCount` says how many there are, and a gap has no point. */
function pointsOf(cache: Element | undefined): ReadonlyArray<string> {
  if (cache === undefined) return [];
  const all = children(cache);
  const counts = all.filter((one) => one.name === "ptCount");
  const count = attribute(counts[0], "val") ?? "";
  if (counts.length !== 1 || !/^\d{1,7}$/.test(count))
    throw new Error("it doesn't say once how many points it has");
  const kept = once(
    all
      .filter((one) => one.name === "pt")
      .map((one) => {
        const place = attribute(one, "idx") ?? "";
        if (!/^\d+$/.test(place) || Number(place) >= Number(count))
          throw new Error(`its point "${place}" isn't one of its ${count}`);
        const value = text(child(one, CHART, "v"));
        if (!isNumber(value) && !value.startsWith("#"))
          throw new Error(`its point ${place} says "${value}"`);
        return [
          String(Number(place)),
          isNumber(value) ? `n:${value.trim()}` : `e:${value}`,
        ] as const;
      }),
    "its point",
  );
  return Array.from(
    { length: Number(count) },
    (_, i) => kept.get(String(i)) ?? "-",
  );
}

function seriesOf(ser: Element): Series {
  const values = child(ser, CHART, "val", "yVal");
  const link = child(values, CHART, "numRef");
  const cache =
    child(link, CHART, "numCache") ?? child(values, CHART, "numLit");
  let points: ReadonlyArray<string> = [];
  const faults: Array<string> = [];
  try {
    points = pointsOf(cache);
  } catch (error) {
    faults.push(error instanceof Error ? error.message : String(error));
  }
  const title = child(ser, CHART, "tx");
  const titleLink = child(title, CHART, "strRef");
  const named = child(titleLink, CHART, "strCache");
  return {
    name:
      titleLink === undefined
        ? text(child(title, CHART, "v"))
        : text(
            child(
              named === undefined ? undefined : child(named, CHART, "pt"),
              CHART,
              "v",
            ),
          ),
    nameAt: areaOf(text(child(titleLink, CHART, "f"))),
    numbers: {
      area: areaOf(text(child(link, CHART, "f"))),
      values: points,
    },
    faults,
  };
}

/** Whether two values are the same. Only two numbers can differ in the last digit, which a file may round. */
function same(a: string, b: string) {
  if (!a.startsWith("n:") || !b.startsWith("n:")) return a === b;
  const [x, y] = [Number(a.slice(2)), Number(b.slice(2))];
  return Math.abs(x - y) <= 1e-12 * Math.max(Math.abs(x), Math.abs(y));
}
const shown = (values: ReadonlyArray<string>) =>
  values.length > 12
    ? `${values.slice(0, 12).join(" ")} and ${String(values.length - 12)} more`
    : values.length === 0
      ? "nothing"
      : values.join(" ");
/** What differs between the numbers of the chart in the file and another place that should have the same, or nothing. */
export const differs = (
  kept: ReadonlyArray<string>,
  other: ReadonlyArray<string>,
  where: string,
) =>
  kept.length === other.length &&
  kept.every((value, i) => same(value, other[i] ?? ""))
    ? []
    : [`the file has ${shown(kept)}, and ${where} ${shown(other)}`];

/** Every area that has to agree with the chart, and the values that the chart has for it. */
export const areas = (chart: Chart) =>
  chart.series.flatMap((series) => [
    ...(series.nameAt === undefined
      ? []
      : [{ at: series.nameAt, values: [`t:${series.name}`] }]),
    ...(series.numbers.area === undefined
      ? []
      : [{ at: series.numbers.area, values: series.numbers.values }]),
  ]);
/** A name can come from a cell with a number in it, and the chart keeps its text. */
export const asText = (at: Area, value: ReadonlyArray<string>, chart: Chart) =>
  chart.series.some(({ nameAt }) => nameAt === at)
    ? value.map((one) =>
        one.startsWith("n:") ? `t:${String(Number(one.slice(2)))}` : one,
      )
    : value;

function chartOf(
  deck: ReturnType<typeof open>,
  name: string,
  slide: number,
  index: number,
): Chart {
  const space = deck.xml(name);
  const series = below(space)
    .filter((one) => one.name === "ser" && CHART.includes(one.space))
    .map(seriesOf);
  const faults: Array<string> = [];
  let relation: Relation | undefined;
  try {
    relation = linked(
      deck.relations(name),
      child(space, CHART, "externalData"),
      "package",
      "oleObject",
    );
    if (relation === undefined) faults.push("it names no workbook");
  } catch (error) {
    faults.push(`its workbook can't be found: ${String(error)}`);
  }
  if (series.length === 0) faults.push("it has no series");
  for (const { name: title, numbers, faults: wrong } of series) {
    faults.push(...wrong.map((one) => `its series "${title}": ${one}`));
    if (!numbers.values.some((value) => value.startsWith("n:")))
      faults.push(`its series "${title}" has no numbers`);
    if (numbers.area === undefined)
      faults.push(`its series "${title}" doesn't say which cells it shows`);
  }
  const chart = {
    slide,
    index,
    outside: relation?.outside === true,
    series,
    faults,
  };
  if (relation?.outside === false)
    try {
      const cells = cellsOf(deck.read(relation.target));
      for (const { at, values } of areas(chart))
        faults.push(
          ...differs(
            values,
            asText(at, cells(at), chart),
            `${at.sheet}!${at.area} of its workbook in the file`,
          ),
        );
    } catch (error) {
      faults.push(`its workbook can't be read: ${String(error)}`);
    }
  return chart;
}

export interface Deck {
  readonly slides: number;
  readonly macros: boolean;
  readonly charts: ReadonlyArray<Chart>;
  /** The name of the part of its first slide. */
  readonly first: string;
}

export function readDeck(bytes: Buffer): Deck {
  const deck = open(bytes);
  const links = deck.relations(deck.main);
  const list = child(deck.xml(deck.main), SLIDES, "sldIdLst");
  const slides = (list === undefined ? [] : children(list))
    .filter((one) => one.name === "sldId")
    .map((one) => {
      const to = linked(links, one, "slide");
      if (to === undefined) throw new Error("a slide has no part");
      return to.target;
    });
  const charts = slides.flatMap((slide, i) => {
    const targets = deck.relations(slide);
    return below(deck.xml(slide))
      .filter((one) => one.name === "chart" && CHART.includes(one.space))
      .map((one, index) => {
        const to = linked(targets, one, "chart");
        if (to === undefined || to.outside)
          return {
            slide: i + 1,
            index,
            outside: false,
            series: [],
            faults: ["the slide names a chart that isn't there"],
          };
        return chartOf(deck, to.target, i + 1, index);
      });
  });
  return {
    slides: slides.length,
    macros: deck.macros,
    charts,
    first: slides[0] ?? "",
  };
}

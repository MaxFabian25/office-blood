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

/** An Office file as its parts, whose names are compared as Office does. */
function open(bytes: Buffer) {
  const parts = new Map(
    readZip(bytes).map((entry) => [plainName(entry.name), entry] as const),
  );
  const read = (name: string) => {
    const entry = parts.get(plainName(name));
    if (entry === undefined) throw new Error(`the file has no ${name}`);
    return entry.bytes();
  };
  const xml = (name: string) => {
    const data = read(name);
    const kind =
      data[0] === 0xff && data[1] === 0xfe
        ? "utf-16le"
        : data[0] === 0xfe && data[1] === 0xff
          ? "utf-16be"
          : "utf-8";
    return parse(new TextDecoder(kind).decode(data));
  };
  const relations = (of: string): ReadonlyMap<string, Relation> => {
    const { dir, base } = path.posix.parse(of);
    const name = path.posix.join(dir, "_rels", `${base}.rels`);
    if (!parts.has(plainName(name))) return new Map();
    return new Map(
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
    );
  };
  const main = [...relations("").values()].find(
    ({ kind }) => kind === "officeDocument",
  );
  if (main === undefined) throw new Error("the file names no main part");
  return { parts, read, xml, relations, main: main.target };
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
  const shared = [...links.values()].find(
    ({ kind }) => kind === "sharedStrings",
  );
  const words = (of: Element) =>
    below(of)
      .filter((one) => one.name === "t" && SHEETS.includes(one.space))
      .map(text)
      .join("");
  const texts =
    shared === undefined ? [] : children(book.xml(shared.target)).map(words);
  const sheets = new Map(
    children(child(book.xml(book.main), SHEETS, "sheets") ?? NOTHING).map(
      (one) =>
        [
          attribute(one, "name") ?? "",
          links.get(attribute(one, "id", RELATIONS) ?? "")?.target ?? "",
        ] as const,
    ),
  );
  const read = new Map<string, ReadonlyMap<string, string>>();
  const sheet = (name: string) => {
    const known = read.get(name);
    if (known !== undefined) return known;
    const part = sheets.get(name);
    if (part === undefined)
      throw new Error(`the workbook has no sheet "${name}"`);
    const values = new Map<string, string>();
    for (const cell of below(book.xml(part))) {
      if (cell.name !== "c" || !SHEETS.includes(cell.space)) continue;
      const value = child(cell, SHEETS, "v");
      const raw = text(value);
      const kind = attribute(cell, "t") ?? "n";
      const at = corners(attribute(cell, "r") ?? "");
      if (at === undefined)
        throw new Error("a cell of the workbook has no place");
      values.set(
        `${String(at.top)}:${String(at.left)}`,
        kind === "inlineStr"
          ? `t:${words(cell)}`
          : value === undefined
            ? "-"
            : kind === "s"
              ? `t:${texts[Number(raw)] ?? ""}`
              : kind === "b"
                ? `b:${raw === "1" ? "True" : "False"}`
                : kind === "e"
                  ? `e:${raw}`
                  : kind === "n"
                    ? `n:${raw}`
                    : `t:${raw}`,
      );
    }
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

const isNumber = (value: string) =>
  value.trim() !== "" && Number.isFinite(Number(value));

function seriesOf(ser: Element): Series {
  const values = child(ser, CHART, "val", "yVal");
  const link = child(values, CHART, "numRef");
  const cache =
    child(link, CHART, "numCache") ?? child(values, CHART, "numLit");
  const points = cache === undefined ? [] : children(cache);
  const count = Number(
    attribute(
      points.find((one) => one.name === "ptCount"),
      "val",
    ) ?? "0",
  );
  const kept = new Map(
    points
      .filter((one) => one.name === "pt")
      .map((one) => {
        const value = text(child(one, CHART, "v"));
        return [
          Number(attribute(one, "idx")),
          isNumber(value) ? `n:${value.trim()}` : `e:${value}`,
        ] as const;
      }),
  );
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
      values: Array.from(
        { length: Math.min(count, 1_000_000) },
        (_, i) => kept.get(i) ?? "-",
      ),
    },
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
  const external = child(space, CHART, "externalData");
  const relation = deck
    .relations(name)
    .get(attribute(external, "id", RELATIONS) ?? "");
  const faults: Array<string> = [];
  if (series.length === 0) faults.push("it has no series");
  for (const { name: title, numbers } of series) {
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
  if (relation === undefined) faults.push("it names no workbook");
  else if (!relation.outside)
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
      const to = links.get(attribute(one, "id", RELATIONS) ?? "");
      if (to === undefined) throw new Error("a slide has no part");
      return to.target;
    });
  const charts = slides.flatMap((slide, i) => {
    const targets = deck.relations(slide);
    return below(deck.xml(slide))
      .filter((one) => one.name === "chart" && CHART.includes(one.space))
      .map((one, index) => {
        const to = targets.get(attribute(one, "id", RELATIONS) ?? "");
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
    macros: [...deck.parts.keys()].some((name) =>
      /(?:^|\/)vbaproject[^/]*$/.test(name),
    ),
    charts,
    first: slides[0] ?? "",
  };
}

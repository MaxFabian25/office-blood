/**
 * What a deck says about its slides and charts, before PowerPoint opens it. `pptx-blood` wrote each of these decks, so a part, a relation or an
 * element that this reader doesn't know, or that somebody could read in two ways, is a fault of the deck. It shares no code with the package.
 */
import * as fs from "node:fs";
import { inflateRawSync } from "node:zlib";
import { Schema } from "effect";
import { plainName, readZip } from "../zip.ts";
import {
  attribute,
  below,
  elements,
  FORMS,
  listed,
  named,
  one,
  only,
  parseStrict,
  textOf,
} from "./xml.ts";
import type { Element } from "./xml.ts";

/** What stands in a cell or a point. Nothing isn't 0, and a truth value isn't 1. */
export type Value = null | string | number | boolean;

export interface Line {
  /** The single cells that a name, the categories or the values come from, in order. */
  readonly cells: ReadonlyArray<string>;
  readonly values: ReadonlyArray<Value>;
}
export interface Series {
  /** Only a chart whose workbook lies outside may have none. */
  readonly name: Line | undefined;
  readonly categories: Line;
  readonly values: Line;
}
export interface Chart {
  /** From 1, as PowerPoint counts them. */
  readonly slide: number;
  /** The ID of its frame. PowerPoint gives a chart in a placeholder another name than the file, and the same ID. */
  readonly id: number;
  readonly name: string;
  /** The name of the sheet, or nothing when the workbook lies outside of the deck. */
  readonly sheet: string | undefined;
  readonly series: ReadonlyArray<Series>;
}
export interface Deck {
  readonly slides: number;
  readonly charts: ReadonlyArray<Chart>;
  readonly hasMacros: boolean;
  /** Where the chart and its workbook disagree. */
  readonly faults: ReadonlyArray<string>;
}

const OPEN = "http://schemas.openxmlformats.org";
const PACKAGE = `${OPEN}/package/2006`;
const STRICT = "http://purl.oclc.org/ooxml";
const SHEETS = new Set([
  `${OPEN}/spreadsheetml/2006/main`,
  // The template of deck 01 is older than the standard, and so are the workbooks in it.
  `${OPEN}/spreadsheetml/2006/5/main`,
]);

const words = (text: string) => text.trim().split(/\s+/);
/** Every type that one of the 30 decks has, or a workbook in one. Another one may hold anything, also macros. */
const RELATION_LIST =
  "application/vnd.openxmlformats-package.relationships+xml";
const OFFICE_TYPES = "application/vnd.openxmlformats-officedocument.";
const TYPES = new Set([
  ...words(
    `custom-properties+xml drawingml.chart+xml drawingml.diagramColors+xml drawingml.diagramData+xml drawingml.diagramLayout+xml
     drawingml.diagramStyle+xml extended-properties+xml oleObject presentationml.commentAuthors+xml presentationml.comments+xml
     presentationml.handoutMaster+xml presentationml.notesMaster+xml presentationml.notesSlide+xml presentationml.presProps+xml
     presentationml.presentation.main+xml presentationml.printerSettings presentationml.slide+xml presentationml.slideLayout+xml
     presentationml.slideMaster+xml presentationml.tableStyles+xml presentationml.tags+xml presentationml.viewProps+xml
     spreadsheetml.printerSettings spreadsheetml.sharedStrings+xml spreadsheetml.sheet spreadsheetml.sheet.main+xml
     spreadsheetml.styles+xml spreadsheetml.table+xml spreadsheetml.worksheet+xml theme+xml themeOverride+xml vmlDrawing
     wordprocessingml.document`,
  ).map((name) => OFFICE_TYPES + name),
  ...words(
    `chartcolorstyle+xml chartstyle+xml drawingml.diagramDrawing+xml vbaProject`,
  ).map((name) => `application/vnd.ms-office.${name}`),
  ...words(
    `changesinfo+xml presentation.macroEnabled.main+xml revisioninfo+xml`,
  ).map((name) => `application/vnd.ms-powerpoint.${name}`),
  ...words(
    `application/vnd.openxmlformats-package.core-properties+xml application/vnd.openxmlformats-package.relationships+xml application/xml
     application/pdf audio/wav image/gif image/jpeg image/png image/svg+xml image/x-emf image/x-wmf`,
  ),
]);
/** The same for relations. The first ones begin as the form of the deck says. */
const OFFICE_RELATIONS = new Set(
  words(
    `audio chart commentAuthors comments custom-properties diagramColors diagramData diagramLayout diagramQuickStyle extended-properties
     extendedProperties handoutMaster hyperlink image metadata/thumbnail notesMaster notesSlide officeDocument oleObject package presProps
     printerSettings sharedStrings slide slideLayout slideMaster styles table tableStyles tags theme themeOverride viewProps vmlDrawing
     worksheet`,
  ),
);
const RELATIONS = new Set([
  ...words(
    `2006/relationships/vbaProject 2007/relationships/diagramDrawing 2011/relationships/chartColorStyle 2011/relationships/chartStyle
     2015/10/relationships/revisionInfo 2016/11/relationships/changesInfo`,
  ).map((name) => `http://schemas.microsoft.com/office/${name}`),
  ...words("core-properties thumbnail").map(
    (name) => `${PACKAGE}/relationships/metadata/${name}`,
  ),
]);

const VBA_TYPE = /vbaProject|macroEnabled/i;
/** A compound file with the folder that holds macros. */
const holdsMacros = (bytes: Buffer) =>
  bytes.subarray(0, 4).equals(Buffer.from("d0cf11e0", "hex")) &&
  bytes.includes(Buffer.from("_VBA_PROJECT", "utf16le"));

const isStrictName = (space: string) => space.startsWith(`${STRICT}/`);
const isTransitionalName = (space: string) =>
  /^http:\/\/schemas\.openxmlformats\.org\/(?!package\/|markup-compatibility\/)[^/]+\/2006\//.test(
    space,
  );

interface Relation {
  readonly type: string;
  /** The part, or nothing when it leads outside. */
  readonly part: string | undefined;
}

const Packer = Schema.is(
  Schema.Struct({ engine: Schema.Struct({ bytesWritten: Schema.Finite }) }),
);
/** How many bytes the packer took. More can follow that nobody reads. */
const packedLength = (result: unknown) =>
  Packer(result) ? result.engine.bytesWritten : undefined;

/** The parts of an archive in which every header says the same as the directory, and no byte is left over. */
function unpack(file: Buffer): ReadonlyMap<string, Buffer> {
  const entries = readZip(file);
  const size = entries.reduce(
    (sum, { record, entry }) => sum + record.length + entry.length + 4,
    22,
  );
  if (size !== file.length)
    throw new Error("The archive has bytes that belong to no part");
  const parts = new Map<string, Buffer>();
  const names = new Set<string>();
  for (const { name, record, entry, bytes } of entries) {
    const start = 30 + record.readUInt16LE(26) + record.readUInt16LE(28);
    const isPlain =
      record.readUInt32LE(0) === 0x04034b50 &&
      // From the version to the length of the name, a header and its entry have the same fields.
      record.subarray(4, 28).equals(entry.subarray(6, 30)) &&
      (record.readUInt16LE(6) & ~0x0806) === 0 &&
      record.toString("utf8", 30, 30 + record.readUInt16LE(26)) === name &&
      record.length === start + record.readUInt32LE(18);
    if (
      !isPlain ||
      !/^[\w[\]./ -]+$/.test(name) ||
      /^\/|(?:^|\/)\.{0,2}\//.test(name)
    )
      throw new Error(`The archive has an unclear entry, ${name}`);
    // Some programs write an entry for a folder.
    if (name.endsWith("/") && record.length === start) continue;
    if (names.has(plainName(name)))
      throw new Error(`The archive has ${name} twice`);
    names.add(plainName(name));
    const method = record.readUInt16LE(8);
    if (
      method !== 0 &&
      (method !== 8 ||
        packedLength(inflateRawSync(record.subarray(start), { info: true })) !==
          record.length - start)
    )
      throw new Error(`${name} isn't packed in a way that this reader knows`);
    parts.set(name, bytes());
  }
  return parts;
}

class Archive {
  readonly parts: ReadonlyMap<string, Buffer>;
  readonly #defaults = new Map<string, string>();
  readonly #overrides = new Map<string, string>();
  readonly #roots = new Map<string, Element>();
  readonly #relations = new Map<string, ReadonlyMap<string, Relation>>();
  hasMacros = false;
  isStrict = false;

  constructor(file: Buffer) {
    this.parts = unpack(file);
    const types = this.root("[Content_Types].xml");
    if (types.space !== `${PACKAGE}/content-types` || types.name !== "Types")
      throw new Error("The list of types is another document");
    for (const x of listed(types, {
      Default: ["Extension", "ContentType"],
      Override: ["PartName", "ContentType"],
    })) {
      const type = attribute(x, "ContentType");
      if (!TYPES.has(type)) throw new Error(`Nobody knows the type ${type}`);
      if (VBA_TYPE.test(type)) this.hasMacros = true;
      const [list, key] =
        x.name === "Default"
          ? [this.#defaults, attribute(x, "Extension").toLowerCase()]
          : [this.#overrides, attribute(x, "PartName").toLowerCase()];
      if (list.has(key)) throw new Error(`${key} has two types`);
      list.set(key, type);
    }
    for (const name of this.#overrides.keys())
      if (![...this.parts.keys()].some((x) => `/${x.toLowerCase()}` === name))
        throw new Error(`The list of types names ${name}, which isn't there`);
    for (const [name, bytes] of this.parts) {
      if (name !== "[Content_Types].xml" && this.typeOf(name) === undefined)
        throw new Error(`${name} has no type`);
      if (holdsMacros(bytes)) this.hasMacros = true;
      // Office doesn't look at the case of a name, and finds relations by their name or their type.
      if (/\.rels$/i.test(name) || this.typeOf(name) === RELATION_LIST)
        this.#relate(name);
      else if (this.typeOf(name)?.endsWith("xml") === true) this.root(name);
    }
    const isStrict = new Set<boolean>();
    for (const root of this.#roots.values())
      for (const x of [root, ...below(root)])
        for (const key of [x.space, ...x.attributes.keys()])
          if (isStrictName(key.replace("{", ""))) isStrict.add(true);
          else if (isTransitionalName(key.replace("{", "")))
            isStrict.add(false);
    for (const list of this.#relations.values())
      for (const { type } of list.values())
        if (isStrictName(type)) isStrict.add(true);
        else if (isTransitionalName(type)) isStrict.add(false);
    if (isStrict.size > 1)
      throw new Error("The file mixes the two forms of the standard");
    this.isStrict = isStrict.has(true);
  }

  typeOf(name: string) {
    return (
      this.#overrides.get(`/${name.toLowerCase()}`) ??
      this.#defaults.get(/\.([^./]*)$/.exec(name)?.[1]?.toLowerCase() ?? "")
    );
  }

  root(name: string): Element {
    const known = this.#roots.get(name);
    if (known !== undefined) return known;
    const bytes = this.parts.get(name);
    if (bytes === undefined) throw new Error(`${name} isn't in the archive`);
    try {
      const root = parseStrict(bytes);
      this.#roots.set(name, root);
      return root;
    } catch (cause) {
      throw new Error(`${name}: ${messageOf(cause)}`, { cause });
    }
  }

  #relate(name: string) {
    const [whole, folder = "", file = ""] =
      /^((?:.*\/)?)_rels\/([^/]*)\.rels$/.exec(name) ?? [];
    if (whole === undefined || this.typeOf(name) !== RELATION_LIST)
      throw new Error(`${name} isn't a plain list of relations`);
    const source = folder + file;
    if (source !== "" && !this.parts.has(source))
      throw new Error(`${name} belongs to no part`);
    const root = this.root(name);
    if (
      root.space !== `${PACKAGE}/relationships` ||
      root.name !== "Relationships"
    )
      throw new Error(`${name} is another document`);
    const found = new Map<string, Relation>();
    for (const x of listed(root, {
      Relationship: ["Id", "Type", "Target", "TargetMode"],
    })) {
      const [id, type, target] = [
        attribute(x, "Id"),
        attribute(x, "Type"),
        attribute(x, "Target"),
      ];
      const mode = x.attributes.get("TargetMode") ?? "Internal";
      const office = [
        `${OPEN}/officeDocument/2006/relationships/`,
        `${STRICT}/officeDocument/relationships/`,
      ].find((start) => type.startsWith(start));
      if (
        !RELATIONS.has(type) &&
        !(
          office !== undefined &&
          OFFICE_RELATIONS.has(type.slice(office.length))
        )
      )
        throw new Error(`${name} has a relation of the unknown type ${type}`);
      if (VBA_TYPE.test(type)) this.hasMacros = true;
      if (found.has(id))
        throw new Error(`${name} has the relation ${id} twice`);
      if (mode !== "Internal" && mode !== "External")
        throw new Error(`${name} has the mode ${mode}`);
      if (mode === "External" && this.#leadsInside(folder, target))
        throw new Error(
          `${name} calls ${target} external, and the archive has that part`,
        );
      // PowerPoint itself writes this for a picture that it has lost.
      const isLost = target === "NULL" && type.endsWith("/image");
      const part =
        mode === "External" || isLost ? undefined : inside(folder, target);
      if (part !== undefined && !this.parts.has(part))
        throw new Error(`${source} names ${part}, which isn't in the archive`);
      found.set(id, { type, part });
    }
    this.#relations.set(source, found);
  }

  /** Whether a program that overlooks the word "External" would find a part here. */
  #leadsInside(folder: string, target: string) {
    const url = URL.parse(target, `http://archive/${folder}`);
    if (url?.host !== "archive") return false;
    let way = url.pathname;
    try {
      way = decodeURIComponent(way);
    } catch {
      // Then it is no name of a part either.
    }
    return [...this.parts.keys()].some(
      (part) => `/${part}`.toLowerCase() === way.toLowerCase(),
    );
  }

  /** The relation types of this file begin so. */
  get office() {
    return this.isStrict
      ? `${STRICT}/officeDocument/relationships`
      : `${OPEN}/officeDocument/2006/relationships`;
  }

  relation(source: string, id: string): Relation {
    const found = this.#relations.get(source)?.get(id);
    if (found === undefined) throw new Error(`${source} has no relation ${id}`);
    return found;
  }

  /** The part behind a relation, when the relation and the part are what they have to be. */
  follow(source: string, element: Element, kind: string, type: string): string {
    const found = this.relation(
      source,
      attribute(element, `{${this.office}}id`),
    );
    if (found.type !== `${this.office}/${kind}`)
      throw new Error(`${source} has a ${found.type} in place of a ${kind}`);
    if (found.part === undefined)
      throw new Error(`The ${kind} of ${source} lies outside`);
    if (this.typeOf(found.part) !== OFFICE_TYPES + type)
      throw new Error(`${found.part} isn't a ${type}`);
    return found.part;
  }

  /** The one part that the archive is about. */
  get main(): string {
    const [first, ...more] = [
      ...(this.#relations.get("")?.values() ?? []),
    ].filter(({ type }) => type === `${this.office}/officeDocument`);
    if (first?.part === undefined || more.length > 0)
      throw new Error("The archive doesn't have one main part");
    return first.part;
  }

  partsOf(type: string) {
    return [...this.parts.keys()].filter(
      (name) => this.typeOf(name) === OFFICE_TYPES + type,
    );
  }
}

const messageOf = (cause: unknown) =>
  cause instanceof Error ? cause.message : String(cause);

/** The part that a target names. */
function inside(folder: string, target: string): string {
  if (!/^[\w./ -]+$/.test(target))
    throw new Error(`The target ${target} isn't plain`);
  const way = target.startsWith("/") ? [] : folder.split("/").filter(Boolean);
  for (const step of target.replace(/^\//, "").split("/"))
    if (step === "..") {
      if (way.pop() === undefined)
        throw new Error(`The target ${target} leads out of the archive`);
    } else if (step === "" || step === ".")
      throw new Error(`The target ${target} isn't plain`);
    else way.push(step);
  return way.join("/");
}

const NUMBER = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;
function numberOf(text: string): number {
  const number = Number(text);
  if (!NUMBER.test(text) || !Number.isFinite(number))
    throw new Error(`${text} isn't a number`);
  if (number === 0 && /[1-9]/.test(text.replace(/e.*/i, "")))
    throw new Error(`${text} is too small to be compared`);
  return number;
}

const letters = (column: number): string =>
  (column <= 26 ? "" : letters(Math.floor((column - 1) / 26))) +
  String.fromCodePoint(65 + ((column - 1) % 26));
const columnOf = (name: string) =>
  Array.from(name).reduce(
    (sum, x) => sum * 26 + (x.codePointAt(0) ?? 0) - 64,
    0,
  );

/** The sheet and the single cells of a reference such as `Sheet1!$A$2:$A$5`, which is one row or one column. */
function cellsOf(reference: string) {
  const found =
    /^(?:'((?:[^']|'')+)'|([^'!\s(),]+))!\$([A-Z]{1,3})\$([1-9]\d{0,6})(?::\$([A-Z]{1,3})\$([1-9]\d{0,6}))?$/.exec(
      reference,
    );
  if (found === null) throw new Error(`${reference} isn't one row or column`);
  const [, quoted, bare = "", fromColumn = "", fromRow = ""] = found;
  const [left, top] = [columnOf(fromColumn), Number(fromRow)];
  const right = columnOf(found[5] ?? fromColumn);
  const bottom = Number(found[6] ?? fromRow);
  const count = right - left + bottom - top + 1;
  if (
    right < left ||
    bottom < top ||
    (right > left && bottom > top) ||
    count > 1000
  )
    throw new Error(`${reference} isn't one row or column`);
  return {
    sheet: quoted?.replaceAll("''", "'") ?? bare,
    cells: Array.from({ length: count }, (_, i) =>
      right > left
        ? `${letters(left + i)}${String(top)}`
        : `${letters(left)}${String(top + i)}`,
    ),
  };
}

/** A name, categories or values, as the chart itself keeps them. */
function line(parent: Element, kind: "str" | "num") {
  only(parent, `${kind}Ref`);
  const reference = only(one(parent, `${kind}Ref`), "f", `${kind}Cache`);
  const where = cellsOf(textOf(one(reference, "f")));
  const cache = only(
    one(reference, `${kind}Cache`),
    "ptCount",
    "pt",
    ...(kind === "num" ? ["formatCode"] : []),
  );
  const count = attribute(one(cache, "ptCount"), "val");
  if (count !== String(where.cells.length))
    throw new Error(
      `A chart says ${count} points for ${String(where.cells.length)} cells`,
    );
  const values = where.cells.map((): Value => null);
  for (const point of named(cache, "pt")) {
    const index = attribute(point, "idx");
    if (!/^(?:0|[1-9]\d*)$/.test(index) || values[Number(index)] !== null)
      throw new Error(`A chart has a point ${index} that can't be there`);
    const text = textOf(one(only(point, "v"), "v"));
    values[Number(index)] = kind === "num" ? numberOf(text) : text;
  }
  return { ...where, values };
}

/** Excel keeps 15 digits, and the chart beside it can have two more. */
export const isSame = (a: Value, b: Value) =>
  a === b ||
  (typeof a === "number" &&
    typeof b === "number" &&
    a.toPrecision(15) === b.toPrecision(15));
export const shown = (value: Value) =>
  value === null ? "nothing" : JSON.stringify(value);

/** What each cell of a workbook holds. Another cell than these is empty. */
function readWorkbook(file: Buffer) {
  const book = new Archive(file);
  if (book.hasMacros) throw new Error("It has macros");
  const { main } = book;
  const root = book.root(main);
  if (
    book.typeOf(main) !== `${OFFICE_TYPES}spreadsheetml.sheet.main+xml` ||
    root.name !== "workbook" ||
    !SHEETS.has(root.space)
  )
    throw new Error("Its main part isn't a workbook");
  const strings = book
    .partsOf("spreadsheetml.sharedStrings+xml")
    .flatMap((name) =>
      named(only(book.root(name), "si"), "si").map((x) =>
        plainText(one(only(x, "t"), "t")),
      ),
    );
  const sheets = new Map<string, ReadonlyMap<string, Value>>();
  for (const x of named(only(one(root, "sheets"), "sheet"), "sheet")) {
    const name = attribute(x, "name");
    if ([...sheets.keys()].some((y) => y.toLowerCase() === name.toLowerCase()))
      throw new Error(`It has the sheet ${name} twice`);
    sheets.set(
      name,
      readCells(
        book.root(
          book.follow(main, x, "worksheet", "spreadsheetml.worksheet+xml"),
        ),
        strings,
        root.space,
      ),
    );
  }
  return sheets;
}

const plainText = (element: Element) => {
  const text = textOf(element);
  if (/_x[\dA-Fa-f]{4}_/.test(text))
    throw new Error(`The text ${text} can be read in two ways`);
  return text;
};

function readCells(
  sheet: Element,
  strings: ReadonlyArray<string>,
  space: string,
) {
  if (sheet.name !== "worksheet" || sheet.space !== space)
    throw new Error("A sheet is another document");
  const cells = new Map<string, Value>();
  const rows = new Set<string>();
  for (const row of named(only(one(sheet, "sheetData"), "row"), "row")) {
    const number = attribute(row, "r");
    if (rows.has(number)) throw new Error(`The row ${number} is there twice`);
    rows.add(number);
    for (const cell of named(only(row, "c"), "c")) {
      const place = attribute(cell, "r");
      if (cells.has(place) || !/^[A-Z]{1,3}[1-9]\d*$/.test(place))
        throw new Error(`The cell ${place} is there twice, or isn't a cell`);
      if (
        !place.endsWith(number) ||
        !/[A-Z]$/.test(place.slice(0, -number.length))
      )
        throw new Error(`The cell ${place} is in the row ${number}`);
      const type = cell.attributes.get("t") ?? "n";
      only(cell, type === "inlineStr" ? "is" : "v");
      if (elements(cell).length === 0 && type === "n") cells.set(place, null);
      else if (type === "inlineStr")
        cells.set(place, plainText(one(only(one(cell, "is"), "t"), "t")));
      else {
        const text = textOf(one(cell, "v"));
        cells.set(place, cellValue(type, text, strings));
      }
    }
  }
  return cells;
}

function cellValue(type: string, text: string, strings: ReadonlyArray<string>) {
  if (type === "n") return numberOf(text);
  if (type === "b" && /^[01]$/.test(text)) return text === "1";
  const shared = /^\d+$/.test(text) ? strings[Number(text)] : undefined;
  if (type !== "s" || shared === undefined)
    throw new Error(`A cell has ${text} of the kind ${type}`);
  return shared;
}

const KINDS = new Set([
  "barChart",
  "lineChart",
  "pieChart",
  "pie3DChart",
  "doughnutChart",
]);

function readChart(
  deck: Archive,
  part: string,
  at: Pick<Chart, "slide" | "id" | "name">,
  faults: Array<string>,
): Chart {
  const root = deck.root(part);
  const space = deck.isStrict
    ? `${STRICT}/drawingml/chart`
    : `${OPEN}/drawingml/2006/chart`;
  if (root.space !== space || root.name !== "chartSpace")
    throw new Error(`${part} isn't a chart`);
  const plots = elements(one(one(root, "chart"), "plotArea")).filter((x) =>
    x.name.endsWith("Chart"),
  );
  const [plot] = plots;
  if (plot === undefined || plots.length > 1 || !KINDS.has(plot.name))
    throw new Error(`${part} isn't one chart of a kind that this reader knows`);
  const all = [...below(root)].filter((x) => x.name === "ser");
  const found = named(plot, "ser").map((x) => {
    for (const other of ["xVal", "yVal", "bubbleSize"])
      if (named(x, other).length > 0) throw new Error(`${part} has ${other}`);
    return {
      order: numberOf(attribute(one(x, "order"), "val")),
      name: named(x, "tx").length === 0 ? undefined : line(one(x, "tx"), "str"),
      categories: line(one(x, "cat"), "str"),
      values: line(one(x, "val"), "num"),
    };
  });
  const series = found.toSorted((a, b) => a.order - b.order);
  if (
    found.length === 0 ||
    all.length !== found.length ||
    new Set(series.map(({ order }) => order)).size !== series.length
  )
    throw new Error(`${part} has no series, or some that aren't clear`);
  for (const [i, { values, categories }] of series.entries())
    if (
      values.values.every((value) => value === null) ||
      values.values.length !== categories.values.length
    )
      throw new Error(`Series ${String(i + 1)} of ${part} has no full values`);

  const external = one(root, "externalData");
  const id = attribute(external, `{${deck.office}}id`);
  const relation = deck.relation(part, id);
  if (
    relation.part === undefined &&
    relation.type === `${deck.office}/oleObject`
  )
    return { ...at, sheet: undefined, series };
  const workbook = deck.follow(
    part,
    external,
    "package",
    "spreadsheetml.sheet",
  );
  const names = new Set(
    series.flatMap((x) => [x.name?.sheet, x.categories.sheet, x.values.sheet]),
  );
  if (names.has(undefined))
    throw new Error(`${part} has a series without a name`);
  const [sheet = ""] = names;
  const bytes = deck.parts.get(workbook) ?? Buffer.alloc(0);
  let cells: ReadonlyMap<string, Value> | undefined;
  try {
    cells = readWorkbook(bytes).get(sheet);
  } catch (cause) {
    throw new Error(`${workbook}: ${messageOf(cause)}`, { cause });
  }
  if (cells === undefined || names.size > 1)
    throw new Error(`${part} doesn't come from one sheet of its workbook`);
  for (const [i, x] of series.entries())
    for (const { cells: places, values } of [
      x.name,
      x.categories,
      x.values,
    ].filter((all) => all !== undefined))
      for (const [k, place] of places.entries()) {
        const [there, here] = [cells.get(place) ?? null, values[k] ?? null];
        if (!isSame(there, here))
          faults.push(
            `${part}, series ${String(i + 1)}: the chart has ${shown(here)}, and ${place} of its workbook has ${shown(there)}`,
          );
      }
  return { ...at, sheet, series };
}

/** Each chart of a slide, from the back to the front, with the ID and the name of its frame. */
function framesOf(root: Element, chartSpace: string) {
  const found: Array<
    { readonly element: Element } & Pick<Chart, "id" | "name">
  > = [];
  const walk = (element: Element, above: ReadonlyArray<Element>) => {
    if (element.space === chartSpace) {
      const [data, graphic, frame, ...outer] = above.toReversed();
      if (
        element.name !== "chart" ||
        data?.name !== "graphicData" ||
        data.attributes.get("uri") !== chartSpace ||
        graphic?.name !== "graphic" ||
        frame?.name !== "graphicFrame" ||
        outer.some((x) => x.space === FORMS) ||
        elements(data).length !== 1
      )
        throw new Error("A slide has a chart in an unclear place");
      const about = one(one(frame, "nvGraphicFramePr"), "cNvPr");
      found.push({
        element,
        id: numberOf(attribute(about, "id")),
        name: attribute(about, "name"),
      });
      return;
    }
    for (const x of element.inside)
      if (typeof x !== "string") walk(x, [...above, element]);
  };
  walk(root, []);
  return found;
}

/**
 * The one place of a folder, also behind a link. `path.join` takes `link/..` away before anybody follows the link, and so does the plain
 * `realpathSync`.
 */
export const placeOf = (folder: string) => fs.realpathSync.native(folder);

/** Throws when the deck can't be read in one way only. */
export function readDeck(file: Buffer, ending: ".pptx" | ".pptm"): Deck {
  const deck = new Archive(file);
  const { main } = deck;
  const mainType =
    ending === ".pptm"
      ? "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"
      : `${OFFICE_TYPES}presentationml.presentation.main+xml`;
  if (deck.typeOf(main) !== mainType)
    throw new Error(
      `${main} has the type ${deck.typeOf(main) ?? "of nothing"}`,
    );
  if (deck.hasMacros !== (ending === ".pptm"))
    throw new Error(
      deck.hasMacros
        ? "The deck has macros, and its name doesn't say so"
        : "The deck has lost its macros",
    );
  const space = deck.isStrict
    ? `${STRICT}/presentationml/main`
    : `${OPEN}/presentationml/2006/main`;
  const root = deck.root(main);
  if (root.name !== "presentation" || root.space !== space)
    throw new Error(`${main} isn't a presentation`);
  const entries = named(only(one(root, "sldIdLst"), "sldId"), "sldId");
  const ids = new Set(entries.map((x) => attribute(x, "id")));
  const slides = entries.map((x) =>
    deck.follow(main, x, "slide", "presentationml.slide+xml"),
  );
  if (
    slides.length === 0 ||
    ids.size !== slides.length ||
    new Set(slides).size !== slides.length ||
    deck.partsOf("presentationml.slide+xml").length !== slides.length
  )
    throw new Error("The list of slides and the slides don't fit together");
  const faults: Array<string> = [];
  const chartParts = new Set<string>();
  const charts = slides.flatMap((slide, i) => {
    const top = deck.root(slide);
    if (top.name !== "sld" || top.space !== space)
      throw new Error(`${slide} isn't a slide`);
    return framesOf(
      top,
      deck.isStrict
        ? `${STRICT}/drawingml/chart`
        : `${OPEN}/drawingml/2006/chart`,
    ).map(({ element, id, name }) => {
      const part = deck.follow(slide, element, "chart", "drawingml.chart+xml");
      if (chartParts.has(part)) throw new Error(`${part} is there twice`);
      chartParts.add(part);
      return readChart(deck, part, { slide: i + 1, id, name }, faults);
    });
  });
  if (deck.partsOf("drawingml.chart+xml").length !== chartParts.size)
    throw new Error("The deck has a chart that is on no slide");
  return { slides: slides.length, charts, hasMacros: deck.hasMacros, faults };
}

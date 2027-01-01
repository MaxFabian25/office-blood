/**
 * Everything of which a workbook can have thousands, together with what it points at. A search takes long only when the things that are
 * looked for and the list that they are looked for in both get longer. So each copy of an element can point at an entry of its own, and
 * the other list grows with it: cells with their formats, formulas with the columns of their table, sheets with their parts. A formula can
 * name many entries, so each copy of one names as many as people write into a long one. And because a short word finds a name with many
 * soft hyphens in it, each copy of a formula can also name one thing whose name grows with the list.
 */
import { ELEMENTS, filled, MODEL, numbered, VALUES } from "./model.ts";
import type { Part, Spot } from "./model.ts";
import { writeZip } from "./zip.ts";

/** What is there once more for each copy. */
interface Entries {
  readonly elements: ReadonlyArray<Spot>;
  /** Whole parts of the file. */
  readonly parts: ReadonlyArray<string>;
  /** Words in all of these that get the number of the copy, because the pieces find each other by them. */
  readonly words: ReadonlyArray<string>;
  /** The area of a table that is there once more. */
  readonly area?: (n: number) => string;
}

/** A value that is another one in each copy, and the entries that it means. */
interface Different {
  readonly value: Spot;
  readonly text: (n: number) => string;
  readonly to: Entries;
}

export interface List {
  readonly element: Spot;
  /** Besides the values that can't be the same twice. */
  readonly different: ReadonlyArray<Different>;
  /** A name that gets longer with the list. */
  readonly long?: Spot;
}

const textOf = ({ part, from, to }: Spot) =>
  (MODEL[part] ?? "").slice(from, to);
const isIn = (inner: Spot, outer: Spot) =>
  inner.part === outer.part && inner.from >= outer.from && inner.to <= outer.to;
/** The first element of this name that holds this text. */
const element = (part: string, name: string, text = ""): Spot => {
  const found = ELEMENTS.find(
    (one) =>
      one.part === part && one.name === name && textOf(one).includes(text),
  );
  if (!found) throw new Error(`No <${name}> in ${part} holds ${text}`);
  return found;
};

const TYPES = "[Content_Types].xml";
const BOOK = "xl/workbook.xml";
const BOOK_RELATIONS = "xl/_rels/workbook.xml.rels";
const STYLES = "xl/styles.xml";
const SHEET = "xl/worksheets/sheet1.xml";
const SHEET_RELATIONS = "xl/worksheets/_rels/sheet1.xml.rels";
const SECOND = "xl/worksheets/sheet2.xml";
const SECOND_RELATIONS = "xl/worksheets/_rels/sheet2.xml.rels";
const TABLE = "xl/tables/table1.xml";
const LINK = "xl/externalLinks/externalLink1.xml";
const METADATA = "xl/metadata.xml";

const list = (...elements: ReadonlyArray<Spot>): Entries => ({
  elements,
  parts: [],
  words: [],
});
/** A sheet with a table of its own. */
const SHEETS: Entries = {
  elements: [
    element(BOOK, "sheet", "Second"),
    element(BOOK_RELATIONS, "Relationship", "sheet2"),
    element(TYPES, "Override", "sheet2"),
    element(TYPES, "Override", "table1"),
  ],
  parts: [SECOND, SECOND_RELATIONS, TABLE],
  words: ["Second", "rId2", "sheet2", "table1", "Orders"],
  // Its table is as large as the first one is in the model, and not as that gets.
  area: () => `A1:B${String((MODEL[SECOND] ?? "").split("<row").length - 1)}`,
};
/** One more table in the same sheet. */
const TABLES: Entries = {
  elements: [
    element(SECOND, "tablePart"),
    element(SECOND_RELATIONS, "Relationship", "table1"),
    element(TYPES, "Override", "table1"),
  ],
  parts: [TABLE],
  words: ["rId1", "table1", "Orders"],
  // Below the first one, each with a free row behind it.
  area: (n) => `A${String(10 + 3 * n)}:B${String(11 + 3 * n)}`,
};
/** Another workbook that formulas read from. */
const LINKS: Entries = {
  elements: [
    element(BOOK, "externalReference"),
    element(BOOK_RELATIONS, "Relationship", "externalLink1"),
    element(TYPES, "Override", "externalLink1"),
  ],
  parts: [LINK, "xl/externalLinks/_rels/externalLink1.xml.rels"],
  words: ["rId8", "externalLink1"],
};
/** A column of the table, with a cell for its name and one with its formula. */
const COLUMNS = list(
  element(TABLE, "tableColumn", "Price"),
  element(SECOND, "c", "Price"),
  element(SECOND, "c", "<f>"),
);
const PIVOTS: Entries = {
  elements: [element(TYPES, "Override", "pivotTable1")],
  parts: ["xl/pivotTables/pivotTable1.xml"],
  words: ["pivotTable1"],
};
const FORMATS = list(element(STYLES, "xf", "alignment"));
const NAMES = list(element(BOOK, "definedName"));

/** How many entries each copy of a formula names. A quick search through a long list shows only when it happens this often. */
const NAMED = 40;
/** The same for sheets and tables. Each has parts of its own, which take so long that a slow search shows only behind more names. */
const NAMED_WITH_PARTS = 100;

const ordinal = (n: number) => String(n + 1);
const called = (word: string) => (n: number) => `${word}_${String(n)}`;
/**
 * What a value of the model means: its element, its name, the word of it that says so or nothing for all of it, how the copy with a number
 * says it, and the list that has it.
 */
const MEANINGS: ReadonlyArray<
  readonly [
    part: string,
    element: string,
    name: string,
    word: string,
    says: (n: number) => string,
    to: Entries,
  ]
> = [
  // A part of the file.
  [BOOK, "sheet", "r:id", "", called("rId2"), SHEETS],
  [BOOK, "externalReference", "r:id", "", called("rId8"), LINKS],
  [SECOND, "tablePart", "r:id", "", called("rId1"), TABLES],
  [
    SHEET,
    "hyperlink",
    "r:id",
    "",
    called("rId0"),
    list(element(SHEET_RELATIONS, "Relationship", "hyperlink")),
  ],
  ...[
    [BOOK_RELATIONS, "sheet2", SHEETS] as const,
    [BOOK_RELATIONS, "externalLink1", LINKS] as const,
    [SECOND_RELATIONS, "table1", TABLES] as const,
    [SHEET_RELATIONS, "pivotTable1", PIVOTS] as const,
  ].map(
    ([part, word, to]) =>
      [part, "Relationship", "Target", word, called(word), to] as const,
  ),
  // The place in another list.
  [BOOK, "definedName", "localSheetId", "", String, SHEETS],
  [SHEET, "row", "s", "", ordinal, FORMATS],
  [SHEET, "c", "s", "", ordinal, FORMATS],
  [SHEET, "col", "style", "", ordinal, FORMATS],
  [STYLES, "xf", "fontId", "", String, list(element(STYLES, "font"))],
  [STYLES, "xf", "fillId", "", String, list(element(STYLES, "fill"))],
  [STYLES, "xf", "borderId", "", String, list(element(STYLES, "border"))],
  [
    STYLES,
    "xf",
    "numFmtId",
    "",
    (n) => String(200 + n),
    list(element(STYLES, "numFmt")),
  ],
  [STYLES, "cellStyle", "xfId", "", String, list(element(STYLES, "xf"))],
  [
    SHEET,
    'c t="s"',
    "v",
    "",
    String,
    list(element("xl/sharedStrings.xml", "si")),
  ],
  [SHEET, "c", "cm", "", ordinal, list(element(METADATA, "bk", '<rc t="1"'))],
  [SHEET, "c", "vm", "", ordinal, list(element(METADATA, "bk", '<rc t="2"'))],
  [
    METADATA,
    'rc t="2"',
    "v",
    "",
    String,
    list(element(METADATA, "bk", "<x:rvb")),
  ],
  [
    METADATA,
    "x:rvb",
    "i",
    "",
    String,
    list(element("xl/richData/rdrichvalue.xml", "rv")),
  ],
  [
    "xl/richData/rdrichvalue.xml",
    "rv",
    "s",
    "",
    String,
    list(element("xl/richData/rdrichvaluestructure.xml", "s")),
  ],
  [
    SHEET,
    'f t="shared" si="0"',
    "si",
    "",
    String,
    list(element(SHEET, "row", 'si="{n}"')),
  ],
  // Another day.
  [
    SHEET,
    'c t="d"',
    "v",
    "",
    (n) => new Date(Date.UTC(1950, 0, n)).toISOString().slice(0, 10),
    list(),
  ],
];

const isFormula = ({ name }: Spot) =>
  /^(?:f|definedName|calculatedColumnFormula)$/.test(name);

/** What a formula can name, whatever the one of the model says: how it does that, the list that has it, and how many it names. */
const NAMEABLE: ReadonlyArray<
  readonly [says: (n: number) => string, to: Entries, count?: number]
> = [
  [(n) => `Orders[Price_${String(n)}]`, COLUMNS],
  [(n) => `[${ordinal(n)}]Prices!A1`, LINKS],
  [(n) => `Second_${String(n)}!A1`, SHEETS, NAMED_WITH_PARTS],
  [(n) => `Orders_${String(n)}[Qty]`, TABLES, NAMED_WITH_PARTS],
  [called("Rate"), NAMES],
];

/** The smallest element around this one or around this value. A text is all of its own element. */
const around = (inner: Spot) =>
  ELEMENTS.filter(
    (one) => one !== inner && isIn(inner, one) && one.name !== inner.name,
  ).at(-1);

/** What can only be one of a few words, or has to be the area of its formula. */
const isOneOfFew = ({ name }: Spot, owner: Spot | undefined) =>
  name === "TargetMode" ||
  (owner?.name === "f" && (name === "t" || name === "ref")) ||
  (owner?.name === "c" &&
    (name === "t" || (name === "v" && / t="[be]"/.test(textOf(owner)))));

/** The ways in which copies can differ in this value. */
const waysOf = (value: Spot): ReadonlyArray<Different> => {
  const before = textOf(value);
  const owner = around(value);
  // What is filled in is different already.
  if (before.includes("{") || isOneOfFew(value, owner)) return [];
  if (isFormula(value))
    return NAMEABLE.map(([says, to, count = NAMED]) => ({
      value,
      // The entries just before this one, because the first copies have no others.
      text: (n) =>
        Array.from({ length: count }, (_, i) => says(Math.max(1, n - i))).join(
          "+",
        ),
      to,
    }));
  const meanings = MEANINGS.filter(
    ([part, name, called, word]) =>
      owner?.part === part &&
      value.name === called &&
      before.includes(word) &&
      new RegExp(`^<${name}(?=[ >/])`).test(textOf(owner)),
  );
  if (meanings.length === 0)
    return [{ value, text: (n: number) => before + String(n), to: list() }];
  return meanings.map(([, , , word, says, to]) => ({
    value,
    text: (n: number) =>
      word === "" ? says(n) : before.replace(word, () => says(n)),
    to,
  }));
};

/** Each element with nothing different, with each of its own values, and with all values in it. */
const ELEMENT_LISTS: ReadonlyArray<List> = ELEMENTS.flatMap((repeated) => {
  const inside = VALUES.filter((value) => isIn(value, repeated)).toSorted(
    (a, b) => a.from - b.from,
  );
  // A cell has only one formula and one value, so their texts belong to the cell.
  const own = inside.filter(
    (value) => around(value) === repeated || value.name === repeated.name,
  );
  const all = inside.flatMap((value) => waysOf(value).slice(0, 1));
  const one = own.flatMap((value) => waysOf(value).map((way) => [way]));
  return [[], ...one, ...(all.length > 1 ? [all] : [])].map((different) => ({
    element: repeated,
    different,
  }));
});

/** A name of the model, and a formula that finds it however many soft hyphens stand behind it. */
const LONG = [
  [TABLE, "name", "Qty{_n}", "[Qty]"],
  [TABLE, "displayName", "Orders", "SUM(Orders)"],
  [BOOK, "name", "Rate{_n}", "Rate"],
] as const;

/** Columns of a table that all name one thing, whose name gets longer with each of them. */
const LONG_LISTS: ReadonlyArray<List> = LONG.map(
  ([part, name, text, formula]) => {
    const find = (part: string, name: string, text: string) => {
      const found = VALUES.find(
        (one) =>
          one.part === part && one.name === name && textOf(one).includes(text),
      );
      if (!found) throw new Error(`No ${name} in ${part} says ${text}`);
      return found;
    };
    return {
      element: element(TABLE, "tableColumn", "Price"),
      different: [
        {
          value: find(TABLE, "calculatedColumnFormula", ""),
          text: () => formula,
          to: list(),
        },
      ],
      long: find(part, name, text),
    };
  },
);

export const LISTS = [...ELEMENT_LISTS, ...LONG_LISTS];

/** What grows with this list besides its own element. A sheet or a column that is copied is one more entry itself. */
const others = ({ element: repeated, different }: List) => {
  const all = new Set(different.map(({ to }) => to));
  if (repeated.name === "tableColumn") all.add(COLUMNS);
  return [...all].map((to) => ({
    ...to,
    elements: to.elements.filter(
      (one) =>
        !isIn(one, repeated) &&
        !isIn(repeated, one) &&
        !(
          one.name === repeated.name && /^(?:sheet|tableColumn)$/.test(one.name)
        ),
    ),
  }));
};

/** Whether each copy has parts of its own, which cost far more than an element. */
export const hasParts = (one: List) =>
  others(one).some(({ parts }) => parts.length > 0);

/** Whether its formulas name such copies, and are the ones that the package writes into new rows. It looks up nothing for the others. */
export const namesParts = ({ different }: List) =>
  different.some(
    ({ value, to }) =>
      value.name === "calculatedColumnFormula" && to.parts.length > 0,
  );

/** The workbook with an element that is there `times` times. */
export function grown(one: List, times: number): Buffer {
  const copies: Array<{ readonly after: Spot; readonly xml: string }> = [];
  const parts: Array<Part> = [];
  const repeat = (text: (n: number) => string) => {
    let out = "";
    for (let n = 1; n < times; n++) out += text(n);
    return out;
  };
  // The element itself, in pieces between the values that differ.
  const { from, to, part } = one.element;
  const xml = MODEL[part] ?? "";
  copies.push({
    after: one.element,
    xml: repeat((n) => {
      let [out, at] = ["", from];
      for (const { value, text } of one.different) {
        out += numbered(xml.slice(at, value.from), n) + text(n);
        at = value.to;
      }
      return out + numbered(xml.slice(at, to), n);
    }),
  });
  for (const { elements, parts: own, words, area } of others(one)) {
    const word = new RegExp(`(?:${words.join("|")})(?!\\w)`, "g");
    const copy = (text: string, n: number) => {
      if (words.length === 0) return numbered(text, n);
      const renamed = text
        .replaceAll("{_n}", "")
        .replace(word, (found) => `${found}_${String(n)}`);
      return numbered(
        area ? renamed.replaceAll("{table}", area(n)) : renamed,
        n,
      );
    };
    for (const after of elements)
      copies.push({ after, xml: repeat((n) => copy(textOf(after), n)) });
    for (const name of own)
      for (let n = 1; n < times; n++)
        parts.push({ name: copy(name, n), xml: copy(MODEL[name] ?? "", n) });
  }
  if (one.long)
    copies.push({ after: one.long, xml: "\u00ad".repeat(4 * times) });
  const first = Object.entries(MODEL).map(([name, whole]) => {
    let [out, at] = ["", 0];
    for (const { after, xml: more } of copies
      .filter(({ after: spot }) => spot.part === name)
      .toSorted((a, b) => a.after.to - b.after.to)) {
      out += numbered(whole.slice(at, after.to), 0) + more;
      at = after.to;
    }
    return { name, xml: out + numbered(whole.slice(at), 0) };
  });
  return writeZip(filled([...first, ...parts]));
}

export const nameOf = ({ element: repeated, different, long }: List) =>
  `${repeated.part} <${repeated.name}> at ${String(repeated.from)}, different ${different.map(({ value, text }) => `${value.name}=${text(1).slice(0, 40)}`).join(" ") || "in nothing"}${long ? `, with a long ${long.name} in ${long.part}` : ""}`;

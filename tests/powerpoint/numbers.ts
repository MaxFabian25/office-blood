/** What the file of a deck says about its slides and charts, before PowerPoint sees it. */
import { attribute, Deck, unescaped } from "../decks/rules.ts";
import { readZip, writeZip } from "../zip.ts";

export type Value = string | number | boolean | null;

/** The numbers or texts of one part of a series. */
export interface Block {
  /** The cells that they come from, or nothing when the file names none that this program can read. */
  readonly at: { readonly sheet: string; readonly area: string } | null;
  /** What the file says that the chart shows. */
  readonly shown: ReadonlyArray<Value>;
}

/** Nothing stands for a part that the series doesn't have, for which PowerPoint shows something of its own. */
export interface Series {
  readonly name: Block | null;
  readonly categories: Block | null;
  readonly values: Block | null;
}

export interface Chart {
  /** From 1, in the order of the deck. */
  readonly slide: number;
  /** From 1, from back to front on its slide. */
  readonly nth: number;
  readonly workbook: "inside" | "outside" | "none";
  readonly series: ReadonlyArray<Series>;
}

export interface Content {
  readonly slides: number;
  readonly macros: boolean;
  readonly charts: ReadonlyArray<Chart>;
}

/** The first element with one of some names, whatever its prefix, without its own tags. */
const inside = (xml: string, ...names: ReadonlyArray<string>) =>
  new RegExp(
    `<((?:[\\w.-]+:)?(?:${names.join("|")}))(?:\\s[^>]*)?>([\\s\\S]*?)</\\1>`,
  ).exec(xml)?.[2];

const block = (xml: string | undefined): Block | null => {
  if (xml === undefined) return null;
  const isNumber = /<(?:[\w.-]+:)?num(?:Ref|Lit)\b/.test(xml);
  const own = inside(xml, "v");
  if (!/<(?:[\w.-]+:)?pt\b/.test(xml) && own !== undefined)
    return { at: null, shown: [unescaped(own)] };
  const count = /<(?:[\w.-]+:)?ptCount\s[^>]*>/.exec(xml);
  const shown: Array<Value> = Array.from(
    { length: count === null ? 0 : Number(attribute(count[0], "val")) },
    () => null,
  );
  for (const [, tag = "", body = ""] of xml.matchAll(
    /<(?:[\w.-]+:)?pt(\s[^>]*)>([\s\S]*?)<\/(?:[\w.-]+:)?pt>/g,
  )) {
    const text = unescaped(inside(body, "v") ?? "");
    shown[Number(attribute(tag, "idx"))] = isNumber ? Number(text) : text;
  }
  const cells =
    /^(?:'((?:[^']|'')+)'|([^'!(),[\]]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/.exec(
      unescaped(inside(xml, "f") ?? ""),
    );
  return {
    at:
      cells === null || xml.includes("multiLvl")
        ? null
        : {
            sheet: (cells[1] ?? cells[2] ?? "").replaceAll("''", "'"),
            area: cells[3] ?? "",
          },
    shown,
  };
};

function seriesOf(xml: string): ReadonlyArray<Series> {
  return [
    ...xml.matchAll(
      /<((?:[\w.-]+:)?ser)>([\s\S]*?<(?:[\w.-]+:)?order(\s[^>]*?)\/>([\s\S]*?))<\/\1>/g,
    ),
  ]
    .map(([, , , order = "", rest = ""]) => ({
      order: Number(attribute(order, "val")),
      // The name stands first. A label further down can have a text too.
      name: /^\s*<(?:[\w.-]+:)?tx>/.test(rest)
        ? block(inside(rest, "tx"))
        : null,
      categories: block(inside(rest, "cat", "xVal")),
      values: block(inside(rest, "val", "yVal")),
    }))
    .toSorted((a, b) => a.order - b.order)
    .map(({ name, categories, values }) => ({ name, categories, values }));
}

/** The relation that a tag names, whatever its prefix is and however its value is quoted. */
const relationOf = (tag: string | undefined) => {
  const found = /\s[\w.-]+:id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(tag ?? "");
  return unescaped(found?.[1] ?? found?.[2] ?? "");
};

export function contentOf(file: Buffer): Content {
  const deck = new Deck(file);
  const slides = deck.slides();
  if (slides.length === 0) throw new Error("The file has no slides.");
  return {
    slides: slides.length,
    macros: [...deck.parts.keys()].some((name) =>
      name.endsWith("vbaproject.bin"),
    ),
    charts: slides.flatMap(({ part }, i) => {
      // An old program reads the other half of such a choice, and PowerPoint doesn't.
      const xml = deck
        .text(part)
        .replace(/<((?:[\w.-]+:)?Fallback)\b[\s\S]*?<\/\1>/g, "");
      const charts = deck
        .relations(part)
        .filter(({ kind }) => kind === "chart");
      return [...xml.matchAll(/<(?:[\w.-]+:)?chart\s[^>]*>/g)]
        .flatMap(
          ([tag]) => charts.find(({ id }) => id === relationOf(tag)) ?? [],
        )
        .map(({ to }, k) => {
          const chart = deck.text(to);
          const data = /<(?:[\w.-]+:)?externalData\s[^>]*>/.exec(chart)?.[0];
          const book = deck
            .relations(to)
            .find(({ id }) => id === relationOf(data));
          return {
            slide: i + 1,
            nth: k + 1,
            workbook:
              book === undefined
                ? "none"
                : book.to === ""
                  ? "outside"
                  : "inside",
            series: seriesOf(chart),
          };
        });
    }),
  };
}

/** The same deck with half of its first slide, which PowerPoint can't open without a repair. */
export function damaged(file: Buffer): Buffer {
  const slide = new Deck(file).slides()[0]?.part ?? "";
  return writeZip(
    readZip(file).map((entry) => {
      const data = entry.bytes();
      const is_slide = entry.name.replace(/^\//, "").toLowerCase() === slide;
      return {
        name: entry.name,
        data: is_slide ? data.subarray(0, data.length / 2) : data,
      };
    }),
  );
}

const plain = (value: Value | undefined) =>
  value === undefined || value === "" ? null : value;

export function isSame(a: Value | undefined, b: Value | undefined): boolean {
  const [x, y] = [plain(a), plain(b)];
  if (x === null || y === null) return x === y;
  // TRUE in a cell isn't 1, and a chart shows it in another way.
  if (typeof x === "boolean" || typeof y === "boolean")
    return (
      typeof x !== "number" &&
      typeof y !== "number" &&
      String(x).toUpperCase() === String(y).toUpperCase()
    );
  const [m, n] = [Number(x), Number(y)];
  // A file can hold a number with fewer digits than Excel has.
  if (!Number.isNaN(m) && !Number.isNaN(n))
    return Math.abs(m - n) <= 1e-9 * Math.max(Math.abs(m), Math.abs(n));
  return x === y;
}

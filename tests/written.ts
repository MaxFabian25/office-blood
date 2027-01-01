/**
 * Random new workbooks, and what has to be in each of them. The tests, real Excel and the Open XML SDK look at the same ones, so
 * what is expected stands here and in no program that reads them.
 */
import * as path from "node:path";
import { Schema } from "effect";
import { run } from "./checks.ts";
import { dice } from "./dice.ts";

// ---- What `checks write` takes, as `checks/src/write.blood` explains it

export interface Style {
  readonly format: string;
  readonly font: string;
  readonly half_points: number;
  readonly bold: string;
  readonly italic: string;
  readonly color: string;
  readonly fill: string;
  readonly line: string;
  readonly horizontal: string;
  readonly vertical: string;
  readonly wrap: string;
}
export interface Step {
  readonly kind: string;
  readonly sheet: string;
  readonly place: string;
  readonly text: string;
  readonly cells: ReadonlyArray<string>;
  readonly styles: ReadonlyArray<number>;
}
export interface Job {
  readonly stored: boolean;
  readonly styles: ReadonlyArray<Style>;
  readonly steps: ReadonlyArray<Step>;
}

const Done = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Struct({
      refused: Schema.String,
      steps: Schema.Array(Schema.String),
      /** The time of the processor. */
      milliseconds: Schema.Finite,
    }),
  ),
  { onExcessProperty: "error" },
);

/** Writes the workbooks into a folder as `0`, `1` and so on, and says why a step or a workbook was refused. */
export async function writeAll(folder: string, jobs: ReadonlyArray<Job>) {
  const list = path.join(folder, "jobs.json");
  await Bun.write(list, JSON.stringify({ jobs }));
  const { code, out, err } = await run("write", folder, list);
  const lines = out.split("\n").filter(Boolean);
  if (code !== 0 || lines.length !== jobs.length)
    throw new Error(
      `checks write ended with ${String(code)} at ${String(lines.length)}: ${err}`,
    );
  return lines.map((line) => Done(line));
}

// ---- What has to be in a workbook

interface Area {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}
export interface Cell {
  readonly row: number;
  readonly column: number;
  /** With the sign of its kind in front, or nothing for one that only looks like something. */
  readonly content: string;
  readonly style: Style;
}
export interface Link {
  readonly place: string;
  readonly address: string;
  readonly inside: string;
  readonly tip: string;
}
export interface Sheet {
  readonly name: string;
  readonly widths: ReadonlyArray<string>;
  /** The styles of the columns, which are those of the cells that aren't written. */
  readonly styles: ReadonlyArray<Style>;
  readonly freeze: string;
  readonly cells: ReadonlyArray<Cell>;
  readonly merges: ReadonlyArray<string>;
  readonly links: ReadonlyArray<Link>;
}
export interface Table {
  readonly name: string;
  readonly sheet: string;
  readonly area: Area;
  readonly columns: ReadonlyArray<string>;
}
export interface Expected {
  readonly job: Job;
  /** The code of the refusal of each step, or nothing. */
  readonly answers: ReadonlyArray<string>;
  /** The code of the refusal of the whole, or nothing. */
  readonly refused: string;
  readonly sheets: ReadonlyArray<Sheet>;
  readonly tables: ReadonlyArray<Table>;
}

const letters = (column: number): string =>
  (column > 25 ? letters(Math.floor(column / 26) - 1) : "") +
  String.fromCharCode(65 + (column % 26));
export const placeOf = (row: number, column: number) =>
  `${letters(column)}${String(row + 1)}`;
export const areaOf = ({ top, left, bottom, right }: Area) =>
  `${placeOf(top, left)}:${placeOf(bottom, right)}`;
const meets = (a: Area, b: Area) =>
  a.top <= b.bottom &&
  b.top <= a.bottom &&
  a.left <= b.right &&
  b.left <= a.right;

const PLAIN: Style = {
  format: "",
  font: "",
  half_points: 0,
  bold: "",
  italic: "",
  color: "",
  fill: "",
  line: "",
  horizontal: "",
  vertical: "",
  wrap: "",
};
/** What one style names goes on top of the other. */
const over = (below: Style, above: Style): Style => ({
  ...below,
  ...Object.fromEntries(
    Object.entries(above).filter(([, value]) => value !== "" && value !== 0),
  ),
});
export const showsDate = (format: string) => /[ymdhs]/.test(format);

/** The rules of the writer, said a second time: where a cell can be written, and what a refused step leaves. */
class Page {
  /** The first cell that is free, counted row by row, and the row for the next one of `row`. */
  free = 0;
  next = 0;
  readonly cells: Array<Cell> = [];
  readonly merges: Array<Area> = [];
  readonly links: Array<Link> = [];
  readonly name: string;
  readonly widths: ReadonlyArray<string>;
  readonly styles: ReadonlyArray<Style>;
  readonly freeze: string;
  constructor(
    name: string,
    widths: ReadonlyArray<string>,
    styles: ReadonlyArray<Style>,
    freeze: string,
  ) {
    this.name = name;
    this.widths = widths;
    this.styles = styles;
    this.freeze = freeze;
  }

  /** Why nothing can be written from a cell on, or nothing. */
  late(row: number, left: number) {
    const at = row * 16_384 + left;
    if (at >= this.free) return "";
    return at + 1 === this.free ? "TWICE" : "OUT_OF_ORDER";
  }

  /** Writes some cells of a row, or none of them and says why. */
  write(
    row: number,
    left: number,
    contents: ReadonlyArray<string>,
    looks: ReadonlyArray<Style>,
  ) {
    const late = this.late(row, left);
    if (late !== "") return late;
    const out: Array<Cell> = [];
    for (const [i, content] of contents.entries()) {
      const [column, look = PLAIN] = [left + i, looks[i]];
      if (content === "" && look === PLAIN) continue;
      const hidden = this.merges.some(
        (area) =>
          meets(area, { top: row, left: column, bottom: row, right: column }) &&
          (area.top !== row || area.left !== column),
      );
      if (content !== "" && hidden) return "INSIDE_MERGE";
      if (BAD.has(content)) return BAD.get(content) ?? "";
      let style = over(this.styles[column] ?? PLAIN, look);
      if (content.startsWith("@") && !showsDate(style.format))
        style = {
          ...style,
          format: content.endsWith(" 0 0 0 0")
            ? "yyyy-mm-dd"
            : "yyyy-mm-dd hh:mm:ss",
        };
      out.push({ row, column, content, style });
    }
    this.cells.push(...out);
    const last = out.at(-1);
    if (last !== undefined) this.free = row * 16_384 + last.column + 1;
    return "";
  }
}

// ---- What is made up

const words = (text: string) => text.split("¦");
const NAMES = words(
  "Data¦My sheet¦It's¦é & <b>¦_x0041_¦A1¦R1C1¦2026¦😀¦Straße¦a,b;c¦x¦TRUE¦数据",
);
const TABLES = words(
  "Orders¦Prices_2¦_a¦Größe¦a.b¦数据¦Lager\\2¦Sum¦Q1x¦LET¦N¦a?¦x·¦a…¦R1.A¦XFE1¦é",
);
/** What Excel would repair in a file. */
const BAD_TABLES = words("R1¦c¦xfd1¦true¦_xlTable¦a b¦1a¦.a¦A$¦");
const COLUMNS = words(
  'Item¦Pieces¦Two words¦[x]¦a\'b¦#¦_x0041_¦<é> & "q"¦two\nlines¦a\ttab¦a\rreturn¦ a ¦@¦=1+1¦2026¦😀¦A1¦-',
);
const TEXTS = words(
  "Oslo¦Oslo¦Bergen¦ a ¦two\nlines¦_x0041_¦_x005F_¦<b>&amp;</b>¦]]>¦\u0001¦\t¦=1+1¦'x¦é😀¦0123¦TRUE¦#N/A¦¦\u2028",
);
const NUMBERS = words(
  "0¦1¦-1¦42¦0.1¦0.30000000000000004¦-2.5¦1e+300¦1.7976931348623157e+308¦1e-300¦123456789012345680000¦0.12345678901234568",
);
const FORMULAS = words(
  'A1*2¦SUM(A1:B9)¦IF(A1<2,"é","<b>")¦XLOOKUP(1,A2:A3,B2:B3)¦Z99&" x"¦-A1%',
);
const DATES = words(
  "2026 12 24 0 0 0 0¦2026 12 24 18 30 0 0¦1900 1 1 0 0 0 0¦1900 3 1 6 0 0 0¦9999 12 31 23 59 59 0¦2000 2 29 1 2 3 4",
);
const ERRORS = words("#N/A¦#DIV/0!¦#VALUE!¦#REF!¦#NAME?¦#NUM!¦#NULL!");
/** Contents that Excel can't read or doesn't take, and the codes of their refusals. */
const BAD = new Map([
  ["=SUM(", "BAD_FORMULA"],
  ["=Nowhere!A1", "BAD_FORMULA"],
  [`'${"x".repeat(32_768)}`, "TEXT_TOO_LONG"],
]);
const FORMATS = words('¦¦0.00¦#,##0.00 "kr"¦yyyy-mm-dd¦hh:mm¦@¦0%');
const FONTS = words("¦¦¦Georgia¦Arial¦A & B");
const COLORS = words("¦¦¦c00000¦1f4e79¦ffffff¦000000");
const LINES = words("¦¦¦none¦thin¦medium¦thick¦double");
const ADDRESSES = words(
  'https://example.com/?a=1&b=2¦mailto:a@example.com?subject=x y¦other file.xlsx¦https://example.com/é"<b>#x¦https://example.com/#Data!A1',
);

/** A random workbook, and what has to be in it. The same seed gives the same one. */
export function made(seed: number): Expected {
  const roll = dice(seed);
  const pick = <A>(all: ReadonlyArray<A>): A => {
    const one = all[roll(all.length)];
    if (one === undefined) throw new Error("There is nothing to pick from.");
    return one;
  };
  const some = <A>(most: number, make: (i: number) => A) =>
    Array.from({ length: roll(most + 1) }, (_, i) => make(i));

  const styles = some(8, () => ({
    format: pick(FORMATS),
    font: pick(FONTS),
    half_points: pick([0, 0, 0, 2, 17, 22, 40, 819]),
    bold: pick(["", "", "yes", "no"]),
    italic: pick(["", "", "yes", "no"]),
    color: pick(COLORS),
    fill: pick(COLORS),
    line: pick(LINES),
    horizontal: pick(["", "", "left", "center", "right"]),
    vertical: pick(["", "", "top", "center", "bottom"]),
    wrap: pick(["", "", "yes", "no"]),
  }));
  const style = () => (roll(3) === 0 ? roll(styles.length + 1) - 1 : -1);
  const lookOf = (id: number) => styles[id] ?? PLAIN;

  const [steps, answers]: [Array<Step>, Array<string>] = [[], []];
  const pages: Array<Page> = [];
  const tables: Array<Table & { page: Page; next: number }> = [];
  const step = (kind: string, answer: string, rest: Partial<Step>) => {
    steps.push({
      kind,
      sheet: "",
      place: "",
      text: "",
      cells: [],
      styles: [],
      ...rest,
    });
    answers.push(answer);
  };
  /** A formula with a column of any table, or with a cell in the new row of this one. */
  const naming = (own: Table | undefined): string => {
    const table = own !== undefined && roll(2) === 0 ? own : pick(tables);
    const column = pick(table.columns).replaceAll(/['[\]#@]/g, "'$&");
    return table === own
      ? `=${table.name}[[#This Row],[${column}]]&""`
      : `=COUNTA(${table.name}[${column}])`;
  };
  const content = (own?: Table): string => {
    switch (roll(13)) {
      case 12:
        return tables.length > 0 ? naming(own) : `=${pick(FORMULAS)}`;
      case 0:
        return "";
      case 1:
      case 2:
      case 3:
        return `'${pick(TEXTS)}`;
      case 4:
        return `=${pick(FORMULAS)}`;
      case 5:
        return `='${pick(pages).name.replaceAll("'", "''")}'!B2+1`;
      case 6:
        return `@${pick(DATES)}`;
      case 7:
        return `!${pick(ERRORS)}`;
      case 8:
        return `?${String(roll(2))}`;
      case 9:
        return roll(8) === 0 ? pick([...BAD.keys()]) : "~SEQUENCE(1)";
      default:
        return `#${pick(NUMBERS)}`;
    }
  };
  const looksOf = (count: number) => {
    const ids = pick([
      [],
      [roll(styles.length + 1) - 1],
      Array.from({ length: count }, style),
    ]);
    // One is for the whole row, and none of them is the same as nothing.
    const all =
      ids.length === 1
        ? Array.from({ length: count }, () => ids[0] ?? -1)
        : ids;
    return { ids, looks: all.map(lookOf) };
  };

  const addSheet = () => {
    const name = pick(NAMES);
    const cells = some(6, () => pick(["", "", "1", "9", "20", "255"]));
    const ids = cells.map(style);
    const place = pick(["", "", "A1", "A2", "B1", "C4"]);
    const taken = pages.some((page) => page.name === name);
    if (!taken) pages.push(new Page(name, cells, ids.map(lookOf), place));
    step("sheet", taken ? "SHEET_EXISTS" : "", {
      sheet: name,
      place,
      cells,
      styles: ids,
    });
  };
  addSheet();
  while (roll(3) > 0) addSheet();

  for (let i = 5 + roll(30); i > 0; i--) {
    const page = pick(pages);
    const sheet = page.name;
    switch (roll(12)) {
      case 0: {
        const [top, left] = [page.next + roll(3), roll(5)];
        const area = {
          top,
          left,
          bottom: top + roll(4),
          right: left + roll(4),
        };
        // Two areas on the same cells refuse the whole workbook, which is seldom enough to see the others.
        if (page.merges.some((other) => meets(other, area)) && roll(8) > 0)
          break;
        const [one, second] = [
          area.top === area.bottom && area.left === area.right,
          area.right > area.left
            ? top * 16_384 + left + 1
            : (top + 1) * 16_384 + left,
        ];
        const answer = one || second >= page.free ? "" : "OUT_OF_ORDER";
        if (answer === "" && !one) page.merges.push(area);
        step("merge", answer, { sheet, place: areaOf(area) });
        break;
      }
      case 1: {
        const place = placeOf(roll(30), roll(6));
        const [outside, tip] = [roll(3) > 0, pick(["", "", "A tip\n<b>"])];
        const [to, cell] = [pick(pages), placeOf(roll(9), roll(9))];
        const address = outside ? pick(ADDRESSES) : "";
        const twice = page.links.some((link) => link.place === place);
        if (!twice)
          page.links.push({
            place,
            address,
            inside: outside ? "" : `${to.name}!${cell}`,
            tip,
          });
        step("link", twice ? "TWICE" : "", {
          sheet,
          place,
          text: address,
          cells: [tip, to.name, cell],
        });
        break;
      }
      case 2: {
        // Seldom one that starts in the last row that there is, and then some meet the table that ends there.
        const [top, left] = [
          Math.max(0, page.next - (roll(4) === 0 ? 1 : 0)) + roll(2),
          roll(5),
        ];
        const columns = [...new Set(some(4, () => pick(COLUMNS)))];
        const name = pick(roll(12) === 0 ? BAD_TABLES : TABLES);
        const right = left + columns.length - 1;
        const area = { top, left, bottom: top + 1, right };
        const refusal = () => {
          if (BAD_TABLES.includes(name)) return "BAD_NAME";
          if (tables.some((table) => table.name === name))
            return "TABLE_EXISTS";
          if (columns.length === 0) return "BAD_NAME";
          const late = page.late(top, left);
          if (late !== "") return late;
          const others = tables.filter((table) => table.page === page);
          return others.some((other) => meets(other.area, area))
            ? "OVERLAPS"
            : "";
        };
        const headers = columns.map((column) => `'${column}`);
        const answer = refusal() || page.write(top, left, headers, []);
        if (answer === "") {
          tables.push({ name, sheet, area, columns, page, next: top + 1 });
          page.next = Math.max(page.next, top + 2);
        }
        step("table", answer, {
          sheet,
          place: placeOf(top, left),
          text: name,
          cells: columns,
        });
        break;
      }
      case 3:
      case 4:
      case 5: {
        if (tables.length === 0) break;
        const at = roll(tables.length);
        const table = tables[at];
        if (table === undefined) break;
        const cells = some(table.columns.length, () => content(table));
        const { ids, looks } = looksOf(cells.length);
        const answer = table.page.write(
          table.next,
          table.area.left,
          cells,
          looks,
        );
        if (answer === "") {
          tables[at] = {
            ...table,
            area: {
              ...table.area,
              bottom: Math.max(table.area.bottom, table.next),
            },
            next: table.next + 1,
          };
          table.page.next = Math.max(table.page.next, table.next + 1);
        }
        step("append", answer, { text: table.name, cells, styles: ids });
        break;
      }
      case 6:
      case 7: {
        const [row, column] = [Math.max(0, page.next - 1) + roll(3), roll(8)];
        const [one, id] = [content(), style()];
        const answer = page.write(row, column, [one], [lookOf(id)]);
        if (answer === "") page.next = Math.max(page.next, row + 1);
        step("cell", answer, {
          sheet,
          place: placeOf(row, column),
          cells: [one],
          styles: [id],
        });
        break;
      }
      default: {
        const cells = some(7, () => content());
        const { ids, looks } = looksOf(cells.length);
        const answer = page.write(page.next, 0, cells, looks);
        if (answer === "") page.next += 1;
        step("row", answer, { sheet, cells, styles: ids });
      }
    }
  }

  const areas = pages.flatMap((page) => {
    const own = tables.filter((table) => table.page === page);
    return own.flatMap((table) =>
      page.merges.map((area) => meets(table.area, area)),
    );
  });
  const merges = pages.flatMap(({ merges }) =>
    merges.flatMap((area, i) =>
      merges.slice(i + 1).map((other) => meets(area, other)),
    ),
  );
  return {
    job: { stored: roll(4) === 0, styles, steps },
    answers,
    refused: areas.includes(true) || merges.includes(true) ? "OVERLAPS" : "",
    sheets: pages.map(
      ({ name, widths, styles, freeze, cells, merges, links }) => ({
        name,
        widths,
        styles,
        freeze,
        cells,
        merges: merges.map((area) => areaOf(area)),
        links,
      }),
    ),
    tables: tables.map(({ name, sheet, area, columns }) => ({
      name,
      sheet,
      area,
      columns,
    })),
  };
}

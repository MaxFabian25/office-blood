/** What Excel showed for the public files, in a form that `xlsx-blood` can be compared with. */
import { createHash } from "node:crypto";
import { plain } from "../book.ts";
import type { Answer } from "../book.ts";
import type { Seen } from "./excel.ts";

export interface Digest {
  readonly count: number;
  readonly sha256: string;
}

export interface Recorded {
  /** How Excel opened the file: \`normal\`, or what it had to do instead. */
  readonly load: string;
  /** The sheets that were too large to ask for, by their place among the worksheets. */
  readonly skipped: ReadonlyArray<number>;
  readonly values: Digest;
  readonly formulas: Digest;
}

/** One line for each cell with a value, and for each with a formula. */
export interface Lines {
  readonly values: ReadonlyArray<string>;
  readonly formulas: ReadonlyArray<string>;
}

export const digest = (lines: ReadonlyArray<string>): Digest => ({
  count: lines.length,
  sha256: createHash("sha256").update(lines.join("\n")).digest("hex"),
});

/** The numbers that Excel gives a program for its errors. */
const ERRORS = new Map([
  [2000, "#NULL!"],
  [2007, "#DIV/0!"],
  [2015, "#VALUE!"],
  [2023, "#REF!"],
  [2029, "#NAME?"],
  [2036, "#NUM!"],
  [2042, "#N/A"],
  [2043, "#GETTING_DATA"],
  [2045, "#SPILL!"],
  [2046, "#CONNECT!"],
  [2047, "#BLOCKED!"],
  [2048, "#UNKNOWN!"],
  [2049, "#FIELD!"],
  [2050, "#CALC!"],
  [2051, "#BUSY!"],
]);

const line = (...parts: ReadonlyArray<string | number>) =>
  JSON.stringify(parts);

/** Excel takes -0 as 0. */
const numeral = (n: number) => String(n + 0);

/**
 * Excel shows the folder of a workbook that isn't open, such as `'C:\Reports\[Prices.xlsx]Data'!A1`. It shows
 * `[Prices.xlsx]Data!A1` while it is open, and so does this package. The name of a workbook alone
 * keeps its quotes when it starts with a digit.
 */
export const withoutFolders = (formula: string) =>
  formula.replaceAll(
    /'[A-Z]:\\(?:[^'[\]\\]*\\)*((?:\[[^'\]]*\])?[^'\\]*)'!/g,
    (_, name: string) =>
      /^(?!\d)[\w.[\]]+$/.test(name) ? `${name}!` : `'${name}'!`,
  );

const inOrder = (
  rows: Array<readonly [sheet: number, row: number, column: number, string]>,
) =>
  rows
    .toSorted((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2])
    .map(([, , , text]) => text);

const shownBy = {
  none: () => "",
  number: (value: unknown) => numeral(Number(value)),
  error: (value: unknown) => ERRORS.get(Number(value)) ?? String(value),
  bool: String,
  text: String,
};

type Row = readonly [number, number, number, string];

export function linesOfExcel(
  seen: Seen,
): Lines & { readonly skipped: ReadonlyArray<number> } {
  const skipped = (seen.sheets ?? []).flatMap(({ name }, i) =>
    seen.skipped?.includes(name) === true ? [i] : [],
  );
  const values: Array<Row> = [];
  const formulas: Array<Row> = [];
  for (const [sheet, row, column, type, value, formula] of seen.cells ?? []) {
    const shown = shownBy[type](value);
    // An empty text and no text look the same in Excel.
    if (type !== "none" && !(type === "text" && value === ""))
      values.push([sheet, row, column, line(sheet, row, column, type, shown)]);
    // Excel gives a text such as "=1+1" as if it were a formula.
    if (formula !== null && !(type === "text" && value === `=${formula}`))
      formulas.push([
        sheet,
        row,
        column,
        line(sheet, row, column, withoutFolders(formula)),
      ]);
  }
  return { values: inOrder(values), formulas: inOrder(formulas), skipped };
}

const KINDS = new Map([
  ["n", "number"],
  ["d", "number"],
  ["s", "text"],
  ["b", "bool"],
  ["e", "error"],
  ["w", "error"],
]);

const view = new DataView(new ArrayBuffer(8));
const fromBits = (bits: string) => {
  view.setBigUint64(0, BigInt(bits));
  return view.getFloat64(0);
};

const readBy = new Map([
  ["number", (field: string) => numeral(fromBits(field))],
  ["bool", (field: string) => String(field === "1")],
  ["error", plain],
  ["text", plain],
]);

const columnOf = (letters: string) =>
  Array.from(letters).reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;

/** The rows and columns of an area such as `B2:C9`, counted from 0. */
function areaOf(text: string) {
  const [, a = "", b = "1", c = a, d = b] =
    /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(text) ?? [];
  return {
    top: Number(b) - 1,
    left: columnOf(a),
    bottom: Number(d) - 1,
    right: columnOf(c),
  };
}

/** The lines of `checks book`, as Excel gives them. */
export function linesOfOurs(
  answer: Answer,
  skipped: ReadonlyArray<number>,
): Lines {
  const values: Array<Row> = [];
  const formulas: Array<Row> = [];
  let sheet = -1;
  for (const text of answer.lines) {
    const [what = "", a = "", b = "", c = "", d = ""] = text.split("\t");
    if (what === "S") sheet += 1;
    if ((what !== "C" && what !== "F") || skipped.includes(sheet)) continue;
    const [row, column] = [Number(a), Number(b)];
    if (what === "C") {
      const kind = KINDS.get(c) ?? c;
      const value = readBy.get(kind)?.(d) ?? "";
      if (kind !== "text" || value !== "")
        values.push([
          sheet,
          row,
          column,
          line(sheet, row, column, kind, value),
        ]);
      continue;
    }
    // Every cell of an old array formula and of a what-if table shows the formula, and only the first of a spilled one.
    const [fills = "", area = ""] = d.split(" ");
    const { top, left, bottom, right } =
      fills === "fixed" || fills === "what-if"
        ? areaOf(area)
        : { top: row, left: column, bottom: row, right: column };
    for (let r = top; r <= bottom; r += 1)
      for (let k = left; k <= right; k += 1)
        formulas.push([sheet, r, k, line(sheet, r, k, plain(c))]);
  }
  return { values: inOrder(values), formulas: inOrder(formulas) };
}

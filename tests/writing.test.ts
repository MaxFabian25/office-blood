/**
 * Twice as many of anything in a new workbook may take twice as long, and never four times. Each list below has thousands of one thing
 * that a program can write, together with what looks for it, and `growth.ts` says how they are measured. `ONLY=links` tries the lists
 * with that word in their name, and `SHOW=1` prints what each one took.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { FEW_MILLISECONDS, wrongWith } from "./growth.ts";
import { areaOf, placeOf, writeAll } from "./written.ts";
import type { Step, Style } from "./written.ts";

const TIMES = 16_000;
/** So many cells stand in a row of those that need many places. */
const WIDTH = 8000;

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

// ---- What a list is made of

const step = (kind: string, rest: Partial<Step>): Step => ({
  kind,
  sheet: "Data",
  place: "",
  text: "",
  cells: [],
  styles: [],
  ...rest,
});
const sheet = (name = "Data") => step("sheet", { sheet: name });
const row = (cells: ReadonlyArray<string>, rest: Partial<Step> = {}) =>
  step("row", { cells, ...rest });
const cell = (place: string, content = "#1", rest: Partial<Step> = {}) =>
  step("cell", { place, cells: [content], ...rest });
const table = (place: string, text: string, cells: ReadonlyArray<string>) =>
  step("table", { place, text, cells });
const append = (text: string, cells: ReadonlyArray<string>) =>
  step("append", { text, cells });
const merge = (top: number, left: number, bottom: number, right: number) =>
  step("merge", { place: areaOf({ top, left, bottom, right }) });
const link = (place: string, text: string, cells = ["", "", ""]) =>
  step("link", { place, text, cells });
const style = (rest: Partial<Style>): Style => ({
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
  ...rest,
});
const many = <A>(n: number, make: (i: number) => A) =>
  Array.from({ length: Math.ceil(n) }, (_, i) => make(i));
/** The place of cell `i` of those that fill one row after the other. */
const spread = (i: number, height = 1): [number, number] => [
  Math.floor(i / WIDTH) * height,
  i % WIDTH,
];
const hex = (i: number) => i.toString(16).padStart(6, "0");

interface Made {
  readonly styles?: ReadonlyArray<Style>;
  readonly steps: ReadonlyArray<Step>;
  /** The code with which at least half of so many steps are refused. */
  readonly refuses?: string;
}
const LISTS: Readonly<Record<string, (n: number) => Made>> = {
  sheets: (n) => ({ steps: many(n, (i) => sheet(`S_${String(i)}`)) }),
  "sheets that get their rows in turns": (n) => ({
    steps: [
      ...many(n / 2, (i) => sheet(`S_${String(i)}`)),
      ...many(n, (i) =>
        row(["'a", "#1"], { sheet: `S_${String(i % (n / 2))}` }),
      ),
    ],
  }),
  "formulas that name each sheet": (n) => ({
    steps: [
      ...many(n, (i) => sheet(`S_${String(i)}`)),
      ...many(n, (i) =>
        row([`=S_${String(i)}!A1+S_${String(n - 1)}!A1`], {
          sheet: "S_0",
        }),
      ),
    ],
  }),
  "columns with a width and a style": (n) => ({
    styles: many(200, (i) => style({ half_points: 2 + i })),
    steps: [
      step("sheet", {
        cells: many(n, (i) => String(1 + (i % 255))),
        styles: many(n, (i) => i % 200),
      }),
      row(many(n, () => "#1")),
    ],
  }),
  "styles of cells on top of those of columns": (n) => ({
    styles: [
      ...many(125, (i) => style({ format: `0.0"${String(i)}"` })),
      ...many(n / 125, (i) => style({ half_points: 2 + i })),
    ],
    steps: [
      step("sheet", {
        cells: many(125, () => ""),
        styles: many(125, (i) => i),
      }),
      ...many(n / 125, (i) =>
        row(
          many(125, () => "#1"),
          { styles: [125 + i] },
        ),
      ),
    ],
  }),
  styles: (n) => ({
    styles: many(n, (i) =>
      style({ half_points: 2 + (i % 400), fill: hex(Math.floor(i / 400)) }),
    ),
    steps: [sheet(), ...many(n, (i) => row(["#1"], { styles: [i] }))],
  }),
  "the same style": (n) => ({
    styles: many(n, () => style({ bold: "yes", font: "Georgia" })),
    steps: [sheet(), ...many(n, (i) => row(["#1"], { styles: [i] }))],
  }),
  rows: (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) =>
        row([
          `#${String(i)}`,
          "'Oslo",
          "?1",
          "!#N/A",
          "@2026 12 24 18 30 0 0",
          `=SUM(A1:A${String(i + 1)})`,
          "",
          "#0.1",
        ]),
      ),
    ],
  }),
  "cells one by one": (n) => ({
    steps: [sheet(), ...many(n, (i) => cell(placeOf(...spread(i))))],
  }),
  texts: (n) => ({
    steps: [sheet(), ...many(n, (i) => row([`'text ${String(i)}`]))],
  }),
  "formulas that fill cells": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => row([`~SORT(XFD${String(i + 1)}:XFD1048576)`])),
    ],
  }),
  "merged areas below each other": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => merge(i, 0, i, 1)),
      ...many(n, () => row(["#1", "", "#2"])),
    ],
  }),
  "merged areas from the last one to the first": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => merge(n - i, 0, n - i, 1)),
      ...many(n, () => row(["#1", "", "#2"])),
    ],
  }),
  "merged areas in turns with rows": (n) => ({
    steps: [
      sheet(),
      ...many(n / 2, (i) => [
        merge(2 * i, 0, 2 * i + 1, 3),
        row(["#1"]),
        row([]),
      ]).flat(),
    ],
  }),
  "merged areas beside each other": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => {
        const [top, left] = spread(i, 100);
        return merge(top, 2 * left, top + 99, 2 * left + 1);
      }),
      ...many(n, (i) => {
        const [top, left] = spread(i, 100);
        return cell(placeOf(top, 2 * left));
      }),
    ],
  }),
  "merged areas as wide as the sheet": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => merge(i, 0, i, 16_383)),
      ...many(n, () => row(["'a title"])),
      table(placeOf(n + 1, 0), "T", ["c"]),
    ],
  }),
  "merged areas that miss the edges of the sheet": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => merge(i, 1, i, 16_382)),
      ...many(n, () => row(["#1", "'a title"])),
    ],
  }),
  "values that a merged area hides": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => merge(i, 0, i, 1)),
      ...many(n, (i) => cell(`B${String(n - i)}`)),
    ],
    refuses: "INSIDE_MERGE",
  }),
  "tables below each other": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => [
        table(placeOf(4 * i, 0), `T_${String(i)}`, ["a", "b"]),
        append(`T_${String(i)}`, ["#1", `=T_${String(i)}[[#This Row],[a]]`]),
      ]).flat(),
    ],
  }),
  "tables beside each other": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) =>
        table(placeOf(...spread(i, 4)), `T_${String(i)}`, ["a"]),
      ),
    ],
  }),
  "tables on a sheet each": (n) => ({
    steps: many(n / 4, (i) => [
      sheet(`S_${String(i)}`),
      step("table", {
        sheet: `S_${String(i)}`,
        place: "A1",
        text: `T_${String(i)}`,
        cells: ["a"],
      }),
    ]).flat(),
  }),
  "formulas that name each table": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => table(placeOf(3 * i, 0), `T_${String(i)}`, ["a"])),
      ...many(n, (i) => row([`=SUM(T_${String(i)}[a],T_${String(n - 1)}[a])`])),
    ],
  }),
  "columns of a table, and formulas that name them": (n) => ({
    steps: [
      sheet(),
      table(
        "A1",
        "T",
        many(n, (i) => `c ${String(i)}`),
      ),
      append(
        "T",
        many(n, (i) => `=T[[#This Row],[c ${String(n - 1 - (i % 9))}]]`),
      ),
      ...many(n, (i) => row([`=SUM(T[c ${String(i)}])`])),
    ],
  }),
  "rows of a table": (n) => ({
    steps: [
      sheet(),
      table("A1", "T", ["a", "b"]),
      ...many(n, () => append("T", ["#1", "=[@a]+T[[#This Row],[a]]"])),
    ],
  }),
  "rows of many tables in turns": (n) => ({
    steps: [
      sheet(),
      ...many(200, (i) => table(placeOf(0, 2 * i), `T_${String(i)}`, ["a"])),
      ...many(n, (i) => append(`T_${String(i % 200)}`, ["=[@a]"])),
    ],
  }),
  "links to addresses": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) =>
        link(`A${String(i + 1)}`, `https://example.com/${String(i)}`, [
          "A tip",
          "",
          "",
        ]),
      ),
    ],
  }),
  "links to each sheet": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => sheet(`S_${String(i)}`)),
      ...many(n, (i) =>
        link(`A${String(i + 1)}`, "", ["", `S_${String(i)}`, "B2"]),
      ),
    ],
  }),
  "sheets with some of everything": (n) => ({
    styles: many(300, (i) => style({ half_points: 2 + i, format: "0.0" })),
    steps: many(n / 8, (i) => {
      const [name, own] = [`S_${String(i)}`, `T_${String(i)}`];
      const there = { sheet: name };
      return [
        step("sheet", { ...there, cells: ["20", ""], styles: [i % 300, -1] }),
        { ...merge(0, 0, 0, 2), ...there },
        row(["'Title"], { ...there, styles: [i % 7] }),
        { ...table("A3", own, ["a", "b"]), ...there },
        append(own, [`'text ${String(i)}`, "=[@a]&S_0!A1"]),
        { ...link("A1", `mailto:${String(i)}@example.com`), ...there },
        row([`=COUNTA(${own}[a],T_0[b])`], there),
      ];
    }).flat(),
  }),
  "cells that come too late": (n) => ({
    steps: [sheet(), cell("B2"), ...many(n, () => cell("A1"))],
    refuses: "OUT_OF_ORDER",
  }),
  "rows with a formula that nobody can read": (n) => ({
    steps: [sheet(), ...many(n, () => row(["#1", "'a", "=SUM("]))],
    refuses: "BAD_FORMULA",
  }),
  "rows for tables that aren't there": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => table(placeOf(3 * i, 0), `T_${String(i)}`, ["a"])),
      ...many(n, (i) => append(`U_${String(i)}`, ["#1"])),
    ],
    refuses: "NO_TABLE",
  }),
  "tables that are there already": (n) => ({
    steps: [
      sheet(),
      ...many(n, (i) => table(placeOf(3 * i, 0), `T_${String(i)}`, ["a"])),
      ...many(n, (i) => table(placeOf(3 * n, 0), `t_${String(i)}`, ["a"])),
    ],
    refuses: "TABLE_EXISTS",
  }),
  "sheets that are there already": (n) => ({
    steps: [
      ...many(n, (i) => sheet(`S_${String(i)}`)),
      ...many(n, (i) => sheet(`s_${String(i)}`)),
    ],
    refuses: "SHEET_EXISTS",
  }),
  "links from one cell": (n) => ({
    steps: [sheet(), ...many(n, () => link("A1", "https://example.com/"))],
    refuses: "TWICE",
  }),
};

// ---- What each list takes

/** What Excel has room for in a sheet or in a workbook. */
const isLimit = (refused: string) =>
  /^(TOO_MANY_STYLES|BAD_LAYOUT|NO_ROOM|BAD_LINK|BAD_NAME.* columns)/.test(
    refused,
  );

async function measure(list: (n: number) => Made, times: number) {
  const folder = fs.mkdtempSync(path.join(root, "list-"));
  const { styles = [], steps, refuses = "" } = list(times);
  const [done] = await writeAll(folder, [{ stored: false, styles, steps }]);
  fs.rmSync(folder, { recursive: true });
  if (done === undefined) throw new Error("No answer.");
  const said = done.steps.filter((answer) => answer !== "");
  const other = said.find((answer) => !answer.startsWith(`${refuses}:`));
  const isEnough = refuses === "" || said.length >= times / 2;
  return {
    milliseconds: done.milliseconds,
    refused:
      done.refused || other || (isEnough ? "" : `few steps are ${refuses}`),
  };
}

const only = process.env["ONLY"] ?? "";

test("twice as much in a new workbook never takes four times as long", async () => {
  const [wrong, took]: [Array<string>, Array<string>] = [[], []];
  const waiting = Object.entries(LISTS).filter(([name]) => name.includes(only));
  expect(waiting.length).toBeGreaterThan(0);
  const work = async () => {
    for (let one = waiting.shift(); one; one = waiting.shift()) {
      const [name, list] = one;
      const first = await measure(list, TIMES);
      took.push(`${name}: ${String(first.milliseconds)} ms`);
      const what = await wrongWith(
        {
          measure: (times) => measure(list, times),
          isRefused: () => false,
          isLimit,
          note: (line) => took.push(`  ${name}: ${line}`),
          few: FEW_MILLISECONDS,
        },
        TIMES,
        first,
      );
      if (what !== "") wrong.push(`${name}: ${what}`);
    }
  };
  await Promise.all([work(), work()]);
  if (process.env["SHOW"] !== undefined) console.log(took.join("\n"));
  expect(wrong).toEqual([]);
}, 600_000);

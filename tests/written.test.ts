/**
 * New workbooks have what the program wrote into them, and nothing else. They are random, and two readers look at each one: our own
 * and calamine. Real Excel and the Open XML SDK look at the same workbooks with `bun tests/excel/written.ts`.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { answers, plain } from "./book.ts";
import { ask, run } from "./checks.ts";
import { callKernel } from "./kernel.ts";
import { areaOf, made, showsDate, writeAll } from "./written.ts";
import type { Cell, Expected } from "./written.ts";
import { readZip } from "./zip.ts";

const COUNT = 400;
/** So many days of Excel end with the year 9999. */
const DAYS = 2_958_466;
const WASM = path.resolve(import.meta.dirname, "../dist/checks.wasm");
const SECOND = path.resolve(import.meta.dirname, "../dist/second-reader");
/** `bun run second-reader` says so when this computer has no calamine. Then only our own reader looks at the workbooks. */
const hasSecond = fs.existsSync(SECOND);

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

const bits = (value: number) => {
  const view = new DataView(new ArrayBuffer(8));
  view.setFloat64(0, value);
  return String(view.getBigUint64(0));
};
const escaped = (text: string) =>
  text
    .replaceAll("\\", "\\\\")
    .replaceAll("\n", "\\n")
    .replaceAll("\r", "\\r")
    .replaceAll("\t", "\\t");

/**
 * A formula without what one spelling of it has and another hasn't: the quotes around the name of a sheet, more brackets around
 * the name of a column than it needs, and in a table the table's own name.
 */
const bare = (formula: string, own = "") =>
  formula
    .replaceAll(/'((?:[^']|'')*)'!/g, "$1!")
    .replace(`${own}[[#This Row],`, "[@")
    .replace(own === "" ? "[" : `${own}[`, "[")
    .replace(/\[@\[(.*)\]\]/, "[@$1]")
    .replace(/\[\[(.*)\]\]/, "[$1]");
/** The name of the table that has a cell. */
const tableAt = ({ tables }: Expected, sheet: string, { row, column }: Cell) =>
  tables.find(
    ({ sheet: its, area }) =>
      its === sheet &&
      row >= area.top &&
      row <= area.bottom &&
      column >= area.left &&
      column <= area.right,
  )?.name;

/** The line of a cell as both readers write it, or nothing for one without a value. */
function lineOf({ row, column, content, style }: Cell) {
  const text = content.slice(1);
  const at = `C\t${String(row)}\t${String(column)}`;
  switch (content.charAt(0)) {
    case "'":
      return `${at}\ts\t${escaped(text)}`;
    case "#":
      // A number looks like a date when its style says so and Excel has such a day. The readers write its bits all the same.
      return `${at}\t${showsDate(style.format) && Number(text) >= 0 && Number(text) < DAYS ? "d" : "n"}\t${bits(Number(text))}`;
    case "?":
      return `${at}\tb\t${text}`;
    case "!":
      return `${at}\te\t${text}`;
    case "@": {
      const [year, month, day, hour, minute, second, ms] = text.split(" ");
      return `${at}\td\t${[year, month, day].join("-")} ${[hour, minute, second].join(":")}.${String(ms)}`;
    }
    default:
      return "";
  }
}

/** What a reader has to find: the sheets with their cells, and the tables. */
const linesOf = ({ sheets, tables }: Expected) => ({
  sheets: sheets.flatMap(({ name, cells }) => [
    `S\t${escaped(name)}\tshown`,
    ...cells.map(lineOf).filter((line) => line !== ""),
  ]),
  tables: tables
    .map(
      ({ name, sheet, area, columns }) =>
        `T\t${[name, sheet, areaOf({ ...area, top: area.top + 1 }).replace(/^(\w+):\1$/, "$1"), ...columns].map(escaped).join("\t")}`,
    )
    .sort(),
});
/** Each line with the sheet and the place of its cell. */
const placed = (lines: ReadonlyArray<string>) => {
  let sheet = 0;
  return lines.map((line) => {
    if (line.startsWith("S")) sheet++;
    const at = line.split("\t").slice(0, 3).join("\t");
    return { line, at, place: `${String(sheet)}\t${at}` };
  });
};
/** A date is compared by what it shows, and a number by its bits. calamine calls each number a date that has the format of one, also before 1900. */
const comparable = (
  want: ReadonlyArray<string>,
  lines: ReadonlyArray<string>,
  isOurs: boolean,
) => {
  const dates = placed(want).filter(({ line }) => /^C.*\td\t/.test(line));
  const days = new Set(dates.map(({ place }) => place));
  const moments = new Set(
    dates.filter(({ line }) => line.includes(":")).map(({ place }) => place),
  );
  return placed(lines).map(({ line, at, place }) => {
    const [kind, , , type, number = "", date = ""] = line.split("\t");
    if (kind !== "C" || type !== "d") return line;
    if (moments.has(place)) return `${at}\td\t${date}`;
    return `${at}\t${isOurs || days.has(place) ? "d" : "n"}\t${number}`;
  });
};

test("random workbooks read back as they were written, here and in calamine", async () => {
  const expected = Array.from({ length: COUNT }, (_, i) => made(i + 1));
  const done = await writeAll(
    root,
    expected.map(({ job }) => job),
  );
  const codes = (words: ReadonlyArray<string>) =>
    words.map((word) => word.split(":")[0] ?? "");
  const wrong: Array<unknown> = [];
  const written: Array<{ file: string; one: Expected }> = [];
  const counts = { cells: 0, tables: 0, merges: 0, links: 0, refused: 0 };
  for (const [i, one] of expected.entries()) {
    const { refused = "", steps = [] } = done[i] ?? {};
    // Two merged areas on the same cells are noticed at one of the steps or at the end.
    if (
      codes([refused])[0] !== one.refused ||
      (one.refused === "" && !Bun.deepEquals(codes(steps), [...one.answers]))
    )
      wrong.push({
        seed: i + 1,
        refused,
        expected: one.refused,
        steps: steps.flatMap((step, k) =>
          codes([step])[0] === one.answers[k]
            ? []
            : [`${String(k)}: ${step}, not ${String(one.answers[k])}`],
        ),
      });
    counts.refused += one.refused === "" ? 0 : 1;
    if (refused === "") written.push({ file: path.join(root, String(i)), one });
  }
  expect(wrong).toEqual([]);

  // Without the steps that were refused, each file is the same, so nothing of them is in it.
  const again = fs.mkdtempSync(path.join(root, "again-"));
  await writeAll(
    again,
    expected.map(({ job }, i) => ({
      ...job,
      steps: job.steps.filter((_, k) => done[i]?.steps[k] === ""),
    })),
  );
  for (const { file } of written) {
    const name = path.basename(file);
    const other = fs.readFileSync(path.join(again, name));
    if (!fs.readFileSync(file).equals(other))
      wrong.push({ seed: Number(name) + 1, is: "another file without them" });
  }
  expect(wrong).toEqual([]);

  const files = written.map(({ file }) => file);
  const [ours, theirs] = await Promise.all([
    answers(files, (some, into) => ask.book(some, into)),
    hasSecond
      ? answers(files, async (some, into) => {
          const text = await Bun.$`${SECOND} ${into} ${some}`.text();
          return text
            .split("\n")
            .slice(0, some.length)
            .map((refused) => ({ refused }));
        })
      : [],
  ]);
  for (const [i, { file, one }] of written.entries()) {
    const want = linesOf(one);
    const both = hasSecond ? [ours[i], theirs[i]] : [ours[i]];
    for (const [reader, answer] of both.entries()) {
      if (answer === undefined) throw new Error("No answer.");
      const lines = comparable(want.sheets, answer.lines, reader === 0);
      const seen = {
        refused: answer.refused,
        sheets: lines
          .filter((line) => /^[CSR]/.test(line))
          // calamine leaves the escapes in the names of sheets and columns.
          .map((line) =>
            reader === 1 && line.startsWith("S")
              ? line.replaceAll("_x005F_", "_")
              : line,
          ),
        tables: lines
          .filter((line) => line.startsWith("T"))
          .map((line) =>
            reader === 1
              ? line
                  .replaceAll("_x000a_", "\\n")
                  .replaceAll("_x0009_", "\\t")
                  .replaceAll("_x000D_", "\\r")
                  .replaceAll("_x005F_", "_")
              : line,
          )
          .sort(),
      };
      if (!Bun.deepEquals(seen, { refused: "", ...want }))
        wrong.push({
          seed: path.basename(file),
          reader: ["ours", "calamine"][reader],
          refused: answer.refused,
          only: [...seen.sheets, ...seen.tables]
            .filter((l) => ![...want.sheets, ...want.tables].includes(l))
            .slice(0, 5),
          missing: [...want.sheets, ...want.tables]
            .filter((l) => ![...seen.sheets, ...seen.tables].includes(l))
            .slice(0, 5),
        });
    }
    // Formulas, which calamine gives no word about here.
    const formulas = one.sheets.flatMap(({ name, cells }) =>
      cells
        .filter(({ content }) => /^[=~]/.test(content))
        .map((cell) => bare(cell.content.slice(1), tableAt(one, name, cell))),
    );
    const found = (ours[i]?.lines ?? [])
      .filter((line) => line.startsWith("F"))
      .map((line) => bare(plain(line.split("\t")[3] ?? "")));
    if (!Bun.deepEquals(found, formulas))
      wrong.push({ seed: path.basename(file), formulas, found });
    counts.cells += one.sheets.flatMap(({ cells }) => cells).length;
    counts.tables += one.tables.length;
    counts.merges += one.sheets.flatMap(({ merges }) => merges).length;
    counts.links += one.sheets.flatMap(({ links }) => links).length;
  }
  expect(wrong).toEqual([]);
  // The generator still makes some of everything.
  if (process.env["SHOW"] !== undefined) console.log(counts);
  expect(Object.values(counts).every((n) => n > 20)).toBe(true);
}, 120_000);

test("a long report is packed while it is written", async () => {
  const file = path.join(root, "report.xlsx");
  const { code, err, memory } = await run("report", file, "80000");
  expect([code, err]).toEqual([0, ""]);
  const sheet = readZip(fs.readFileSync(file)).find(({ name }) =>
    name.endsWith("sheet1.xml"),
  );
  if (process.env["SHOW"] !== undefined)
    console.log(memory, sheet?.bytes().length);
  // The packed sheet, the file that it goes into and the table of the texts are all that grows. The sheet alone is larger.
  const most = 8 + (4 * fs.statSync(file).size) / 1024 / 1024;
  expect(sheet?.bytes().length ?? 0).toBeGreaterThan(26 * 1024 * 1024);
  expect(most).toBeLessThan(29);
  if (memory > 0) expect(memory).toBeLessThan(most);
  // The same in WebAssembly, whose memory never shrinks.
  let grown = 0;
  const answer = callKernel(
    new WebAssembly.Module(fs.readFileSync(WASM)),
    "check_report",
    new TextEncoder().encode("80000"),
    fs.statSync(file).size,
    (bytes) => {
      grown = bytes;
    },
  );
  expect(fs.readFileSync(file).equals(answer)).toBe(true);
  if (process.env["SHOW"] !== undefined) console.log(grown);
  expect(grown).toBeLessThan(most * 1024 * 1024);
}, 60_000);

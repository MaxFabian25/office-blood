/**
 * Compares what `xlsx-blood` reads from the 471 public files with calamine and with real Excel. Each file that differs
 * stands in a list with the reason.
 */
import { afterAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { Schema } from "effect";
import { publicFiles } from "../scripts/files.ts";
import { answers, nameOf } from "./book.ts";
import type { Answer } from "./book.ts";
import { ask } from "./checks.ts";
import { editAll } from "./edits.ts";
import { digest, linesOfOurs } from "./excel/answers.ts";

const FILES = publicFiles();
const read = (files: ReadonlyArray<string>) =>
  answers(files, (some, into) => ask.book(some, into));
const ours = read(FILES);

const root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

const SECOND = path.resolve(import.meta.dirname, "../dist/second-reader");
const calamine = (files: ReadonlyArray<string>, folder: string) =>
  Bun.$`${SECOND} ${folder} ${files}`.text().then((text) =>
    text
      .split("\n")
      .slice(0, files.length)
      .map((refused) => ({ refused })),
  );
/** A test that needs calamine. `bun run second-reader` says so when this computer has none, and `it` is skipped. */
const it = test.skipIf(!fs.existsSync(SECOND));

/** Where calamine means the same and says it in another way. */
const asOurs = (line: string) =>
  // A time without a day is on the last day of 1899 there.
  line.startsWith("C") ? line.replace("\t1899-12-31 ", "\ttime ") : line;

/** How two answers differ, such as `1 cell, 2 names`, or nothing. */
function difference(mine: Answer, other: Answer) {
  if (mine.refused !== "" || other.refused !== "") {
    if (mine.refused !== "" && other.refused !== "") return "";
    return mine.refused === ""
      ? "calamine refuses it"
      : `${mine.refused.split(":")[0] ?? ""}`;
  }
  // Nearly every file is the same line for line.
  const own = mine.lines.filter((line) => !line.startsWith("F"));
  const theirs = other.lines.map(asOurs);
  if (Bun.deepEquals(own, theirs)) return "";
  const count = new Map<string, number>();
  for (const line of own) count.set(line, (count.get(line) ?? 0) + 1);
  const only = {
    ours: new Map<string, number>(),
    theirs: new Map<string, number>(),
  };
  const add = (to: Map<string, number>, line: string, n = 1) =>
    to.set(line.charAt(0), (to.get(line.charAt(0)) ?? 0) + n);
  for (const line of theirs) {
    const left = count.get(line) ?? 0;
    if (left === 0) add(only.theirs, line);
    else count.set(line, left - 1);
  }
  for (const [line, left] of count) if (left > 0) add(only.ours, line, left);
  const words = (from: Map<string, number>) =>
    [...from].map(([what, n]) => `${String(n)}${what}`).join(" ") || "none";
  return only.ours.size + only.theirs.size === 0
    ? ""
    : `ours ${words(only.ours)}, calamine ${words(only.theirs)}`;
}

/**
 * Every file on which the two differ, with the number of lines that only one of them has: `C` for cells, `N` for names, `T`
 * for tables and `R` for a sheet or table that is refused. What Excel does was tried in Excel.
 */
const NOT_AS_CALAMINE: Readonly<Record<string, string>> = {
  // Excel refuses these too, or repairs them.
  "calamine/bool_cell_values.xlsx": "ours 1R, calamine 2C 1R",
  "calamine/new_error_values.xlsx": "ours 8C 1R, calamine 11C",
  "calamine/non_utf8_zip_entry_name.xlsx": "DAMAGED_ZIP",
  "calamine/pivot_cache_definition_xml_error.xlsx": "NOT_A_WORKBOOK",
  "calamine/pivot_table_part_paths.xlsx": "NOT_A_WORKBOOK",
  "calamine/shared_formula_large_index.xlsx": "ours 1R, calamine 2C",
  "calamine/table_part_paths.xlsx": "NOT_A_WORKBOOK",
  "calamine/unrecognized_error_value.xlsx": "ours 1R, calamine 4C",
  "calamine/zip_local_header_mismatch.xlsx": "DAMAGED_ZIP",
  "calamine/zip_local_header_mismatch_vba.xlsm": "DAMAGED_ZIP",
  "poi/clusterfuzz-testcase-minimized-POIXSSFFuzzer-5265527465181184.xlsx":
    "DAMAGED_ZIP",
  "poi/duplicate-filename-case-insensitive.xlsx": "DAMAGED_ZIP",
  "poi/sample-beta.xlsx": "DAMAGED_XML",
  // Excel refuses these as well. The first has a table that covers the whole sheet and names one column. The other has two rows of
  // totals, and its tables are read as far as they make sense.
  "calamine/table_cell_limit.xlsx": "ours 1R, calamine 2R 1T",
  "calamine/table_header_totals_rows.xlsx": "ours 4T, calamine 4T",
  // Both refuse the sheet, in other words. Excel ends on the first file. The sheet in the second has a wrong checksum.
  "poi/poc-shared-strings.xlsx": "ours 1R, calamine 1R",
  "poi/clusterfuzz-testcase-minimized-POIXSSFFuzzer-5937385319563264.xlsx":
    "ours 1R, calamine 1R",
  // calamine reads less than Excel: a sheet that points at nothing, a time in the archive that isn't one, a cell that is
  // called `B`, and a number in CDATA.
  "poi/60825.xlsx": "calamine refuses it",
  "calamine/zip_time_mismatch.xlsx": "calamine refuses it",
  "poi/invalid_cell_reference.xlsx": "ours 1C, calamine 1R",
  "calamine/cell_cdata.xlsx": "ours 2C, calamine 1C",
  // A cell of the type for dates. Excel turns its text into a number, and calamine gives the text.
  "poi/SimpleStrict.xlsx": "ours 1C, calamine 1C",
  "calamine/date_iso.xlsx": "ours 3C, calamine 3C",
  // A number below 0 with the format of a date. Excel shows ####, and calamine gives the start of the calendar.
  "poi/bug60858.xlsx": "ours 1C, calamine 1C",
  // The names of columns have line breaks, which calamine leaves as `_x000a_`.
  "poi/ConditionalFormattingSamples.xlsx": "ours 1T, calamine 1T",
  // So does the name of a sheet, which its table names too.
  "poi/xssf-enum.xltx.xlsx": "ours 1S 1T, calamine 1S 1T",
  // Names that lead to another workbook. Excel shows its file name, and calamine gives its number in the file.
  "poi/46535.xlsx": "ours 8N, calamine 8N",
  "poi/54399.xlsx": "ours 2N, calamine 2N",
  "poi/63934.xlsx": "ours 1N, calamine 1N",
  "poi/StructuredRefs-lots-with-lookups.xlsx": "ours 1N, calamine 1N",
};

it("every file gives the same cells, names and tables as calamine", async () => {
  const [mine, theirs] = await Promise.all([ours, answers(FILES, calamine)]);
  const seen: Record<string, string> = {};
  const counts = { files: 0, cells: 0, dates: 0, names: 0, tables: 0 };
  for (const [i, file] of FILES.entries()) {
    const [a, b] = [mine[i], theirs[i]];
    if (a === undefined || b === undefined) throw new Error("No answer.");
    const differs = difference(a, b);
    if (differs !== "") seen[nameOf(file)] = differs;
    if (a.refused !== "") continue;
    counts.files += 1;
    for (const line of a.lines) {
      if (line.startsWith("C")) counts.cells += 1;
      if (/^C\t\d+\t\d+\td/.test(line)) counts.dates += 1;
      if (line.startsWith("N")) counts.names += 1;
      if (line.startsWith("T")) counts.tables += 1;
    }
  }
  expect(seen).toEqual(NOT_AS_CALAMINE);
  expect(counts).toEqual({
    files: 437,
    cells: 1184922,
    dates: 21161,
    names: 875,
    tables: 80,
  });
}, 120_000);

/** Each line of an answer with the sheet that it belongs to, and how often it comes. */
function counted(lines: ReadonlyArray<string>) {
  const out = new Map<string, number>();
  let sheet = "";
  for (const line of lines) {
    if (line.startsWith("S")) sheet = line;
    const key = /^[CFR]/.test(line) ? `${sheet}\t${line}` : line;
    out.set(key, (out.get(key) ?? 0) + 1);
  }
  return out;
}
/** The lines that `a` has and `b` hasn't. */
const without = (a: Map<string, number>, b: Map<string, number>) =>
  [...a].filter(([line, n]) => n > (b.get(line) ?? 0)).map(([line]) => line);

/** Where calamine sees a changed file in another way than the old one. */
const NOT_AS_CALAMINE_CHANGED: Readonly<Record<string, string>> = {
  ...NOT_AS_CALAMINE,
  // Their first sheet is refused, by us or by calamine, so its new cells are seen by one of them alone.
  "calamine/shared_formula_large_index.xlsx": "ours 1R, calamine 5C",
  "poi/invalid_cell_reference.xlsx": "ours 5C, calamine 1R",
  // The first style of all is a date, and calamine overlooks it in a cell that doesn't name its style.
  "calamine/date_east_asian.xlsx": "ours 2C, calamine 2C",
  // Its styles stand between alternatives, which calamine counts in another way. Excel shows the new styles where they belong.
  "poi/style-alternate-content.xlsx": "ours 1C, calamine 1C",
};
/** The columns of the new cells, which one of the files uses itself. */
const isNew = (line: string) => /\tC\t\d+\t1625[02]\t/.test(line);

/** What can be read and not changed. */
const NOT_CHANGED: Readonly<Record<string, string>> = {
  // Their sheets are refused in reading too.
  "calamine/bool_cell_values.xlsx":
    'BAD_VALUE: Cell E1 of "Sheet1" says that it is true or false, but holds "FALSE".',
  "calamine/unrecognized_error_value.xlsx":
    'BAD_VALUE: Cell A1 of "Sheet1" says that it is an error, but holds "#FOO!".',
  "poi/poc-shared-strings.xlsx":
    'BAD_VALUE: "Tabelle1" has a row that Excel doesn\'t have. The last one is 1,048,576.',
  "calamine/table_cell_limit.xlsx":
    "DAMAGED_XML: xl/tables/table1.xml is damaged at byte 0: the table names 1 column and covers A1:XFD200000.",
  "poi/StructuredRefs-lots-with-lookups.xlsx":
    'NO_ROOM: The table "Table_Query_from_RDS24" is filled by a query, which writes its rows again when Excel refreshes it. Add the row where the query reads.',
  "poi/dataValidationTableRange.xlsx":
    'NO_ROOM: The table "Table_ExternalData_1" is filled by a query, which writes its rows again when Excel refreshes it. Add the row where the query reads.',
  "poi/simple-monthly-budget.xlsx":
    "NO_ROOM: The table can't grow. The merged area 'Simple Monthly Budget'!B8:C8 stands in the way. Move what stands below the table first.",
};

it("a change leaves every other cell, name and part of every file as it was", async () => {
  const edits = await editAll(FILES, root);
  const [before, changed] = [
    await ours,
    edits.filter(({ refused }) => refused === ""),
  ];
  const places = changed.map(({ edited }) => edited);
  const [mine, theirs] = await Promise.all([
    read(places),
    answers(places, calamine),
  ]);
  const seen: Record<string, string> = {};
  const other: Record<string, unknown> = {};
  let rows = 0;
  let next = 0;
  for (const [i, { file, refused, wrong, append }] of edits.entries()) {
    const name = nameOf(file);
    const old = before[i];
    if (old === undefined) throw new Error("No answer.");
    if (refused !== "") {
      if (old.refused === "") seen[name] = refused;
      continue;
    }
    const [now, calamines] = [mine[next], theirs[next]];
    next += 1;
    if (now === undefined || calamines === undefined)
      throw new Error("No answer.");
    const [a, b] = [counted(old.lines), counted(now.lines)];
    const gone = without(a, b).filter(
      (line) => !line.startsWith("T") && !isNew(line),
    );
    // The new cells don't show in a sheet that is refused.
    const isShort = now.lines.some((line) => line.startsWith("R"));
    const added = without(b, a).filter((line) => !line.startsWith("T"));
    if (append) rows += 1;
    const differs = difference(now, calamines);
    if (
      now.refused !== "" ||
      wrong.length > 0 ||
      gone.length > 0 ||
      (added.length !== 8 && !append && !isShort) ||
      differs !== (NOT_AS_CALAMINE_CHANGED[name] ?? "")
    )
      other[name] = {
        refused: now.refused,
        wrong,
        gone: gone.slice(0, 3),
        added: added.length,
        differs,
      };
  }
  expect(other).toEqual({});
  expect(seen).toEqual(NOT_CHANGED);
  expect([changed.length, rows]).toEqual([430, 26]);
}, 180_000);

const Digest = Schema.Struct({ count: Schema.Finite, sha256: Schema.String });
const recorded = Schema.decodeSync(
  Schema.fromJsonString(
    Schema.Record(
      Schema.String,
      Schema.Struct({
        load: Schema.String,
        skipped: Schema.Array(Schema.Finite),
        values: Digest,
        formulas: Digest,
      }),
    ),
  ),
  { onExcessProperty: "error" },
)(
  fs.readFileSync(path.join(import.meta.dirname, "excel/answers.json"), "utf8"),
);

/** Every file on which Excel shows something else. */
const NOT_AS_EXCEL: Readonly<Record<string, string>> = {
  // Excel refuses the file for something that isn't in its cells, or a value that no cell can have.
  "calamine/bool_cell_values.xlsx": "Excel refuses it",
  "calamine/empty_s_attribute.xlsx": "Excel refuses it",
  "calamine/rph.xlsx": "Excel refuses it",
  "calamine/table_cell_limit.xlsx": "Excel refuses it",
  "calamine/table_header_totals_rows.xlsx": "Excel refuses it",
  "poi/123233_charts.xlsx": "Excel refuses it",
  "poi/65016.xlsx": "Excel refuses it",
  "poi/poc-shared-strings.xlsx": "Excel refuses it",
  "poi/resize_compare.xlsx": "Excel refuses it",
  "poi/xssf-enum.xltx.xlsx": "Excel refuses it",
  // Excel repairs the file, and drops or changes what this package refuses or gives as it stands.
  "calamine/invalid_relationship_errors.xlsx":
    "Excel opens it, and we say DAMAGED_ZIP: The file is damaged: the archive gives xl/_rels/workbook.xml.rels a wrong size.",
  "calamine/zip_local_header_mismatch.xlsx":
    "Excel opens it, and we say DAMAGED_ZIP: The file is damaged: the archive describes xl/worksheets/sheet1.xml in two different ways.",
  "calamine/new_error_values.xlsx": "other values",
  "calamine/shared_formula_large_index.xlsx": "other values",
  "calamine/unrecognized_error_value.xlsx": "other values and formulas",
  "poi/52575_main.xlsx": "other formulas",
  "poi/bug67784.xlsx": "other formulas",
  "poi/clone_sheet.xlsx": "other formulas",
  // The password is one that Excel tries by itself. The base refuses every file with a password.
  "poi/58616.xlsx":
    "Excel opens it, and we say ENCRYPTED: This file has a password. Open it in Office, remove the password and save it again.",
  // One sheet has a wrong checksum.
  "poi/clusterfuzz-testcase-minimized-POIXSSFFuzzer-5937385319563264.xlsx":
    "other values",
  // Excel calculated on opening, although it was told not to: a pivot table that asks for it, and an array formula.
  "poi/64450.xlsx": "other values",
  "poi/66365.xlsx": "other values",
  // A formula names its own workbook as `[0]!`, and Excel shows the name that the file has at the moment.
  "poi/56737.xlsx": "other formulas",
  // `T[Name]` in a cell that takes one of the names. Excel shows `T[@Name]`.
  "poi/StructuredReferences.xlsx": "other formulas",
};

test("every file gives the same values and formulas as Excel showed", async () => {
  const seen: Record<string, string> = {};
  const counts = { files: 0, values: 0, formulas: 0 };
  for (const [i, answer] of (await ours).entries()) {
    const name = nameOf(FILES[i] ?? "");
    const excel = recorded[name];
    if (excel === undefined) throw new Error(`${name} wasn't recorded.`);
    const isOpen = excel.load === "normal" || excel.load === "repair";
    if (!isOpen || answer.refused !== "") {
      if (isOpen) seen[name] = `Excel opens it, and we say ${answer.refused}`;
      else if (answer.refused === "") seen[name] = "Excel refuses it";
      continue;
    }
    const lines = linesOfOurs(answer, excel.skipped);
    const wrong = (["values", "formulas"] as const).filter(
      (kind) => digest(lines[kind]).sha256 !== excel[kind].sha256,
    );
    if (wrong.length > 0) seen[name] = `other ${wrong.join(" and ")}`;
    counts.files += 1;
    counts.values += lines.values.length;
    counts.formulas += lines.formulas.length;
  }
  expect(seen).toEqual(NOT_AS_EXCEL);
  expect(counts).toEqual({ files: 427, values: 1106638, formulas: 33055 });
}, 120_000);

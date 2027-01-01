/** Gives every column of every table in the public workbooks another name, and then the old one again. */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { publicFiles } from "../scripts/files.ts";
import { ask } from "./checks.ts";
import { readZip } from "./zip.ts";

/** What `checks rename` puts behind each name, and how a formula writes it. */
const MARK = " ¤'#";
const WRITTEN = " ¤'''#";

const PIVOT = (table: string) =>
  `IN_PIVOT_TABLE: A pivot table reads the table "${table}" and finds its columns by their headers. It would lose the column when Excel refreshes it, so rename it in Excel and put it back into the pivot table.`;
const REFUSED = {
  "DataTableCities.xlsx": PIVOT("BigCity"),
  "ExcelPivotTableSample.xlsx": PIVOT("Tabelle1"),
  "LIBRE_OFFICE-128382-0.xlsx": PIVOT("Таблица1"),
  "table_cell_limit.xlsx":
    "DAMAGED_XML: xl/tables/table1.xml is damaged at byte 0: the table names 1 column and covers A1:XFD200000.",
};

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

const plain = (xml: string) =>
  xml
    .replaceAll(/<!--.*?-->/gs, "")
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&#39;", "'")
    .replaceAll("&amp;", "&");

/** The brackets behind the name of a table in a formula, without what stands in quotes. */
const bracketsOf = (formula: string, table: string): ReadonlyArray<string> => {
  const bare = formula.replaceAll(/"[^"]*"/g, '""');
  const out: Array<string> = [];
  const lower = bare.toLowerCase();
  const start = `${table.toLowerCase()}[`;
  for (
    let at = lower.indexOf(start);
    at >= 0;
    at = lower.indexOf(start, at + 1)
  ) {
    if (/[\w.!\]\\]/.test(bare[at - 1] ?? "") && bare[at - 1] !== "!") continue;
    let [i, depth] = [at + table.length, 0];
    do {
      if (bare[i] === "'") i += 1;
      else if (bare[i] === "[") depth += 1;
      else if (bare[i] === "]") depth -= 1;
      i += 1;
    } while (depth > 0 && i < bare.length);
    out.push(bare.slice(at + table.length, i));
  }
  return out;
};

/** The columns in brackets such as `[Qty]` or `[[#This Row],[Qty]:[Price]]`. */
const columnsOf = (brackets: string) => {
  const inside = brackets.slice(1, -1);
  const all = inside.startsWith("[")
    ? [...inside.matchAll(/\[((?:'.|[^\]'])*)\]/gs)].map(
        ([, name = ""]) => name,
      )
    : [inside];
  return all.filter((name) => name !== "" && !name.startsWith("#"));
};

test("every column of a table can get another name, and its old one again", async () => {
  const files = publicFiles();
  const read = path.join(root, "read");
  fs.mkdirSync(read);
  const answers = await ask.rename(files, root);
  const wrong: Array<string> = [];
  const refused: Record<string, string> = {};
  const count = { files: 0, columns: 0, formulas: 0 };
  for (const [i, answer] of answers.entries()) {
    const name = path.basename(answer.file);
    if (answer.refused !== "") {
      // A file that can't be read isn't about names.
      const [book] = await ask.book([answer.file], read);
      if (book?.refused === "") refused[name] = answer.refused;
      continue;
    }
    if (!answer.same) wrong.push(`${name}: something else reads differently`);
    if (answer.columns === 0) continue;
    count.files += 1;
    count.columns += answer.columns;
    const parts = readZip(fs.readFileSync(path.join(root, String(i)))).map(
      (part) => ({
        name: part.name,
        xml: new TextDecoder().decode(part.bytes()),
      }),
    );
    const tables: Array<string> = [];
    for (const { name: part, xml } of parts) {
      if (!/<(?:\w+:)?table\s/.test(xml)) continue;
      tables.push(plain(/\sdisplayName="([^"]*)"/.exec(xml)?.[1] ?? ""));
      for (const [, column = ""] of xml.matchAll(
        /<(?:\w+:)?tableColumn\s[^>]*?\bname="([^"]*)"/g,
      ))
        if (!plain(column).endsWith(MARK))
          wrong.push(`${name}: ${part} still has the column ${column}`);
    }
    for (const { name: part, xml } of parts)
      for (const [, formula = ""] of xml.matchAll(
        /<(?:\w+:)?(?:f|formula[12]?|definedName|calculatedColumnFormula|totalsRowFormula)(?:\s[^>]*)?>([^<]*)</g,
      ))
        for (const table of tables)
          for (const column of bracketsOf(plain(formula), table).flatMap(
            columnsOf,
          )) {
            count.formulas += 1;
            if (!column.endsWith(WRITTEN))
              wrong.push(`${name}: ${part} still says ${formula}`);
          }
  }
  expect(wrong).toEqual([]);
  expect({ refused, count }).toEqual({
    refused: REFUSED,
    count: { files: 32, columns: 214, formulas: 7885 },
  });
}, 120_000);

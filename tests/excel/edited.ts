/**
 * Changes every public workbook and asks real Excel what became of it: `bun tests/excel/edited.ts FOLDER [FROM COUNT]`.
 *
 * Each workbook gets what `edits.ts` says. Excel has to open the result as it opened the old file, with the same charts,
 * pivot tables, rules, tables, names and macros, and to show the new values. The new files stay in FOLDER.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { publicFiles } from "../../scripts/files.ts";
import { nameOf } from "../book.ts";
import { editAll, NEW_SHEET } from "../edits.ts";
import recorded from "./answers.json";
import { excel } from "./excel.ts";
import type { Seen } from "./excel.ts";

const [folder, from = "0", count = "1000"] = process.argv.slice(2);
if (folder === undefined) throw new Error("Name a folder for the new files.");
fs.mkdirSync(folder, { recursive: true });

const loads: Readonly<Record<string, { readonly load: string }>> = recorded;
const files = publicFiles()
  .filter((file) => loads[nameOf(file)]?.load === "normal")
  .slice(Number(from), Number(from) + Number(count));

const all = await editAll(files, folder);
const pairs = all.filter(({ refused }) => refused === "");
for (const { file, refused, wrong } of all) {
  if (refused !== "") console.log(`${nameOf(file)}: refused: ${refused}`);
  if (wrong.length > 0)
    console.log(`${nameOf(file)}: not as announced: ${wrong.join(", ")}`);
}
console.log(`${String(files.length)} files, ${String(pairs.length)} changed`);

/** What has to stay the same. A table that got a row is one row longer. */
const kept = (seen: Seen, old: ReadonlyArray<string>) => ({
  load: seen.load,
  macros: seen.macros,
  slicers: seen.slicers,
  links: seen.links?.length,
  // Excel lists a hidden name of its own for each newer function in the workbook.
  names: seen.names
    ?.map(({ name }) => name)
    .filter((name) => !name.startsWith("_xl"))
    .toSorted(),
  sheets: seen.sheets
    ?.filter(({ name }) => old.includes(name))
    .map(({ used: _used, tables, ...rest }) => ({
      ...rest,
      tables: tables.map(({ name, columns }) => [name, ...columns]),
    })),
});

const totals: Record<string, number> = {};
const add = (what: string, n: number) => {
  totals[what] = (totals[what] ?? 0) + n;
};
const read = `$s = $wb.Worksheets.Item(1); $new = $wb.Worksheets.Item('${NEW_SHEET}');
@($s.Range('XAA1').Value2, $s.Range('XAA2').Value2, $s.Range('XAA3').Value2, $s.Range('XAA4').Value2, $s.Range('XAC2').Value2, $s.Range('XAA5').Font.Name, $new.Range('A1').Value2) -join '|'`;
for (let i = 0; i < pairs.length; i += 25) {
  const some = pairs.slice(i, i + 25);
  const seen = await excel(
    some.flatMap(({ file, edited }) => [
      { open: file },
      { open: edited, do: read },
    ]),
    { limit: 900 },
  );
  for (const [k, { file, edited }] of some.entries()) {
    const [a, b] = [seen[2 * k], seen[2 * k + 1]];
    if (a === undefined || b === undefined) continue;
    const old = a.sheets?.map(({ name }) => name) ?? [];
    const [x, y] = [JSON.stringify(kept(a, old)), JSON.stringify(kept(b, old))];
    if (x !== y || !b.sheets?.some(({ name }) => name === NEW_SHEET)) {
      let at = 0;
      while (x[at] === y[at] && at < x.length) at++;
      console.log(
        `${nameOf(file)} (${path.basename(edited)}): ${String(a.load)} -> ${String(b.load)} …${x.slice(Math.max(0, at - 60), at + 60)} -> …${y.slice(Math.max(0, at - 20), at + 60)} ${b.why ?? ""}`,
      );
      add("different", 1);
      continue;
    }
    add("same", 1);
    add("macros", a.macros === true ? 1 : 0);
    add("names", a.names?.length ?? 0);
    for (const sheet of a.sheets ?? []) {
      for (const what of [
        "charts",
        "pivots",
        "rules",
        "comments",
        "sparklines",
        "shapes",
      ] as const)
        add(what, sheet[what]);
      add("tables", sheet.tables.length);
    }
    // A workbook can count its days from 1904, and can leave it to the user to calculate.
    const values = String(b.did?.join(" "));
    if (
      !/^2[.,]5\|a text, <b> & more\|(46380|44918)[.,]77083\d*\|(5\|2\|Georgia\|2|\|\|Georgia\|)$/.test(
        values,
      )
    )
      console.log(
        `${nameOf(file)} (${path.basename(edited)}): the new cells hold ${values}`,
      );
  }
  console.log(`${String(i + some.length)} of ${String(pairs.length)}`);
}
console.log(JSON.stringify(totals));

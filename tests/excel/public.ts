/**
 * Asks real Excel about every public file and compares each cell with what `xlsx-blood` reads: its value and its formula.
 *
 *     bun tests/excel/public.ts FOLDER
 *
 * Excel's answers stay in FOLDER, so the comparison can run again without Excel. When only the known differences are left,
 * it writes `answers.json`, which holds counts and checksums of what Excel said and nothing from the files. CI compares
 * with those.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";
import { publicFiles } from "../../scripts/files.ts";
import { answers, nameOf } from "../book.ts";
import { ask } from "../checks.ts";
import { digest, linesOfExcel, linesOfOurs } from "./answers.ts";
import type { Recorded } from "./answers.ts";
import { excel, Seen } from "./excel.ts";

const folder = process.argv[2];
if (folder === undefined) throw new Error("Name a folder for the answers.");
fs.mkdirSync(folder, { recursive: true });

const files = publicFiles();
const fileFor = (file: string) =>
  path.join(folder, `${nameOf(file).replace("/", " ")}.json`);
const missing = files.filter((file) => !fs.existsSync(fileFor(file)));
// One Excel at a time, and a new one for every 30 files.
for (let i = 0; i < missing.length; i += 30) {
  const some = missing.slice(i, i + 30);
  const seen = await excel(
    some.map((open) => ({ open, cells: true })),
    { keep: true },
  );
  for (const [k, answer] of seen.entries())
    fs.writeFileSync(fileFor(some[k] ?? ""), JSON.stringify(answer));
  console.log(`${String(i + some.length)} of ${String(missing.length)}`);
}

const decode = Schema.decodeUnknownSync(Schema.fromJsonString(Seen), {
  onExcessProperty: "error",
});
const ours = await answers(files, (list, into) => ask.book(list, into));
const recorded: Record<string, Recorded> = {};
for (const [i, file] of files.entries()) {
  const seen = decode(fs.readFileSync(fileFor(file), "utf8"));
  const mine = ours[i] ?? { refused: "", lines: [] };
  const theirs = linesOfExcel(seen);
  recorded[nameOf(file)] = {
    load: seen.load ?? "failed",
    skipped: theirs.skipped,
    values: digest(theirs.values),
    formulas: digest(theirs.formulas),
  };
  const own = linesOfOurs(mine, theirs.skipped);
  if (seen.cells === undefined || mine.refused !== "") {
    if ((seen.cells === undefined) !== (mine.refused !== ""))
      console.log(
        `${nameOf(file)}: Excel says ${String(seen.load)}, and we say ${mine.refused || "nothing"}`,
      );
    continue;
  }
  for (const kind of ["values", "formulas"] as const) {
    const [a, b] = [new Set(own[kind]), new Set(theirs[kind])];
    const only = [
      ...theirs[kind].filter((line) => !a.has(line)).map((l) => `  Excel ${l}`),
      ...own[kind].filter((line) => !b.has(line)).map((l) => `  ours  ${l}`),
    ];
    if (only.length > 0)
      console.log(
        `${nameOf(file)}: ${String(only.length)} ${kind} differ\n${only.slice(0, 6).join("\n")}`,
      );
  }
}
fs.writeFileSync(
  path.join(import.meta.dirname, "answers.json"),
  `${JSON.stringify(recorded, null, 1)}\n`,
);

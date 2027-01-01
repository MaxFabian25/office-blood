/**
 * Asks Excel about every function in every place of `places.ts`: `bun tests/excel/placed.ts FOLDER [PART]...`. This program writes the
 * formulas into the files itself, so Excel also says something about those that the package refuses. A line that starts with `BAD` is a
 * place in which Excel lost other functions than `places.ts` says, with the words that belong there. With `PART`, it asks only about the
 * places that have such a text in them.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";
import { readZip, writeZip } from "../zip.ts";
import { excel } from "./excel.ts";
import { namesIn, placed, wordsFor } from "./places.ts";
import type { Placed } from "./places.ts";
import { partOf, writeWorkbook } from "./workbook.ts";

const [folder, ...parts] = process.argv.slice(2);
if (folder === undefined) throw new Error("Name a folder for the files.");
fs.mkdirSync(folder, { recursive: true });

const FIRST = 20;
const Shown = Schema.decodeUnknownSync(
  Schema.fromJsonString(Schema.Array(Schema.String)),
  { onExcessProperty: "error" },
);
const escaped = (text: string) =>
  text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");

const base = path.join(folder, "base.xlsx");
writeWorkbook(base, false);
const entries = readZip(fs.readFileSync(base)).map((entry) => ({
  name: entry.name,
  data: entry.bytes(),
}));

interface Group {
  readonly place: Placed["place"];
  readonly isPrefixed: boolean;
  readonly all: Array<Placed>;
}
const groups = new Map<string, Group>();
for (const one of placed()) {
  if (parts.length > 0 && !parts.some((x) => one.place.typed.includes(x)))
    continue;
  // The file is the same with the prefix and without it.
  if (one.isPrefixed && one.place.prefixed === undefined) continue;
  const key = `${one.isPrefixed ? "_xlfn. in front of " : ""}${one.place.typed}`;
  const { place, isPrefixed } = one;
  const group = groups.get(key) ?? { place, isPrefixed, all: [] };
  group.all.push(one);
  groups.set(key, group);
}

/** One file for each place, so that nothing else can make Excel give up on a sheet. */
const files = [...groups].map(([key, { place, isPrefixed, all }], i) => {
  const file = path.join(folder, `place-${String(i)}.xlsx`);
  const rows = all
    .map(
      ({ stored }, k) =>
        `<row r="${String(FIRST + k)}"><c r="K${String(FIRST + k)}"><f>${escaped(stored)}</f></c></row>`,
    )
    .join("");
  fs.writeFileSync(
    file,
    writeZip(
      entries.map(({ name, data }) => ({
        name,
        data:
          name === partOf("Calc")
            ? data
                .toString()
                .replace("</sheetData>", () => `${rows}</sheetData>`)
            : data,
      })),
    ),
  );
  return { key, place, isPrefixed, all, file };
});
const seen = await excel(
  files.map(({ file, all }) => ({
    open: file,
    do: `$a = $wb.Worksheets.Item('Calc').Range('K${String(FIRST)}:K${String(FIRST + all.length)}').Formula2
$out = foreach ($i in 1..${String(all.length)}) { [string]$a[$i, 1] }
ConvertTo-Json -Compress -InputObject @($out)`,
  })),
  { limit: 1500, keep: true },
);

let bad = 0;
let lost = 0;
for (const [i, { key, place, isPrefixed, all }] of files.entries()) {
  const did = seen[i]?.did;
  if (did === undefined) {
    bad++;
    console.log(
      `BAD ${key}: Excel says ${JSON.stringify([seen[i]?.load, seen[i]?.why])}`,
    );
    continue;
  }
  const shown = Shown(did[0]);
  const gone = new Set(
    all
      .filter((_, k) => shown[k]?.startsWith("=") !== true)
      .map(({ name }) => name),
  );
  lost += gone.size;
  const expected = namesIn(
    (isPrefixed ? place.lostPrefixed : undefined) ?? place.lost,
  );
  if (all.every(({ name }) => gone.has(name) === expected.has(name))) continue;
  bad++;
  console.log(
    `BAD ${key}: ${wordsFor(gone, new Set(all.map(({ name }) => name)))}`,
  );
}
console.log(
  `${String(files.flatMap(({ all }) => all).length)} formulas in ${String(files.length)} files, of which Excel lost ${String(lost)}`,
);
process.exit(bad > 0 ? 1 : 0);

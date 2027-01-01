/**
 * Compares three things for each chart that `one.ps1 -Charts` has opened: the numbers in the file, what PowerPoint shows after "Edit Data", and the
 * cells of the workbook that it opened. `bun tests/powerpoint/numbers.ts FOLDER`, where FOLDER has each deck with the JSON that one.ps1 wrote.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";
import { readZip } from "../zip.ts";

const Series = Schema.Struct({
  name: Schema.String,
  values: Schema.Array(Schema.String),
  categories: Schema.Array(Schema.String),
  formula: Schema.String,
});
const Charts = Schema.Array(
  Schema.Struct({
    slide: Schema.Finite,
    shape: Schema.String,
    error: Schema.String,
    book: Schema.optional(Schema.String),
    sheets: Schema.optional(
      Schema.Array(
        Schema.Struct({
          name: Schema.String,
          range: Schema.String,
          /** Each cell, such as `B2=6`. */
          text: Schema.Array(Schema.String),
        }),
      ),
    ),
    before: Schema.optional(Schema.Array(Series)),
    after: Schema.optional(Schema.Array(Series)),
    /** What came back at first, when it was empty and one.ps1 asked again. */
    early: Schema.optional(Schema.Array(Series)),
  }),
);
const decode = Schema.decodeUnknownSync(Schema.fromJsonString(Charts), {
  onExcessProperty: "error",
});

type Numbers = ReadonlyArray<ReadonlyArray<string>>;

/** One spelling for a number. Windows writes it as the user's language does, and a workbook can hold more digits than a chart. */
const plain = (text: string) => {
  if (text === "") return "blank";
  const n = Number(text.replace(",", "."));
  return Number.isNaN(n) ? text : String(Number(n.toPrecision(10)));
};

/** The numbers in the file, for each slide in its order, and there for each chart. */
function saved(file: string): ReadonlyArray<ReadonlyArray<Numbers>> {
  const parts = new Map(
    readZip(fs.readFileSync(file)).map(({ name, bytes }) => [name, bytes]),
  );
  const text = (part: string) => {
    const bytes = parts.get(part);
    if (bytes === undefined) throw new Error(`${file} has no ${part}.`);
    return bytes().toString("utf8");
  };
  /** The parts that the relations of this kind with these IDs lead to. */
  const follow = (part: string, ids: ReadonlyArray<string>) => {
    if (ids.length === 0) return [];
    const [folder, name] = [
      path.posix.dirname(part),
      path.posix.basename(part),
    ];
    const relations = text(`${folder}/_rels/${name}.rels`).match(
      /<Relationship\b[^>]*>/g,
    );
    return ids.map((id) => {
      const target = relations
        ?.find((one) => one.includes(`Id="${id}"`))
        ?.match(/Target="([^"]*)"/)?.[1];
      if (target === undefined)
        throw new Error(`${file}: ${part} has no relation ${id}.`);
      return path.posix.resolve("/", folder, target).slice(1);
    });
  };
  const named = (part: string, element: string) =>
    follow(
      part,
      [
        ...text(part).matchAll(
          new RegExp(`<${element}\\b[^>]*r:id="([^"]*)"`, "g"),
        ),
      ].map(([, id = ""]) => id),
    );
  return named("ppt/presentation.xml", "p:sldId").map((slide) =>
    named(slide, "c:chart").map((chart) =>
      [...text(chart).matchAll(/<c:ser>[\s\S]*?<\/c:ser>/g)].map(([series]) => {
        const values = /<c:val>[\s\S]*?<\/c:val>/.exec(series)?.[0] ?? "";
        const out = Array.from(
          { length: Number(/<c:ptCount val="(\d+)"/.exec(values)?.[1] ?? 0) },
          () => "blank",
        );
        for (const [, at, value = ""] of values.matchAll(
          /<c:pt idx="(\d+)"[^>]*>\s*<c:v>([^<]*)/g,
        ))
          out[Number(at)] = plain(value);
        return out;
      }),
    ),
  );
}

/** The cells that the values of a series come from, or its formula when that names no column of a sheet. */
function cellsOf(
  formula: string,
  cells: ReadonlyMap<string, string>,
): ReadonlyArray<string> {
  const found =
    /,(?:'([^']*)'|([^,'!]*))!\$([A-Z]+)\$(\d+)(?::\$\3\$(\d+))?,\d+\)$/.exec(
      formula,
    );
  if (found === null) return [formula];
  const [, quoted, bare, column = "", first, last = first] = found;
  const sheet = quoted ?? bare ?? "";
  const out: Array<string> = [];
  for (let row = Number(first); row <= Number(last); row++)
    out.push(plain(cells.get(`${sheet}!${column}${String(row)}`) ?? "missing"));
  return out;
}

const [folder] = process.argv.slice(2);
if (folder === undefined)
  throw new Error("usage: bun tests/powerpoint/numbers.ts FOLDER");
const decks = fs
  .readdirSync(folder)
  .filter((name) => /\.pp[ts][xm]$/.test(name))
  .filter((name) =>
    fs.existsSync(path.join(folder, `${path.parse(name).name}.json`)),
  )
  .toSorted();
if (decks.length === 0)
  throw new Error(`${folder} has no deck with the JSON of one.ps1 beside it.`);
for (const deck of decks) {
  const seen = decode(
    fs.readFileSync(path.join(folder, `${path.parse(deck).name}.json`), "utf8"),
  );
  const file = saved(path.join(folder, deck));
  const at = new Map<number, number>();
  let same = 0;
  for (const chart of seen) {
    const place = at.get(chart.slide) ?? 0;
    at.set(chart.slide, place + 1);
    const series = chart.after ?? [];
    const cells = new Map(
      (chart.sheets ?? []).flatMap(({ name, text }) =>
        text.map((cell) => {
          const end = cell.indexOf("=");
          return [`${name}!${cell.slice(0, end)}`, cell.slice(end + 1)];
        }),
      ),
    );
    const numbers = {
      file: JSON.stringify(file[chart.slide - 1]?.[place] ?? []),
      shows: JSON.stringify(series.map(({ values }) => values.map(plain))),
      cells: JSON.stringify(
        series.map(({ formula }) => cellsOf(formula, cells)),
      ),
    };
    if (
      chart.error === "" &&
      series.length > 0 &&
      numbers.file === numbers.shows &&
      numbers.shows === numbers.cells
    )
      same++;
    else {
      process.exitCode = 1;
      console.log(
        `  slide ${String(chart.slide)}, "${chart.shape}": ${chart.error}\n    the file   ${numbers.file}\n    PowerPoint ${numbers.shows}\n    the cells  ${numbers.cells}`,
      );
    }
  }
  const all = file.flat().length;
  if (seen.length !== all) process.exitCode = 1;
  console.log(
    `${deck}: ${String(same)} of ${String(all)} charts have the same numbers in all three places`,
  );
}

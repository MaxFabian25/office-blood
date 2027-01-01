/**
 * Makes one change on many decks and judges each result: `bun tests/decks/sweep.ts PROGRAM LIST FOLDER CHANGE`.
 *
 * PROGRAM is `dist/checks`, LIST has the path of a deck on each line, and CHANGE is a word that `checks deck` knows, such
 * as `text`. The new decks go to FOLDER/CHANGE/0.pptx and so on, and FOLDER/CHANGE.json says what was done to each.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";
import { judge } from "./rules.ts";

/** What `checks deck` did to a deck. */
export const Made = Schema.Struct({
  note: Schema.String,
  slide: Schema.Finite,
  shape: Schema.String,
  count: Schema.Finite,
  changed: Schema.Array(Schema.String),
});

/** What `checks deck` says about each deck. */
export const answerOf = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Struct({
      file: Schema.String,
      refused: Schema.String,
      us: Schema.Finite,
      change: Made,
    }),
  ),
  { onExcessProperty: "error" },
);

/**
 * These put slides of another deck into each one, with the old look and with the new one. That other deck is in `shape`.
 */
export const TAKES: ReadonlyArray<string> = ["take", "adopt"];

const count = (all: ReadonlyArray<string>) => {
  const out: Record<string, number> = {};
  for (const x of all) out[x] = (out[x] ?? 0) + 1;
  return out;
};

export function sweep(
  program: ReadonlyArray<string>,
  files: ReadonlyArray<string>,
  folder: string,
  change: string,
) {
  const out = path.join(folder, change);
  fs.rmSync(out, { recursive: true, force: true });
  fs.mkdirSync(out, { recursive: true });
  const run = Bun.spawnSync([...program, change, out, ...files], {
    maxBuffer: 1 << 28,
  });
  const rows = run.stdout
    .toString()
    .split("\n")
    .filter(Boolean)
    .map((line, n) => ({ n, ...answerOf(line) }));
  if (rows.length !== files.length)
    throw new Error(
      `${change} ended with ${String(run.exitCode)} at ${files[rows.length] ?? "the end"}: ${run.stderr.toString().slice(0, 500)}`,
    );
  const done = rows.filter((r) => r.refused === "" && r.change.note !== "");
  const judged = done.map((r) => ({
    ...r,
    ...judge(
      fs.readFileSync(r.file),
      fs.readFileSync(path.join(out, `${String(r.n)}.pptx`)),
      r.change.changed,
      TAKES.includes(change) ? fs.readFileSync(r.change.shape) : undefined,
    ),
  }));
  fs.writeFileSync(`${out}.json`, JSON.stringify(judged, null, 1));
  const refused = rows.filter((r) => r.refused !== "");
  return {
    change,
    decks: done.length,
    "nothing to change": rows.length - done.length - refused.length,
    refused: count(refused.map((r) => r.refused.split(":")[0] ?? "")),
    "old parts that changed": count(judged.map((r) => `${r.changed.length}`)),
    faults: judged.flatMap((r) =>
      r.faults.map((fault) => `${path.basename(r.file)}: ${fault}`),
    ),
    "refusals of changes": refused
      .filter((r) => !/^(NOT_A_DECK|DAMAGED_ZIP|ENCRYPTED)/.test(r.refused))
      .map((r) => `${path.basename(r.file)}: ${r.refused}`),
    "milliseconds for each": Math.round(
      done.reduce((sum, r) => sum + r.us, 0) / 1000 / Math.max(done.length, 1),
    ),
  };
}

if (import.meta.main) {
  const [program = "", list = "", folder = "", ...changes] =
    process.argv.slice(2);
  const files = fs.readFileSync(list, "utf8").split("\n").filter(Boolean);
  const command = program.endsWith("checks") ? [program, "deck"] : [program];
  for (const change of changes) {
    const report = sweep(command, files, folder, change);
    console.log(
      JSON.stringify(
        { ...report, faults: report.faults.slice(0, 12) },
        null,
        1,
      ),
      report.faults.length,
      "faults",
    );
    if (report.faults.length > 0) process.exitCode = 1;
  }
}

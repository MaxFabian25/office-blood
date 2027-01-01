/**
 * Asks the Open XML SDK about changed decks: `bun tests/decks/validate.ts SDK BEFORE FOLDER CHANGE...`, after sweep.ts
 * has written them to FOLDER. Only an error that neither the deck nor the one that slides came from had before counts.
 *
 * SDK is the program in `tests/decks/sdk`, and BEFORE holds what it says about the decks before their change.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";

const Said = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Struct({
      file: Schema.String,
      slides: Schema.Finite,
      refused: Schema.NullOr(Schema.String),
      count: Schema.Finite,
      errors: Schema.Array(Schema.String),
    }),
  ),
  { onExcessProperty: "error" },
);
/** What sweep.ts writes about each deck. The fields without a type are for change.py. */
const Row = Schema.Struct({
  n: Schema.Finite,
  file: Schema.String,
  refused: Schema.Unknown,
  us: Schema.Unknown,
  change: Schema.Struct({
    note: Schema.Unknown,
    slide: Schema.Unknown,
    shape: Schema.Unknown,
    count: Schema.Unknown,
    changed: Schema.Unknown,
    from: Schema.String,
    left: Schema.Unknown,
  }),
  changed: Schema.Unknown,
  gone: Schema.Unknown,
  added: Schema.Unknown,
  faults: Schema.Unknown,
});
const rowsOf = Schema.decodeUnknownSync(
  Schema.fromJsonString(Schema.Array(Row)),
  { onExcessProperty: "error" },
);

const read = (text: string) =>
  text
    .split("\n")
    .filter(Boolean)
    .map((line) => Said(line));

// The number of a part can change, and a copied slide repeats the errors of the first one.
const plain = (error: string) => error.replace(/\d+/g, "#");

const [sdk = "", known = "", folder = "", ...changes] = process.argv.slice(2);
const before = new Map(
  read(fs.readFileSync(known, "utf8")).map((said) => [said.file, said]),
);
for (const change of changes) {
  const rows = rowsOf(
    fs.readFileSync(path.join(folder, `${change}.json`), "utf8"),
  );
  const list = path.join(folder, `${change}.list`);
  const names = rows.map(({ n }) =>
    path.join(folder, change, `${String(n)}.pptx`),
  );
  fs.writeFileSync(list, names.join("\n"));
  const run = Bun.spawnSync([sdk, list], { maxBuffer: 1 << 28 });
  const after = read(run.stdout.toString());
  if (after.length !== rows.length)
    throw new Error(`${change}: ${run.stderr.toString().slice(0, 500)}`);
  const worse: Array<string> = [];
  let clean = 0;
  let closed = 0;
  for (const [i, { file, change: made }] of rows.entries()) {
    const [old, now] = [before.get(file), after[i]];
    if (old === undefined || now === undefined)
      throw new Error(`Nothing is known about ${file}`);
    if (
      old.refused !== null ||
      (made.from !== "" && before.get(made.from)?.refused !== null)
    ) {
      closed++;
      continue;
    }
    const source = before.get(made.from);
    const had = new Set([...old.errors, ...(source?.errors ?? [])].map(plain));
    const fresh =
      now.refused === null
        ? now.errors.filter((error) => !had.has(plain(error)))
        : [now.refused];
    if (now.count === 0 && now.refused === null) clean++;
    if (fresh.length > 0)
      worse.push(
        `${path.basename(names[i] ?? "")} ${path.basename(file)}: ${fresh[0] ?? ""}`,
      );
  }
  console.log(
    JSON.stringify({
      change,
      decks: rows.length,
      "without any error": clean,
      "with a new error": worse.length,
      "the SDK can't open the original": closed,
    }),
  );
  for (const line of worse.slice(0, 12)) console.log(`  ${line.slice(0, 400)}`);
  if (worse.length > 0) process.exitCode = 1;
}

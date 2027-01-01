/**
 * Every public deck again with other prefixes and the same meaning, from `decks/prefixes.ts`. The same change to both has to give two decks
 * that mean the same, so nothing in the package may count on the prefixes that Office writes. Each deck takes one kind of change and then
 * `mix`, which makes every kind one after the other. `SEED=7` takes other prefixes.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { publicFiles } from "../scripts/files.ts";
import { meaning, parse, respelled, xmlOf } from "./decks/prefixes.ts";
import { answerOf, TAKES } from "./decks/sweep.ts";
import { dice } from "./dice.ts";
import { plainName, readZip } from "./zip.ts";

const PROGRAM =
  process.env["CHECKS"] ?? path.resolve(import.meta.dirname, "../dist/checks");
/** In these, some parts have a wrong checksum or end too early, so nobody can write them again. */
const BROKEN =
  /ofz(35597|46160)-1\.pptx$|crash-57308ca363f5b71763c489d1b432aff009d4bc4f\.pptx$/;
const DECKS = publicFiles("deck").filter((file) => !BROKEN.test(file));
const SEED = Number(process.env["SEED"] ?? 1);
const CHANGES =
  "text twice fill cell picture notes next delete copy move add shapes remove section take adopt".split(
    " ",
  );

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

/** Makes one change in each deck. The new ones are called 0, 1 and so on in `folder`. */
function changed(change: string, folder: string, files: ReadonlyArray<string>) {
  fs.mkdirSync(folder, { recursive: true });
  const run = Bun.spawnSync([PROGRAM, "deck", change, folder, ...files], {
    maxBuffer: 1 << 28,
  });
  const rows = run.stdout
    .toString()
    .split("\n")
    .filter(Boolean)
    .map((line) => answerOf(line));
  if (rows.length !== files.length)
    throw new Error(
      `${change} ended with ${String(run.exitCode)} at ${files[rows.length] ?? "the end"}: ${run.stderr.toString().slice(0, 500)}`,
    );
  return rows;
}

/** What the package refuses as it is can't be read here either. */
const canOpen = ({ refused }: { readonly refused: string }) =>
  !/^(NOT_A_DECK|DAMAGED_ZIP|ENCRYPTED)/.test(refused);

/** New numbers and IDs come from the bytes of the deck, and those differ. */
const plain = (xml: string) =>
  xml
    .replaceAll(/(creationId \{\}val=)"\d+"/g, "$1")
    .replaceAll(/(\}section \{\}id=)"\{[-\dA-F]+\}"/g, "$1");

const partsOf = (file: string) =>
  new Map(
    readZip(fs.readFileSync(file)).map(
      (entry) => [plainName(entry.name), entry] as const,
    ),
  );

/** What differs between two decks that should mean the same. `before` is what the second one was. */
function differences(one: string, other: string, before: string) {
  const [a, b, old] = [partsOf(one), partsOf(other), partsOf(before)];
  const names = new Set([...a.keys(), ...b.keys()]);
  return [...names].flatMap((name) => {
    const [x, y, was] = [a.get(name), b.get(name), old.get(name)];
    if (x === undefined || y === undefined)
      return [`${name} is in one of them only`];
    // Parts that no change has touched are what they were, so they mean the same.
    if (was !== undefined && y.record.equals(was.record)) return [];
    const [mine, theirs] = [x.bytes(), y.bytes()];
    if (mine.equals(theirs)) return [];
    const [left, right] = [mine, theirs].map((bytes) => {
      const xml = xmlOf(name, bytes);
      return xml === undefined ? undefined : plain(meaning(parse(xml)));
    });
    if (left === undefined || right === undefined) return [`${name} differs`];
    if (left === right) return [];
    let at = 0;
    while (left[at] === right[at]) at++;
    return [
      `${name}: ${left.slice(Math.max(at - 60, 0), at + 80)} and not ${right.slice(Math.max(at - 60, 0), at + 80)}`,
    ];
  });
}

for (const [group, change] of CHANGES.entries())
  test(`${change}, and then every kind of change, mean the same with other prefixes`, () => {
    const folder = path.join(root, change);
    const listed = DECKS.filter((_, i) => i % CHANGES.length === group);
    // Slides come from the deck before, so that has to be the same one in both lists.
    const files = changed("same", folder, listed).flatMap((row, i) =>
      canOpen(row) ? [listed[i] ?? ""] : [],
    );
    const faults: Array<string> = [];
    let compared = 0;
    const copies = new Map<string, string>();
    for (const kind of [change, "mix"]) {
      const folder = path.join(root, `${change}-${kind}`);
      const rows = changed(kind, path.join(folder, "one"), files);
      const taken = rows.map((row, i) => ({ row, i, file: files[i] ?? "" }));
      for (const { file, i } of taken) {
        if (copies.has(file)) continue;
        const copy = path.join(root, `${change}-${String(i)}.pptx`);
        const roll = dice(SEED * 7919 + DECKS.indexOf(file));
        fs.writeFileSync(copy, respelled(fs.readFileSync(file), roll));
        copies.set(file, copy);
      }
      const again = changed(
        kind,
        path.join(folder, "other"),
        taken.map(({ file }) => copies.get(file) ?? ""),
      );
      for (const [n, { row, i, file }] of taken.entries()) {
        const other = again[n];
        const say = (what: string) =>
          faults.push(`${path.basename(file)} ${kind}: ${what}`);
        if (other === undefined) continue;
        const code = (refused: string) => refused.split(":")[0];
        if (code(row.refused) !== code(other.refused)) {
          say(`${row.refused || "taken"} and then ${other.refused || "taken"}`);
          continue;
        }
        if (row.refused !== "" || row.change.note === "") continue;
        compared++;
        const made = TAKES.includes(kind)
          ? { ...row.change, shape: copies.get(row.change.shape) }
          : row.change;
        if (!Bun.deepEquals(made, other.change))
          say(`${JSON.stringify(made)} and ${JSON.stringify(other.change)}`);
        for (const difference of differences(
          path.join(folder, "one", `${String(i)}.pptx`),
          path.join(folder, "other", `${String(n)}.pptx`),
          copies.get(file) ?? "",
        ))
          say(difference);
      }
      fs.rmSync(folder, { recursive: true });
    }
    for (const copy of copies.values()) fs.rmSync(copy);
    expect(faults).toEqual([]);
    expect(compared).toBeGreaterThan(files.length);
  }, 300_000);

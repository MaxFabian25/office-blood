/**
 * Every kind of change on public decks. `decks/rules.ts` reads each result with a ZIP reader of its own and says what is wrong. A fifth of
 * the decks takes each change, slides of another deck among them, and `bun tests/decks/sweep.ts` makes one in all of them.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { publicFiles } from "../scripts/files.ts";
import { sweep } from "./decks/sweep.ts";

const PROGRAM =
  process.env["CHECKS"] ?? path.resolve(import.meta.dirname, "../dist/checks");
const DECKS = publicFiles("deck");

/** How many decks took each change, and how many of them have how many of their old parts changed. */
const CHANGES: ReadonlyArray<
  readonly [string, number, Readonly<Record<string, number>>?]
> = [
  ["same", 183, { "0": 183 }],
  ["text", 124, { "1": 124 }],
  // In one deck the old words led to another slide, and that relation goes too.
  ["twice", 106, { "1": 105, "2": 1 }],
  ["fill", 46, { "1": 46 }],
  ["cell", 15, { "1": 15 }],
  // The slide and its relations, and the list of types when the kind of picture is new.
  ["picture", 13, { "2": 4, "3": 9 }],
  // Without notes, the presentation, its relations, those of the slide, and the list of types.
  ["notes", 178, { "1": 42, "2": 10, "4": 126 }],
  ["next", 179, { "1": 179 }],
  // The presentation, its relations and the list of types, and in one deck three slides with a link to the deleted one.
  ["delete", 43, { "3": 42, "9": 1 }],
  ["copy", 41, { "3": 41 }],
  ["move", 33, { "1": 33 }],
  ["add", 180, { "3": 180 }],
  ["mix", 183],
  // The presentation, its relations and the list of types, and the styles of tables when one comes along.
  ["take", 176, { "3": 162, "4": 14 }],
  // The master too, with its relations, when a layout comes along.
  ["adopt", 177, { "3": 121, "4": 6, "5": 48, "6": 2 }],
];

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

for (const [i, [change, decks, parts]] of CHANGES.entries())
  test(`${change} leaves a deck without a fault`, () => {
    const files = DECKS.filter((_, n) => n % 5 === i % 5);
    const report = sweep([PROGRAM, "deck"], files, root, change);
    fs.rmSync(path.join(root, change), { recursive: true });
    expect(report.faults).toEqual([]);
    // A few decks have the strict form of the standard, and the slides of their neighbour in the list the usual one.
    expect(
      report["refusals of changes"].filter(
        (line) => !line.includes(": OTHER_FORM: "),
      ),
    ).toEqual([]);
    expect(report.decks).toBe(decks);
    if (parts !== undefined)
      expect(report["old parts that changed"]).toEqual(parts);
  }, 120_000);

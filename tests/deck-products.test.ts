/**
 * Decks that make a careless reader do the same work again and again: each thing that can be there often, with each
 * value that can be long and with each other thing that can be there often. Everything that the package can do is done
 * to each of them. A pull request has a quarter of each thing, or half as many of two, and allows a deck less.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { Struct } from "effect";
import { ask, run } from "./checks.ts";
import type { Long, Repeated } from "./decks/products.ts";
import { deck, LONG, REPEATED, TOO_LONG } from "./decks/products.ts";
import { answerOf } from "./decks/sweep.ts";
import { FULL, sideBySide } from "./size.ts";
import { writeZip } from "./zip.ts";

/**
 * Processor time for everything together, with room for a slow computer. An honest product of the two would take far longer. About 25 calls
 * change something, and each reads the slide again to see that others still can, for up to a second.
 */
const SECONDS = 20;
const MEGABYTES = 250;
/** What a deck takes that doesn't get smaller with the number of things, such as the work on the long value and its copies. */
const FIXED_SECONDS = 3;
const FIXED_MEGABYTES = 75;
/**
 * These hold more when there is less of them: 206 and 248 MB in a pull request, and 74 and 151 MB in full, where a limit stops some calls
 * early.
 */
const MORE_WITH_FEWER = new Set([
  "nested looks, look inside all looks",
  "chart frames, chart series",
]);
const MEGABYTES_WITH_FEWER = 300;
/** How much of each thing is there. What a deck may take shrinks as much, but for the fixed part. */
const SHARE = FULL ? 1 : 0.25;
/** The same for two things. Two that are there 12,000 times make 144 million pairs, which take more time than there is. */
const SHARE_OF_TWO = FULL ? 0.2 : 0.1;

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

const keys = Struct.keys(REPEATED);
const longs: ReadonlyArray<Long | undefined> = [
  undefined,
  ...Struct.keys(LONG),
];
/** What each deck has besides the first thing. */
const pairs: ReadonlyArray<
  readonly [string, Repeated, ReadonlyArray<Long | Repeated | undefined>]
> = [
  ...keys.map((many) => ["each long value", many, longs] as const),
  ...keys
    .slice(0, -1)
    .map((many, i) => ["each other one", many, keys.slice(i + 1)] as const),
];
/** Everything that the package can do, done to each deck, with the time in seconds and the reason of a refusal. */
async function every(
  name: string,
  decks: ReadonlyArray<() => ReturnType<typeof deck>>,
) {
  const outcomes = await sideBySide(decks, async (make, i) => {
    const at = path.join(root, `${name}-${String(i)}.pptx`);
    fs.writeFileSync(at, writeZip(make()));
    const { code, memory, out } = await run("deck", "every", root, at);
    fs.rmSync(at);
    const answers = out.split("\n").filter(Boolean);
    expect([code, answers.length]).toEqual([0, 1]);
    const { us, refused } = answerOf(answers[0] ?? "");
    return { memory, seconds: us / 1e6, refused };
  });
  return { rows: outcomes, memory: mostOf(outcomes) };
}

const mostOf = (rows: ReadonlyArray<{ readonly memory: number }>) =>
  Math.max(0, ...rows.map(({ memory }) => memory));
const isRepeated = (what: Long | Repeated | undefined): what is Repeated =>
  what !== undefined && what in REPEATED;
/** With all of these, a slide with a long name has more relations than the limit for names allows, so there are a tenth as many. */
const RELATED: ReadonlySet<Repeated> = new Set([
  "relations",
  "links of a slide",
  "parts of a slide",
]);
const shareOf = (many: Repeated, long: Long | undefined) =>
  long === "name of a slide part" && RELATED.has(many) ? 0.1 : 1;
for (const [what, many, others] of pairs)
  test(`many ${many}, with ${what}`, async () => {
    const { rows } = await every(
      many,
      others.map(
        (other) => () =>
          isRepeated(other)
            ? deck([many, other], undefined, SHARE_OF_TWO)
            : deck([many], other, SHARE * shareOf(many, other)),
      ),
    );
    const part = what === "each other one" ? SHARE_OF_TWO / 0.2 : SHARE;
    const longest = FIXED_SECONDS + (SECONDS - FIXED_SECONDS) * part;
    const slow = rows.flatMap(({ seconds }, i) =>
      seconds > longest
        ? [`${others[i] ?? "nothing"}: ${String(Math.round(seconds))} s`]
        : [],
    );
    expect(slow).toEqual([]);
    const largest = FIXED_MEGABYTES + (MEGABYTES - FIXED_MEGABYTES) * part;
    const large = rows.flatMap(({ memory }, i) => {
      const what = others[i] ?? "nothing";
      const most =
        !FULL && MORE_WITH_FEWER.has(`${many}, ${what}`)
          ? MEGABYTES_WITH_FEWER
          : largest;
      return memory > most ? [`${what}: ${String(Math.round(memory))} MB`] : [];
    });
    expect(large).toEqual([]);
    // A deck that is refused shows nothing about the time that it would take.
    expect(
      rows.flatMap(({ refused }, i) =>
        refused === "" ? [] : [`${others[i] ?? "nothing"}: ${refused}`],
      ),
    ).toEqual([]);
    // By the clock, which other work on the computer slows down. It only ends a program that hangs.
  }, 1_200_000);

/** These count for each other in full, because one of them stands in the file once for each of the other. */
const IN_FULL: ReadonlyArray<ReadonlyArray<Repeated>> = [
  ["slides listed again", "relations"],
  ["slides listed again", "links of a slide"],
  ["slides listed again", "parts of a slide"],
  ["parts", "parts of a slide"],
  ["sections", "zooms on a section"],
];
test("a slide that is listed again and again is looked at once", async () => {
  const { rows, memory } = await every(
    "full",
    IN_FULL.map((many) => () => deck(many, undefined)),
  );
  expect(rows.map(({ refused }) => refused)).toEqual(IN_FULL.map(() => ""));
  expect(rows.filter(({ seconds }) => seconds > SECONDS).length).toBeLessThan(
    1,
  );
  expect(memory).toBeLessThan(MEGABYTES);
}, 200_000);

/** Far more than the limits for a word allow, and less than those for a list. */
const FAR_TOO_LONG = 12_000_000;
/** An archive has room for 65,535 bytes. */
const NAME_TOO_LONG = 60_000;
const COUNTED = [
  "parts",
  "parts of a slide",
  "relations",
  "sections",
  "zooms on a section",
] as const satisfies ReadonlyArray<Repeated>;
for (const long of TOO_LONG)
  test(`a far too long ${long} costs nothing`, async () => {
    const { rows, memory } = await every(
      "word",
      COUNTED.map(
        (many) => () =>
          deck(
            [many],
            long,
            1,
            /^(name|folder)/.test(long) ? NAME_TOO_LONG : FAR_TOO_LONG,
          ),
      ),
    );
    // Nobody shows the ID of a section, so a long one is no reason to refuse a deck.
    const refusal = long === "ID of a section" ? /^$/ : /^TOO_LARGE: .* bytes/;
    for (const { refused } of rows) expect(refused).toMatch(refusal);
    expect(rows.filter(({ seconds }) => seconds > SECONDS).length).toBeLessThan(
      1,
    );
    expect(memory).toBeLessThan(MEGABYTES);
  }, 200_000);

/** What a slide can have much of, as many times as 50 copies fit into the limits of a reader. A deck keeps it once, or packed. */
const COPIED: Readonly<Record<string, ReturnType<typeof deck>>> = {
  "nothing much": deck([], undefined),
  "a zoom on a section with a very long ID": deck(
    [],
    "ID of a section",
    1,
    2_400_000,
  ),
  "many zooms": deck(["zooms on a section"], undefined),
  "many long addresses": deck(["links of a slide"], undefined, 0.04),
  "one very long address": deck([], "address of a link", 1, 150_000),
  "many kinds of 255 bytes": deck(
    ["parts of a slide"],
    "kind of a relation",
    // Each copy gets parts of its own, and an archive has room for 65,534.
    0.05,
  ),
  "parts in a long folder": deck([], "folder of a part"),
  "many paragraphs": deck(["paragraphs"], undefined, 0.3),
};
/**
 * What 40 more copies may take, in MB. A deck holds up to 64 MB of its changed parts unpacked for the next change, and packs the others. The
 * 40 copies with the longest ID have 96 MB of XML. They take 75 to 87 MB, depending on what the first ten left free, and 147 MB when a deck
 * packs nothing.
 */
const FORTY_COPIES = 110;
for (const [what, parts] of Object.entries(COPIED))
  test(`fifty copies of a slide with ${what} stay within what a deck holds`, async () => {
    const at = path.join(root, "copied.pptx");
    fs.writeFileSync(at, writeZip(parts));
    const [cost] = await ask.copies([at]);
    const calls = cost?.calls ?? [];
    expect(calls.map(({ name, refused }) => [name, refused])).toEqual([
      ["open", ""],
      ["10 copies", ""],
      ["50 copies", ""],
      ["finish", ""],
    ]);
    const [, ten, fifty] = calls;
    expect(fifty?.megabytes).toBeLessThan((ten?.megabytes ?? 0) + FORTY_COPIES);
  }, 100_000);

/** Two or ten copies of these take the file past what a reader opens. */
const TOO_MANY: Readonly<Record<string, ReturnType<typeof deck>>> = {
  "a zoom on a section with a far too long ID": deck(
    [],
    "ID of a section",
    1,
    FAR_TOO_LONG,
  ),
  "far too many long addresses": deck(["links of a slide"], undefined),
  "one far too long address": deck([], "address of a link", 1, 4_000_000),
};
for (const [what, parts] of Object.entries(TOO_MANY))
  test(`a copy of a slide with ${what} is refused before the file is too large to open`, async () => {
    const at = path.join(root, "refused.pptx");
    fs.writeFileSync(at, writeZip(parts));
    const [cost] = await ask.copies([at]);
    const [open, ten, ...more] = cost?.calls ?? [];
    expect([open?.refused, more]).toEqual(["", []]);
    expect(ten?.refused).toMatch(/^TOO_LARGE: .* past a limit of its reader/);
    expect(ten?.megabytes).toBeLessThan(MEGABYTES);
  }, 100_000);

/**
 * Twice as many of anything in a deck may take twice as long, and never four times. Each element of the model is there thousands of times,
 * first as it is, then with all of its values different in every copy, and then with one of them. So is each kind of part that leads to
 * others. The program makes every kind of call on each deck, also a copy of a copy and a copy that is deleted again. What takes long is
 * measured again with twice as many. A deck that is refused with many, and not with three, is a fault too, because nobody would know how
 * long it takes. `ONLY=sldId` tries the lists whose name has that in it, and `PIECE=2/8` an eighth of them.
 * The parts that lead to each other are also there as often as the limits and 1 MB of file allow. `packages/pptx/README.md` says what the
 * slowest call and the largest one took then, and no call may take four times as long or more than twice the memory. `MOST=1` asks that
 * of every list instead, which takes hours, and allows no more than the README says. A pull request tries most elements only with all
 * of their values different. It starts with half as many, and finds what grows with the square when it takes twice as long as the full test needs.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { ask } from "./checks.ts";
import type { DeckCost } from "./checks.ts";
import { AS_IT_IS, ELEMENTS, LINKED } from "./decks/many.ts";
import type { Many } from "./decks/many.ts";
import { DECK } from "./decks/model.ts";
import { SOURCES } from "./decks/sources.ts";
import { FULL, sideBySide } from "./size.ts";

const TIMES = FULL ? 4000 : 2000;
/** What takes less isn't measured again. A call on the deck as it is takes 4 ms at most. */
const FEW_MILLISECONDS = FULL ? 30 : 15;
/** Twice as many take about twice as long. The rest is for a busy computer. */
const GROWTH = 2.8;
/** What grows that much at the first look is measured again. It is less, because one look on a busy computer can make a growth look smaller. */
const GROWTH_TO_LOOK_AGAIN = 2.4;
/** What grows that much at the end takes at least so much longer with four times as many. On a busy computer, one of two times can be off. */
const GROWTH_OF_FOUR = 6.2;
const DEEP = process.env["MOST"] !== undefined;
const [, SECONDS = "0", MEGABYTES = "0"] =
  /slowest call [^.]* took ([\d.]+) seconds of processor time, and the largest held (\d+) MB/.exec(
    fs.readFileSync("packages/pptx/README.md", "utf8"),
  ) ?? [];
/** Other computers are slower, or have other work to do. */
const MOST_MILLISECONDS = Number(SECONDS) * 1000 * (DEEP ? 1 : 4);
const MOST_MEGABYTES = Number(MEGABYTES) * (DEEP ? 1 : 2);
const MEGABYTE = 1_000_000;
/** How many different calls the program makes, with `finish` behind them. */
const CALLS = 80;

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

const [piece = 1, pieces = 1] = (process.env["PIECE"] ?? "1/1")
  .split("/")
  .map(Number);
const only = process.env["ONLY"] ?? "";
/** All lists of one element stay together, because each call needs only one of them. */
const elementOf = (name: string) => name.replace(/, different.*/, "");
const EACH = [...ELEMENTS, ...LINKED];
const PLACES = new Map(
  [...new Set(EACH.map(({ name }) => elementOf(name)))].map((name, i) => [
    name,
    i % pieces,
  ]),
);
const LISTS = EACH.filter(
  ({ name, daily = false }) =>
    (FULL || DEEP || !daily) &&
    name.includes(only) &&
    PLACES.get(elementOf(name)) === piece - 1,
);

/** What each deck takes, a few at a time, for all calls or for those with the names. The calls that lead to one of them are there too. */
async function costs(
  decks: ReadonlyArray<Buffer>,
  names: ReadonlyArray<string> = ["all"],
): Promise<ReadonlyArray<DeckCost>> {
  const files = decks.map((deck) => {
    const file = path.join(root, `${crypto.randomUUID()}.pptx`);
    fs.writeFileSync(file, deck);
    return file;
  });
  const out = await ask.deck(files, "cost", names.join(","));
  for (const file of files) fs.rmSync(file);
  return out;
}

/** With how many it starts, so that there can be twice as many. */
const startOf = ({ most, mostChanged = most }: Many) =>
  Math.min(TIMES, Math.floor(mostChanged / 2));

/** Does something with 20 lists at once, in several programs. */
const inGroups = (
  lists: ReadonlyArray<Many>,
  work: (group: ReadonlyArray<Many>) => Promise<void>,
) =>
  sideBySide(
    Array.from({ length: Math.ceil(lists.length / 20) }, (_, i) =>
      lists.slice(i * 20, (i + 1) * 20),
    ),
    work,
  );

/** The calls that a deck with three of something takes, by the name of the list. Three tests need them. */
let taken: Promise<ReadonlyMap<string, ReadonlySet<string>>> | undefined;
const takenCalls = () => (taken ??= askTaken());
async function askTaken() {
  const out = new Map<string, ReadonlySet<string>>();
  await inGroups(LISTS, async (group) => {
    const cost = await costs(group.map(({ make }) => make(3)));
    for (const [i, { name }] of group.entries())
      out.set(
        name,
        new Set(
          cost[i]?.calls
            .filter(({ refused }) => refused === "")
            .map(({ name }) => name),
        ),
      );
  });
  return out;
}

type Call = DeckCost["calls"][number];

/** What a call took, or nothing when it wasn't made. */
const took = (calls: ReadonlyArray<Call> = [], name: string) =>
  calls.find((call) => call.name === name)?.milliseconds ?? 0;

/** The calls that take much more than twice as long with twice as many, and than with a quarter, once that was measured too. */
const growing = (
  half: ReadonlyArray<Call>,
  whole: ReadonlyArray<Call>,
  quarter?: ReadonlyArray<Call>,
  growth = GROWTH,
) =>
  half.flatMap(({ name, milliseconds: before }) => {
    const now = took(whole, name);
    return now < Math.max(growth * before, 2 * FEW_MILLISECONDS) ||
      now < GROWTH_OF_FOUR * took(quarter, name)
      ? []
      : [{ name, before, now }];
  });

/** What each call took at least. */
const least = (some: ReadonlyArray<Call>, others: ReadonlyArray<Call> = []) =>
  some.map((call) => ({
    ...call,
    milliseconds: Math.min(
      call.milliseconds,
      others.find(({ name }) => name === call.name)?.milliseconds ?? Infinity,
    ),
  }));

/** What each call took in the middle of several rounds. */
const middle = (rounds: ReadonlyArray<ReadonlyArray<Call>>) =>
  (rounds[0] ?? []).map((call) => ({
    ...call,
    milliseconds:
      rounds.map((calls) => took(calls, call.name)).toSorted((a, b) => a - b)[
        Math.floor((rounds.length - 1) / 2)
      ] ?? 0,
  }));

const refusedNow = (cost: DeckCost | undefined, taken: ReadonlySet<string>) => {
  const now = new Map(
    cost?.calls.map(({ name, refused }) => [name, refused] as const),
  );
  // Behind a refusal, the calls that follow it aren't there.
  return [...taken].flatMap((name) => {
    const refused = now.get(name) ?? "wasn't made";
    return refused === "" ? [] : [`${name}: ${refused}`];
  });
};

test("the deck as it is takes every call", async () => {
  const [cost] = await costs([AS_IT_IS]);
  expect(cost?.calls.filter(({ refused }) => refused !== "")).toEqual([]);
  expect(cost?.calls.length).toBe(CALLS);
});

/** What has no deck of its own in which a call is taken, and why. */
const REFUSED: ReadonlyArray<readonly [name: string, why: string]> = [
  ["<p:sldId>", "A slide is there once, so the lists of slides stand for it."],
  ["page of notes for all", "Notes of two slides aren't changed from one."],
  ...[
    "slide1.xml <p:cSld>",
    "slide1.xml <p:spTree>",
    "slide1.xml <mc:AlternateContent>",
    "slide1.xml <n:sldZm>",
    "slide1.xml <n:sldZmObj>",
  ].map(
    (name) =>
      [
        name,
        "With each value different, a zoom leads to no slide, and no other deck takes that. The full test has them with the same one too.",
      ] as const,
  ),
];

test("each element of the model can be there three times for each call", async () => {
  const taken = await takenCalls();
  const calls = new Map<string, Set<string>>();
  for (const [name, names] of taken) {
    const element = elementOf(name);
    calls.set(element, (calls.get(element) ?? new Set()).union(names));
  }
  expect(
    [...calls]
      .filter(([, names]) => names.size < CALLS)
      .map(([name]) => name)
      .filter((name) => !REFUSED.some(([known]) => name.includes(known))),
  ).toEqual([]);
}, 300_000);

/** These mean the same to the package as one that the model has, and the last two are names of prefixes. */
const LIKE_OTHERS = new Set(
  "audioCd audioFile quickTimeFile wavAudioFile hlinkMouseOver noAutofit spAutoFit a16 adec".split(
    " ",
  ),
);

test("the model has every element that the package looks for", () => {
  const source = SOURCES.filter(({ name }) => name.includes("/pptx/"))
    .map(({ text }) => text)
    .join("\n");
  const names = [
    ...source.matchAll(/\bk\.\w+, (?:"(\w+)"|\[([^\]]*)\])/g),
  ].flatMap(([, one, several]) =>
    one === undefined
      ? [...(several ?? "").matchAll(/"(\w+)"/g)].map(([, name = ""]) => name)
      : [one],
  );
  const there = Object.values(DECK).join("");
  expect(
    [...new Set(names)]
      .filter((name) => !LIKE_OTHERS.has(name))
      .filter((name) => !new RegExp(`[<: ]${name}[ />=]`).test(there))
      .sort(),
  ).toEqual([]);
});

test("no name that comes from a file is in a table that it could flood", () => {
  // A `Map` of Blood always puts one name in one place, so a file can have thousands that belong in the same one. A number of a part or a
  // place in the XML leaves it too little choice for that, and a `BTreeMap` compares names.
  const tables = SOURCES.flatMap(({ name, text }) =>
    [...text.matchAll(/(?<!BTree)\b(?:Map|Set)\.new<(?!u32|u64)[^>]*>/g)].map(
      ([found]) => `${name}: ${found}`,
    ),
  );
  expect(tables).toEqual([]);
});

test.if(!DEEP)(
  "twice as many of anything never take four times as long",
  async () => {
    const taken = await takenCalls();
    const faults: Array<string> = [];
    await inGroups(LISTS, async (group) => {
      const first = await costs(group.map((list) => list.make(startOf(list))));
      for (const [i, list] of group.entries()) {
        const calls = taken.get(list.name) ?? new Set();
        const refused = refusedNow(first[i], calls);
        if (refused.length > 0)
          faults.push(
            `${list.name}: ${String(startOf(list))} are refused, ${refused.slice(0, 3).join(", ")}`,
          );
        let half = (first[i]?.calls ?? []).filter(
          ({ name, milliseconds }) =>
            calls.has(name) && milliseconds > FEW_MILLISECONDS,
        );
        if (half.length === 0) continue;
        const times = startOf(list) * 2;
        const decks = [
          list.make(times / 2),
          list.make(times),
          list.make(times / 4),
        ] as const;
        const slow = half.map(({ name }) => name);
        const [twice] = await costs([decks[1]], slow);
        const refusedTwice = refusedNow(twice, new Set(slow));
        if (refusedTwice.length > 0)
          faults.push(
            `${list.name}: ${String(times)} are refused, ${refusedTwice.slice(0, 3).join(", ")}`,
          );
        let whole = twice?.calls ?? [];
        let quarter: ReadonlyArray<Call> | undefined;
        // Another program can take the computer for a moment, so what grew too much is measured up to three times. Only those calls are made
        // again, because all of them would take hours on a computer that is so busy that many look slow. These rounds only clear a call. What
        // is left goes to the larger decks below, which judge it.
        let found = growing(half, whole, quarter, GROWTH_TO_LOOK_AGAIN);
        let names = found.map(({ name }) => name);
        for (let left = 2; left > 0 && found.length > 0; left--) {
          half = half.filter(({ name }) => names.includes(name));
          const [less, more, few] = await costs(decks, names);
          half = least(half, less?.calls);
          whole = least(whole, more?.calls);
          quarter = least(few?.calls ?? [], quarter);
          found = growing(half, whole, quarter);
          names = found.map(({ name }) => name);
        }
        if (found.length === 0) continue;
        // A change reads a slide of more than 1 MB again, so its time takes one step up there. What grows too much does so on both sides of
        // it. So the next doubling counts too, or the one before where a deck can't have that many.
        const others =
          times * 2 <= (list.mostChanged ?? list.most)
            ? [decks[0], decks[1], list.make(times * 2)]
            : [list.make(Math.floor(times / 8)), decks[2], decks[0]];
        const rounds: Array<ReadonlyArray<DeckCost>> = [];
        let [few, low, high]: ReadonlyArray<ReadonlyArray<Call>> = [];
        // One round on a busy computer can make any growth look small, so it judges behind four. They can also make it look large, because one
        // core of a processor can be three times as slow as another one. So what still grows gets four more, up to five times. The middle of
        // all rounds counts here and not the shortest time, because a short call can find a fast moment that a long one never gets. What
        // grows with the square stays at four times as long however often it is measured.
        for (let judged = 0; judged < 5 && found.length > 0; judged++) {
          for (let left = 4; left > 0; left--)
            rounds.push(await costs(others, names));
          [few = [], low = [], high = []] = others.map((_, i) =>
            middle(rounds.map((round) => round[i]?.calls ?? [])),
          );
          const still = new Set([
            ...growing(low, high, few).map(({ name }) => name),
            ...high.flatMap(({ name, refused }) =>
              refused === "" ? [] : [name],
            ),
          ]);
          found = found.filter(({ name }) => still.has(name));
        }
        for (const { name, before, now } of found)
          faults.push(
            `${list.name}: ${name} takes ${String(now)} ms with ${String(times)}, and ${String(before)} ms with half. ` +
              `Three decks, each twice as large as the one before, take ${[few, low, high].map((calls) => String(took(calls, name))).join(", ")} ms`,
          );
      }
    });
    expect(faults).toEqual([]);
  },
  3_600_000,
);

test("as many short texts as a slide may have take little more memory than they need", async () => {
  // A list of one paragraph with one piece of text can take the room of several, and a slide has thousands of them.
  const smallest = ELEMENTS.filter(({ name }) =>
    /<p:sp> .* in nothing$/.test(name),
  ).toSorted((a, b) => b.most - a.most);
  const [cost] = await costs(
    smallest.slice(0, 1).map((list) => list.make(list.most)),
  );
  const read = cost?.calls.find(({ name }) => name === "read");
  expect(read?.refused).toBe("");
  expect(read?.megabytes).toBeLessThan(220);
}, 60_000);

test("no call on a deck of 1 MB takes much more than the README says", async () => {
  expect(MOST_MILLISECONDS).toBeGreaterThan(500);
  expect(MOST_MEGABYTES).toBeGreaterThan(100);
  const lists = DEEP ? LISTS : LISTS.filter((list) => LINKED.includes(list));
  const taken = await takenCalls();
  const faults: Array<string> = [];
  const slowest = { milliseconds: 0, line: "" };
  const largest = { megabytes: 0, line: "" };
  await sideBySide(lists, async (list) => {
    // A limit for one call can stop it before those for a part do, so each call counts with the most that it takes.
    const left = new Set(taken.get(list.name));
    for (let times = Math.floor(list.most); left.size > 0 && times > 100;) {
      const file = list.make(times);
      if (file.length > MEGABYTE) {
        times = Math.floor((times * MEGABYTE * 0.98) / file.length);
        continue;
      }
      const [cost] = await costs([file]);
      for (const call of cost?.calls ?? []) {
        const line = `${list.name}: ${String(times)} take ${String(call.milliseconds)} ms and ${String(call.megabytes)} MB for ${call.name}`;
        // A refusal has to come as quickly as an answer.
        if (
          call.milliseconds > MOST_MILLISECONDS ||
          call.megabytes > MOST_MEGABYTES
        )
          faults.push(call.refused === "" ? line : `${line}, which is refused`);
        if (call.milliseconds > slowest.milliseconds)
          Object.assign(slowest, { ...call, line });
        if (call.megabytes > largest.megabytes)
          Object.assign(largest, { ...call, line });
        if (call.refused === "") left.delete(call.name);
      }
      times = Math.floor(times * 0.7);
    }
    if (left.size > 0)
      faults.push(`${list.name}: always refused, ${[...left].join(", ")}`);
  });
  console.log(`Slowest: ${slowest.line}\nLargest: ${largest.line}`);
  expect(faults).toEqual([]);
}, 3_600_000);

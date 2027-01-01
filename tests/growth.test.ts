/**
 * Twice as many of anything may take twice as long, and never four times. Everything that a workbook can have thousands of is there
 * thousands of times, together with what it points at. What takes long is measured with a quarter of them too. When that is less than a
 * seventh of the time, twice as many follow, until the limits refuse the file or it takes seconds, which is the mistake. A list that is
 * searched from its start for each of its own entries shows here without anybody thinking of it. A file that is refused shows nothing, so
 * that is a mistake of its own, unless there can be only one of the thing. `ONLY=font` tries the lists of one element, `SHARE=0/4` one
 * list of four, and `SHOW=1` prints what was measured again. A pull request starts with half as many.
 *
 * A program also makes the same call for each of its own rows on one workbook, and that shows in neither. So a second test repeats each
 * call a thousand times, and none of them may take longer when the file is longer.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { ask } from "./checks.ts";
import type { Cost } from "./checks.ts";
import { FEW_MILLISECONDS, MEASUREMENTS, wrongWith } from "./growth.ts";
import { grown, hasParts, LISTS, namesParts, nameOf } from "./lists.ts";
import type { List } from "./lists.ts";
import { changed, ELEMENTS, VALUES } from "./model.ts";
import { FULL, sideBySide } from "./size.ts";

/** A table has at most 16,384 columns, and a sheet too. */
const TIMES = 16_000;
/** As many parts of the file as that are 60 times as long. */
const TIMES_WITH_PARTS = 4000;
/** A slow search for a sheet or a table takes longer than its parts only when there are more of them. */
const TIMES_NAMED_PARTS = 8000;
/** How much of each list is there at first. What still grows too fast then is measured with more. */
const SHARE_OF_LISTS = FULL ? 1 : 0.5;
const all = ["read", "edit", "rename"] as const;
/** `KIND=rename` tries one of them. */
const kinds = all.filter((kind) => kind === (process.env["KIND"] ?? kind));
type Kind = (typeof all)[number];

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

/** Whether a file with many of these has to be refused. More of them cost nothing more then. */
const isRefused = (
  { element: { name }, long }: List,
  kind: Kind,
  refused: string,
) =>
  // The second one ends the reading.
  refused.includes(` two lists called <${name}`) ||
  // Nobody can use a name that is too long, but it takes no time to find that out.
  (long !== undefined &&
    kind === "edit" &&
    refused.includes(" has a longer name than Excel allows")) ||
  (name === "v" && refused.endsWith(" has two values.")) ||
  (name === "f" && refused.endsWith(" has its formula in the wrong place.")) ||
  // Many sheets that are one part of the file can be read, and none of them can be changed alone.
  (name === "sheet" && kind !== "read" && refused.startsWith("SHARED_SHEET")) ||
  // A workbook with more than 200 formats can be read, and Excel has no room for another one.
  (name === "numFmt" &&
    kind === "edit" &&
    refused.startsWith("TOO_MANY_STYLES")) ||
  // A pivot table that isn't there could name the column, so nothing can be renamed. The list with one target for all of them is measured.
  (name === "Relationship" &&
    kind === "rename" &&
    refused.startsWith("MISSING_PART") &&
    refused.includes("/pivotCache"));

/** The limits for one workbook, and what Excel has room for. */
const isLimit = (refused: string) =>
  refused.startsWith("TOO_LARGE") ||
  refused.includes("has a cell behind the last column") ||
  refused.includes(", which are no cells");

let next = 0;
const written = (list: List, times: number) => {
  const file = path.join(root, `${String(next++)}.xlsx`);
  fs.writeFileSync(file, grown(list, times));
  return file;
};

const mostOf = (list: List) =>
  namesParts(list)
    ? TIMES_NAMED_PARTS
    : hasParts(list)
      ? TIMES_WITH_PARTS
      : TIMES;

/** What is wrong with this list, or nothing. `first` is what the file with `most` of them took, and `files` has those written so far. */
const lookAt = (
  list: List,
  kind: Kind,
  files: Map<number, string>,
  most: number,
  first: Cost,
  note: (line: string) => void,
) =>
  wrongWith(
    {
      measure: async (times) => {
        const file = files.get(times) ?? written(list, times);
        files.set(times, file);
        const [cost] = await ask.cost([file], kind);
        if (!cost) throw new Error("No answer");
        return cost;
      },
      isRefused: (refused) => isRefused(list, kind, refused),
      isLimit,
      note: (line) => {
        note(`${kind} ${nameOf(list)}: ${line}`);
      },
      few: FEW_MILLISECONDS * SHARE_OF_LISTS,
    },
    most,
    first,
  );

const only = process.env["ONLY"];
const [share = 0, shares = 1] = (process.env["SHARE"] ?? "0/1")
  .split("/")
  .map(Number);

test("twice as many of anything never take four times as long", async () => {
  const wrong: Array<string> = [];
  const again: Array<string> = [];
  const waiting = LISTS.filter(
    ({ element: { name } }, i) =>
      (only === undefined || name === only) && i % shares === share,
  );
  const groups = Array.from(
    { length: Math.ceil(waiting.length / 10) },
    (_, i) => waiting.slice(i * 10, (i + 1) * 10),
  );
  await sideBySide(groups, async (group) => {
    // Bun takes longer to write a file than the package to read it, so each is written once for all kinds.
    const sized = group.map((list) => {
      const most = mostOf(list) * SHARE_OF_LISTS;
      return { list, most, files: new Map([[most, written(list, most)]]) };
    });
    const all = sized.flatMap(({ files }) => [...files.values()]);
    const first = new Map<Kind, ReadonlyArray<Cost>>();
    for (const kind of kinds) first.set(kind, await ask.cost(all, kind));
    for (const [i, { list, most, files }] of sized.entries()) {
      for (const kind of kinds) {
        const cost = first.get(kind)?.[i];
        if (!cost) continue;
        const what = await lookAt(list, kind, files, most, cost, (line) =>
          again.push(line),
        );
        if (what !== "") wrong.push(`${kind} ${nameOf(list)}: ${what}`);
      }
      for (const file of files.values()) fs.rmSync(file);
    }
  });
  if (process.env["SHOW"])
    console.log(
      `${String(waiting.length)} lists, measured again:\n${again.join("\n")}`,
    );
  expect(wrong).toEqual([]);
}, 1_800_000);

/** How many times shorter the file is that a long one is compared with. */
const SHORTER = 16;
/** How long each value gets, one after the other. */
const LONGEST = 250_000;
/** What a thousand calls of one kind take in the workbook as it is, and more than they ever take there. */
const FEWEST_MILLISECONDS = 5;
const MANY_CALLS_MILLISECONDS = 50;
/** A call that goes through the whole list takes up to sixteen times as long, and one that doesn't as long as before. */
const SLOWER = 4;
/** The most that a thousand rows of the widest table may hold. */
const MEGABYTES = 700;
/** The calls that the package refuses in every workbook, such as a second value for one cell. Each other kind has to be done in some, or its time says nothing. */
const REFUSED_CALLS = [
  "no sheet",
  "no table",
  "nothing known in a formula",
  "one cell again",
  "one sheet again",
  "rows that are too long",
];

test("no call takes longer when the file is longer", async () => {
  const files = [
    ...LISTS.filter(
      (list) =>
        list.different.length === 0 ||
        hasParts(list) ||
        list.long !== undefined,
    ).map((list) => ({
      name: list.element.name,
      what: nameOf(list),
      file: (times: number) => grown(list, mostOf(list) / times),
    })),
    ...VALUES.map((value) => ({
      name: value.name,
      what: `${value.part} with a long ${value.name} at ${String(value.from)}`,
      file: (times: number) =>
        changed({
          repeat: [],
          times: 1,
          long: [value],
          length: LONGEST / times,
          again: false,
        }),
    })),
  ].filter(
    ({ name }, i) =>
      (only === undefined || name === only) && i % shares === share,
  );
  const wrong: Array<string> = [];
  const again: Array<string> = [];
  const done = new Map<string, number>();
  /** The milliseconds of each kind of call, and the megabytes of all. A file that can't be opened has no calls. */
  const calls = async (file: Buffer) => {
    const name = path.join(root, `${String(next++)}.xlsx`);
    fs.writeFileSync(name, file);
    const [cost] = await ask.cost([name], "calls");
    fs.rmSync(name);
    const found = [...(cost?.found ?? "").matchAll(/([a-z ]+) (\d+) (\d+), /g)];
    for (const [, kind = "", , times] of found)
      done.set(kind, (done.get(kind) ?? 0) + Number(times));
    return {
      megabytes: cost?.megabytes ?? Infinity,
      times: new Map(
        found.map(([, kind = "", time]) => [kind, Number(time)] as const),
      ),
    };
  };
  await sideBySide(files, async (one) => {
    const [long, short] = [one.file(1), one.file(SHORTER)];
    const first = await calls(long);
    if (first.megabytes > MEGABYTES)
      wrong.push(`${one.what}: ${String(first.megabytes)} MB`);
    let slow: ReadonlyArray<readonly [string, number]> = [
      ...first.times,
    ].filter(([, time]) => time > MANY_CALLS_MILLISECONDS);
    const best = new Map<string, number>();
    // Other programs only ever make a measurement longer, so the shortest one of each counts.
    for (let i = 0; i < MEASUREMENTS && slow.length > 0; i += 1) {
      const [shorter, longer] = [await calls(short), await calls(long)];
      slow = slow
        .map(([kind, time]) => {
          const before = shorter.times.get(kind) ?? 0;
          best.set(kind, Math.min(best.get(kind) ?? Infinity, before));
          return [
            kind,
            Math.min(time, longer.times.get(kind) ?? time),
          ] as const;
        })
        .filter(
          ([kind, time]) =>
            time > MANY_CALLS_MILLISECONDS &&
            time >= SLOWER * Math.max(best.get(kind) ?? 0, FEWEST_MILLISECONDS),
        );
      again.push(`${one.what}: ${slow.map(String).join(" ")}`);
    }
    for (const [kind, time] of slow)
      wrong.push(
        `${one.what}: ${kind} take ${String(time)} ms, and ${String(best.get(kind))} ms in a file with a sixteenth of it`,
      );
  });
  if (process.env["SHOW"])
    console.log(
      `${String(files.length)} files, measured again:\n${again.join("\n")}`,
    );
  expect(wrong).toEqual([]);
  if (only === undefined)
    expect(
      [...done.keys()].filter((kind) => done.get(kind) === 0).toSorted(),
    ).toEqual(REFUSED_CALLS);
}, 600_000);

test("the model has every element that the package reads", () => {
  const folders = ["packages/opc/src", "packages/xlsx/src"];
  const source = folders
    .flatMap((folder) =>
      fs.readdirSync(folder).map((name) => `${folder}/${name}`),
    )
    .filter((name) => name.endsWith(".blood") && !name.endsWith("_tests.blood"))
    .map((name) =>
      fs.readFileSync(name, "utf8").replaceAll(/^\s*\/\/.*$/gm, ""),
    )
    .join("\n");
  const read = new Set(
    [...source.matchAll(/(?:name_is\(|next_child\([^"\n]*?, )"(\w+)"/g)].map(
      (found) => found[1] ?? "",
    ),
  );
  const there = new Set(ELEMENTS.map(({ name }) => name.replace(/^.*:/, "")));
  expect([...read].filter((name) => !there.has(name)).sort()).toEqual([]);
});

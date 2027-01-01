/**
 * Small files that ask for a lot of work or memory, because a reader does something for each of many elements with a value that is
 * long. The files aren't written by hand: each element of the model is repeated, together with each value of it made long, so a new
 * product is found without anybody thinking of it. No file is larger than 2 MB, and one that is kept twice for each copy takes 240 MB.
 *
 * Work can also come from two elements that are both repeated, such as every cell going through every merged area. So each two that a
 * workbook can have many of come together in one of the files.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { ask } from "./checks.ts";
import type { Cost } from "./checks.ts";
import { changed, ELEMENTS, VALUES, WORKBOOK } from "./model.ts";
import type { Change, Spot } from "./model.ts";
import { writeZip } from "./zip.ts";

const TIMES = 8000;
const LENGTH = 30_000;
/** What a Worker has besides the memory of its own, and a multiple of what the slowest honest file here takes. */
const MEGABYTES = 100;
const MILLISECONDS = 6000;

/** How often two elements come together, 16 million pairs of them, and how many elements a file repeats at most. */
const COPIES = 4000;
const TOGETHER = 22;
/** About five times what the slowest of these files takes, in which nothing is multiplied. */
const PAIR_MILLISECONDS = 1500;

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

const all = ["read", "edit", "rename"] as const;
/** `KIND=rename` tries one of them. */
const kinds = all.filter((kind) => kind === (process.env["KIND"] ?? kind));
type Kind = (typeof all)[number];
interface Answer extends Cost {
  readonly what: string;
  readonly kind: Kind;
  readonly change: Partial<Change>;
}

const nameOf = ({ part, name, from }: Spot) =>
  `${part} ${name} at ${String(from)}`;
const saying = ({ repeat, long, again }: Change) =>
  [
    ...repeat.map((spot) => `many ${nameOf(spot)}`),
    ...long.map((spot) => `long ${nameOf(spot)}${again ? " again" : ""}`),
  ].join(", ");

let next = 0;
/** What each of these workbooks costs, read and changed. A few of them are on the disk at a time. */
async function costs(
  changes: ReadonlyArray<Partial<Change>>,
  asked: ReadonlyArray<Kind> = kinds,
): Promise<ReadonlyArray<Answer>> {
  const out: Array<Answer> = [];
  const groups: Array<ReadonlyArray<Partial<Change>>> = [];
  const size = Math.max(1, Math.min(40, Math.ceil(changes.length / 8)));
  for (let i = 0; i < changes.length; i += size)
    groups.push(changes.slice(i, i + size));
  const work = async () => {
    for (let group = groups.shift(); group; group = groups.shift()) {
      const files = group.map((change) => {
        const whole = {
          repeat: [],
          times: TIMES,
          long: [],
          length: LENGTH,
          again: false,
          ...change,
        };
        const file = path.join(root, `${String(next++)}.xlsx`);
        fs.writeFileSync(file, changed(whole));
        return { file, change, what: saying(whole) };
      });
      const names = files.map(({ file }) => file);
      for (const kind of asked)
        for (const [i, answer] of (
          await ask.costInWorker(names, kind)
        ).entries()) {
          const { change = {}, what = "" } = files[i] ?? {};
          out.push({ ...answer, kind, change, what });
        }
      for (const file of names) fs.rmSync(file);
    }
  };
  await Promise.all([work(), work()]);
  return out;
}

const tooMuch = (answers: ReadonlyArray<Answer>, most = MILLISECONDS) =>
  answers
    .filter(
      ({ megabytes, milliseconds }) =>
        megabytes > MEGABYTES || milliseconds > most,
    )
    .map(
      ({ kind, what, megabytes, milliseconds, refused }) =>
        `${kind}: ${what}: ${String(megabytes)} MB, ${String(milliseconds)} ms, ${refused}`,
    );

/** What the package finds in the model, and which parts the changes reach. */
const FOUND = {
  read: "2 sheets, 1 names, 1 tables, 2 columns, 20 cells, 9 numbers, 7 texts, 2 others, 1 new errors, 7 formulas, 2 filling, 1 dates, 1 formats, 4 linked",
  edit: " [Content_Types].xml xl/_rels/workbook.xml.rels xl/styles.xml xl/tables/table1.xml xl/workbook.xml xl/worksheets/sheet1.xml xl/worksheets/sheet2.xml xl/worksheets/sheet21.xml",
  rename:
    "xl/tables/table1.xml xl/workbook.xml xl/worksheets/sheet1.xml xl/worksheets/sheet2.xml",
};

test("the model has everything that the package reads", async () => {
  const answers = await costs([{}]);
  expect(answers.map(({ refused, found }) => [refused, found])).toEqual(
    kinds.map((kind) => ["", FOUND[kind]]),
  );
});

test("a formula stops at the limit when its links have long names", async () => {
  const longName = "x".repeat(100_000);
  const file = path.join(root, "links.xlsx");
  // `[1]` stands for the name of the other workbook. All of it would be 130 MB.
  const parts = WORKBOOK.map(({ name, data }) => ({
    name,
    data: data
      .replace("+[1]Prices!A1</definedName>", `${"+[1]!x".repeat(1300)}$&`)
      .replace(/Target="[^"]*"(?= TargetMode="External")/, (target) =>
        name.includes("externalLink1")
          ? `Target="file:///C:/${longName}.xlsx"`
          : target,
      ),
  }));
  fs.writeFileSync(file, writeZip(parts));
  const [answer] = await ask.costInWorker([file], "read");
  expect(answer?.refused).toStartWith("TOO_LARGE: With its names,");
  expect(answer?.megabytes).toBeLessThan(MEGABYTES);
});

test("no element that comes often costs much with a value that is long", async () => {
  // First each long value alone. Those that cut nothing off can go into one file together.
  const long = [false, true].flatMap((again) =>
    VALUES.map((value) => ({
      repeat: [],
      times: 1,
      long: [value],
      length: LENGTH,
      again,
    })),
  );
  const alone = await costs(long);
  const found = tooMuch(alone);
  const minded = long.filter((change) =>
    alone.some(
      ({ what, kind, refused, found }) =>
        what === saying(change) && (refused !== "" || found !== FOUND[kind]),
    ),
  );
  const unminded = [false, true].map((again) =>
    long
      .filter((change) => change.again === again && !minded.includes(change))
      .flatMap((change) => change.long),
  );
  const whole = await costs(
    unminded.map((values, i) => ({ long: values, again: i === 1 })),
  );
  expect(
    whole.map(({ kind, refused, found }) => [refused, found === FOUND[kind]]),
  ).toEqual(whole.map(() => ["", true]));
  // Then each element with all of those.
  const many = ELEMENTS.flatMap((element) =>
    unminded.map((values, i) => ({
      repeat: [element],
      long: values,
      again: i === 1,
    })),
  );
  const together = await costs(many);
  found.push(...tooMuch(together));
  if (process.env["SHOW"] !== undefined) {
    console.log(
      `${String(long.length)} long, ${String(minded.length)} minded, ${String(many.length)} together`,
    );
    const all = [...alone, ...together];
    for (const key of ["megabytes", "milliseconds"] as const)
      for (const one of all.toSorted((a, b) => b[key] - a[key]).slice(0, 12))
        console.log(
          key,
          one[key],
          one.kind,
          one.what.slice(0, 100),
          one.refused.slice(0, 160),
        );
    fs.writeFileSync(
      process.env["SHOW"],
      JSON.stringify({ alone, together }, null, 1),
    );
  }
  expect(found.map((line) => line.slice(0, 400))).toEqual([]);
}, 600_000);

/** Lists in which each two of these elements come together, a quarter of them at a time with another quarter. */
function inPairs(
  spots: ReadonlyArray<Spot>,
  size: number,
): ReadonlyArray<ReadonlyArray<Spot>> {
  const parts = Array.from({ length: Math.ceil(spots.length / size) }, (_, i) =>
    spots.slice(i * size, (i + 1) * size),
  );
  return parts.flatMap((part, i) =>
    i === 0 && parts.length === 1
      ? [part]
      : parts.slice(i + 1).map((other) => [...part, ...other]),
  );
}

for (const kind of kinds)
  test(`no two elements that both come often cost much together: ${kind}`, async () => {
    // Of some elements a file can have only one, and the second is refused.
    const twice = await costs(
      ELEMENTS.map((element) => ({ repeat: [element], times: 2 })),
      [kind],
    );
    const once = new Set(
      twice.flatMap(({ refused, change }) =>
        refused === "" ? [] : (change.repeat ?? []),
      ),
    );
    // Many sheets with one part between them are read one by one, until they take as much as all parts of a file can.
    const many = ELEMENTS.filter(
      (element) =>
        !once.has(element) &&
        !(element.part === "xl/workbook.xml" && element.name === "sheet"),
    );
    const [answers, against]: [Array<Answer>, Array<string>] = [[], []];
    let lists = inPairs(many, TOGETHER / 2);
    while (lists.length > 0) {
      const round = await costs(
        lists.map((repeat) => ({ repeat, times: COPIES })),
        [kind],
      );
      answers.push(...round);
      // Others can't both come often. What comes with them is asked for again without them.
      const refused = round.filter((answer) => answer.refused !== "");
      lists = refused.flatMap(({ change: { repeat = [] } }) =>
        repeat.length > 2 ? inPairs(repeat, Math.ceil(repeat.length / 4)) : [],
      );
      against.push(
        ...refused
          .filter(({ change }) => (change.repeat?.length ?? 0) <= 2)
          .map(({ what, refused }) => `${what}: ${refused}`),
      );
    }
    if (process.env["SHOW"] !== undefined) {
      console.log(
        `${kind}: ${String(many.length)} of ${String(ELEMENTS.length)}, ${String(answers.length)} files, ${String(against.length)} pairs refused`,
      );
      for (const key of ["megabytes", "milliseconds"] as const)
        for (const one of answers
          .toSorted((a, b) => b[key] - a[key])
          .slice(0, 6))
          console.log(key, one[key], one.what.slice(0, 200));
      for (const line of against.slice(0, 40)) console.log(line.slice(0, 300));
    }
    expect(tooMuch(answers, PAIR_MILLISECONDS)).toEqual([]);
  }, 600_000);

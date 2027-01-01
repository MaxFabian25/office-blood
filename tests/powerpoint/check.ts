/**
 * Reads the decks of `decks.ts` before somebody opens them in PowerPoint, and compares the numbers of each chart with its workbook:
 * `bun tests/powerpoint/check.ts DECKS`. It only reads. It starts no program and writes no file.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { DECKS } from "./decks.ts";
import { readDeck } from "./read.ts";

const USAGE = `usage: bun tests/powerpoint/check.ts DECKS [NUMBER ...]
  DECKS    the folder that decks.ts made
  NUMBER   only these decks, such as 06 25`;

export const messageOf = (cause: unknown) =>
  cause instanceof Error ? cause.message : String(cause);

export type Folder = Exclude<ReturnType<typeof openFolder>, string>;
/** The one place of a folder, also behind a link, and the names in it. Everything is read from there. */
export function openFolder(given: string) {
  try {
    // `path.join` takes `link/..` away before anybody follows the link, and so does the plain `realpathSync`.
    const folder = fs.realpathSync.native(given);
    return { folder, names: fs.readdirSync(folder) };
  } catch (cause) {
    return `${given} can't be read as a folder: ${messageOf(cause)}`;
  }
}

/** The decks with these numbers, or all of them. */
export function choose(numbers: ReadonlyArray<string>) {
  const chosen = DECKS.filter(
    ({ file }) => numbers.length === 0 || numbers.includes(file.slice(0, 2)),
  );
  return numbers.length > 0 && chosen.length !== new Set(numbers).size
    ? `The decks have the numbers 01 to ${String(DECKS.length)}.`
    : chosen;
}

/** A deck with its bytes, or nothing when nobody can read it in one way. */
export function readRow(
  { folder, names }: Folder,
  { file, charts }: (typeof DECKS)[number],
) {
  const nothing = (fault: string) => ({ read: undefined, faults: [fault] });
  if (!names.includes(file)) return nothing("It isn't in the folder");
  try {
    const bytes = fs.readFileSync(path.join(folder, file));
    const deck = readDeck(bytes, file.endsWith(".pptm") ? ".pptm" : ".pptx");
    const count = deck.charts.length;
    const outside = deck.charts.filter((x) => x.sheet === undefined).length;
    const faults = [...deck.faults];
    if (count !== (charts?.count ?? 0) || outside !== (charts?.outside ?? 0))
      faults.push(
        `It has ${String(count)} charts, ${String(outside)} of them with a workbook outside, in place of ${String(charts?.count ?? 0)} and ${String(charts?.outside ?? 0)}`,
      );
    return { read: { bytes, deck, count, outside }, faults };
  } catch (cause) {
    return nothing(`It can't be read in one way: ${messageOf(cause)}`);
  }
}

/** What is good about a deck, or its faults. */
function look(
  opened: Folder,
  row: (typeof DECKS)[number],
): string | ReadonlyArray<string> {
  const { read, faults } = readRow(opened, row);
  if (read === undefined || faults.length > 0) return faults;
  const { deck, count, outside } = read;
  return [
    `${String(deck.slides)} ${deck.slides === 1 ? "slide" : "slides"}`,
    ...(count === 0
      ? []
      : [
          `${String(count - outside)} of ${String(count)} charts agree with their workbook`,
        ]),
    ...(outside === 0
      ? []
      : [`and ${String(outside)} have it outside of the deck`]),
  ].join(", ");
}

/** The report, and how the program ends: 0 when all is good, 1 for a fault, and 2 when nothing was read. */
export function check(given: ReadonlyArray<string>) {
  const [place, ...numbers] = given;
  if (place === undefined || place.startsWith("-"))
    return { code: 2, text: USAGE };
  const chosen = choose(numbers);
  if (typeof chosen === "string") return { code: 2, text: chosen };
  const opened = openFolder(place);
  if (typeof opened === "string") return { code: 2, text: opened };
  const results = [
    ...chosen.map((deck) => ({ name: deck.file, said: look(opened, deck) })),
    ...opened.names
      .filter(
        (name) =>
          /\.(?:ppt|pot|pps)/i.test(name) &&
          !DECKS.some(({ file }) => file === name),
      )
      .map((name) => ({
        name,
        said: [`It isn't one of the ${String(DECKS.length)} decks`],
      })),
  ];
  const bad = results.filter(({ said }) => typeof said !== "string").length;
  return {
    code: bad === 0 ? 0 : 1,
    text: [
      ...results.map(({ name, said }) =>
        typeof said === "string"
          ? `${name}: good, ${said}`
          : [`${name}: a fault`, ...said].join("\n  "),
      ),
      bad === 0
        ? `All ${String(results.length)} decks are good.`
        : `${String(bad)} of ${String(results.length)} files have a fault.`,
    ].join("\n"),
  };
}

if (import.meta.main) {
  const { code, text } = check(process.argv.slice(2));
  console[code === 2 ? "error" : "log"](text);
  process.exitCode = code;
}

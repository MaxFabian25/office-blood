/**
 * Writes `alike.blood`, the tables of which names Excel takes for the same. Excel compares names as Windows does, without
 * telling large letters from small ones, so this asks Windows for the key of each of the first 65,536 characters. No Excel starts.
 *
 *     bun tests/excel/alike.ts          says whether the tables are still right
 *     bun tests/excel/alike.ts --write  writes them again
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { windows } from "./excel.ts";

const FILE = path.join(
  import.meta.dirname,
  "../../packages/xlsx/src/alike.blood",
);

const { out, err, code } = await windows(
  "-Command",
  `$compare = [Globalization.CultureInfo]::InvariantCulture.CompareInfo
   $lines = New-Object Text.StringBuilder
   foreach ($c in 0..65535) {
     if ($c -ge 0xd800 -and $c -lt 0xe000) { continue }
     $key = $compare.GetSortKey('x' + [char]$c + 'x', [Globalization.CompareOptions]::IgnoreCase).KeyData
     [void]$lines.Append($c).Append(' ').Append([BitConverter]::ToString($key)).Append("\`n")
   }
   $lines.ToString()`,
);
if (code !== 0) throw new Error(`Windows gave no keys. ${err}`);

/**
 * A key has five fields with a 1 between them: the letters, their accents, and three that this takes as they are. The accents have
 * one number for each letter, which is 2 without any, and several marks behind one letter are added up.
 */
interface Key {
  readonly letters: ReadonlyArray<number>;
  readonly accents: ReadonlyArray<number>;
  readonly rest: string;
}
const read = (written: string): Key => {
  const bytes = written.split("-").map((x) => Number.parseInt(x, 16));
  // The first field ends behind the second x. A letter can have a 1 in its own numbers.
  let from = 2;
  while (
    from < bytes.length &&
    !(
      bytes[from] === bytes[0] &&
      bytes[from + 1] === bytes[1] &&
      bytes[from + 2] === 1
    )
  )
    from += 2;
  const fields: Array<ReadonlyArray<number>> = [bytes.slice(0, from + 2)];
  from += 3;
  for (let i = 0; i < 3; i++) {
    const to = bytes.indexOf(1, from);
    fields.push(bytes.slice(from, to));
    from = to + 1;
  }
  const [letters = [], accents = [], ...rest] = fields;
  return {
    letters: letters.slice(2, -2),
    accents,
    rest: JSON.stringify([rest, bytes.slice(from)]),
  };
};
const keys = new Map(
  out
    .split("\n")
    .map((line) => line.trim().split(" "))
    .map(([c = "", key = ""]) => [Number(c), read(key)] as const),
);
if (keys.size < 63_000)
  throw new Error(`Windows gave ${String(keys.size)} keys.`);

const text = (c: number) => String.fromCharCode(c);
/** A soft hyphen counts for nothing, so its key is that of two letters without anything between them. */
const NONE = keys.get(0xad) ?? read("");
const same = (a: Key, b: Key) => JSON.stringify(a) === JSON.stringify(b);
const isNothing = (k: Key) => same(k, NONE);
/** What a mark adds to the letter before it. */
const markOf = (k: Key) =>
  k.letters.length === 0 && k.accents.length === 1 && k.rest === NONE.rest
    ? (k.accents[0] ?? 2) - 2
    : undefined;

const others = [...keys].filter(([c]) => c >= 0x80);
const nothing = others.filter(([, k]) => isNothing(k)).map(([c]) => c);
const marks = others.flatMap(([c, k]) => {
  const mark = isNothing(k) ? undefined : markOf(k);
  return mark === undefined ? [] : [[c, mark] as const];
});
const markAt = new Map(marks);

/** All others but the large letters of English, which the package makes small by itself. */
const letters = [...keys].filter(
  ([c, k]) =>
    c > 31 && !(c >= 65 && c <= 90) && !isNothing(k) && markOf(k) === undefined,
);
const keyOf = (k: Key) => JSON.stringify(k);
/** The first of all characters with the same key stands for each of them. */
const first = new Map<string, number>();
for (const [c, k] of letters) if (!first.has(keyOf(k))) first.set(keyOf(k), c);
/** The two English letters behind one character, as in `ß` and `æ`. */
const twos = new Map<string, readonly [number, number]>();
for (let a = 97; a < 123; a++)
  for (let b = 97; b < 123; b++)
    twos.set(
      [...(keys.get(a)?.letters ?? []), ...(keys.get(b)?.letters ?? [])].join(),
      [a, b],
    );

/**
 * Letters that Excel takes for their parts though Windows gives the two other keys: some Greek and Tibetan ones, and Hebrew ones with a point
 * inside. Excel was asked about each letter whose keys differ, and takes no other one so.
 */
const PARTED = new Set([
  0x385, 0xf73, 0xf75, 0xf81, 0x1fee, 0xfb1d, 0xfb2a, 0xfb2b, 0xfb2e, 0xfb2f,
  0xfb30, 0xfb31, 0xfb32, 0xfb33, 0xfb34, 0xfb35, 0xfb36, 0xfb38, 0xfb39,
  0xfb3a, 0xfb3b, 0xfb3c, 0xfb3e, 0xfb40, 0xfb41, 0xfb43, 0xfb44, 0xfb46,
  0xfb47, 0xfb48, 0xfb49, 0xfb4a, 0xfb4b, 0xfb4c, 0xfb4d, 0xfb4e,
]);

type Row = readonly [c: number, a: number, b: number, mark: number];
const rows: Array<Row> = [];
for (const [c, k] of letters) {
  if (c < 0x80) continue;
  const parts = text(c)
    .normalize("NFD")
    .split("")
    .map((x) => x.charCodeAt(0));
  const [head = c, ...tail] = parts;
  const mark = tail.reduce((sum, x) => sum + (markAt.get(x) ?? Number.NaN), 0);
  const two = k.rest === NONE.rest ? twos.get(k.letters.join()) : undefined;
  // Only the second letter of the two can have marks in the table.
  const [, one = 2, other = 2] = k.accents;
  if (two !== undefined && one === 2) {
    rows.push([c, two[0], two[1], other - 2]);
    continue;
  }
  const like = first.get(keyOf(k)) ?? c;
  if (like !== c) {
    rows.push([c, like, 0, 0]);
    continue;
  }
  const base = keys.get(head);
  if (parts.length < 2 || Number.isNaN(mark) || base === undefined) continue;
  // Windows takes the parts of some letters for others, such as those of the syllables of Korean.
  const accent = base.accents[1] ?? 2;
  const sum = { ...base, accents: [2, accent + mark] };
  if (!same(sum, k) && !PARTED.has(c)) continue;
  rows.push([c, first.get(keyOf(base)) ?? head, 0, mark]);
}
/** What stands for a character stands for itself, so that one look is enough. */
const rowAt = new Map(rows.map((row) => [row[0], row]));
const settled = rows.map((row): Row => {
  const [c, a, b, mark] = row;
  const next = b === 0 ? rowAt.get(a) : undefined;
  return next === undefined ? row : [c, next[1], next[2], mark + next[3]];
});

const hex = (c: number) => `0x${c.toString(16)}`;
/** As many in one line as fit. */
const lines = (all: ReadonlyArray<string>) => {
  const made: Array<string> = [];
  for (const one of all) {
    const last = made.at(-1);
    if (last !== undefined && last.length + one.length < 150)
      made[made.length - 1] = `${last} ${one},`;
    else made.push(`    ${one},`);
  }
  return made.join("\n");
};
const ranges: Array<[number, number]> = [];
for (const c of nothing) {
  const last = ranges.at(-1);
  if (last !== undefined && last[1] === c - 1) last[1] = c;
  else ranges.push([c, c]);
}
const made = `/// Which characters Excel takes for the same in the names of sheets, tables and columns, beside the large and small letters of English. \`tests/excel/alike.ts\`
/// asked Windows for all of this and wrote it, because Excel compares names as Windows does.
namespace xlsx_blood

/// Those that count for nothing, from the first to the last of each row: the soft hyphen, and all that came after Windows' list was made.
priv const NOTHING: [(u32, u32); ${String(ranges.length)}] = [
${lines(ranges.map(([a, b]) => `(${hex(a)}, ${hex(b)})`))}
]

/// Accents and other marks as characters of their own, each with a number. Several behind one letter count as the sum of theirs.
priv const MARKS: [(u32, u32); ${String(marks.length)}] = [
${lines(marks.map(([c, mark]) => `(${hex(c)}, ${String(mark)})`))}
]

/// A character, the one or two that it is the same as, and the sum of their marks: \`É\` is \`e\` with 12, and \`ß\` is \`ss\`.
priv const PARTS: [(u32, u32, u32, u32); ${String(rows.length)}] = [
${lines(settled.map(([c, a, b, mark]) => `(${hex(c)}, ${hex(a)}, ${hex(b)}, ${String(mark)})`))}
]
`;
const counts = `${String(ranges.length)} rows of characters that count for nothing, ${String(marks.length)} marks and ${String(rows.length)} characters with parts`;
if (process.argv.includes("--write")) {
  fs.writeFileSync(FILE, made);
  console.log(`Wrote ${counts}.`);
} else if (fs.readFileSync(FILE, "utf8") === made)
  console.log(`Right: ${counts}.`);
else {
  console.log("alike.blood differs from what Windows says.");
  process.exitCode = 1;
}

/**
 * Opens the decks of `decks.ts` in PowerPoint for Windows, from Linux under Windows, and compares the numbers of each chart:
 * `bun tests/powerpoint/open.ts DECKS`. `README.md` beside it says what it needs.
 *
 * It copies the decks into a new folder on Windows and writes its pictures and its report there. It closes no program and no file, and
 * deletes nothing. At the end it names what is open, and the person who started it closes that and deletes the folder.
 */
import { randomInt } from "node:crypto";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { inflateSync } from "node:zlib";
import { Schema } from "effect";
import { readZip, writeZip } from "../zip.ts";
import { DECKS } from "./decks.ts";
import { isSame, placeOf, readDeck, shown } from "./read.ts";
import type { Chart, Deck, Value } from "./read.ts";

const POWERSHELL =
  "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe";
/** What "Edit Data" gives for the charts of the old template. */
const OLD = "0xB0D7019E";
/** Short words that can be read in a picture without a doubt. */
const WORDS =
  "apple beach bread chair cloud dance eagle earth field flame fruit glass grape green horse house juice knife lemon lunch maple metal month mouse music night ocean olive paint paper peach piano plant radio river robot round sheep smoke snake sugar table tiger toast tower train truck water wheat zebra".split(
    " ",
  );
/** A new name for the damaged deck of each run, so that an offer to repair an older one never counts for it. */
const newDamaged = () =>
  `cut-${Array.from({ length: 4 }, () => WORDS[randomInt(WORDS.length)]).join("-")}.pptx`;
const USAGE = `usage: bun tests/powerpoint/open.ts DECKS [NUMBER ...] [--limit SECONDS] [--stand-ins FOLDER]
  DECKS        the folder that decks.ts made
  NUMBER       only these decks, such as 06 25
  --limit      how long PowerPoint may take for one answer, 180 seconds without it
  --stand-ins  a folder with an office.ps1 that takes the place of Windows and Office, for the tests`;

/** What somebody has to change before the program can start. */
class CannotStart extends Schema.TaggedError<
  CannotStart,
  { readonly brand: unique symbol }
>()("CannotStart", { message: Schema.String }) {}
const cannotStart = (message: string) => new CannotStart({ message });
const messageOf = (cause: unknown) =>
  cause instanceof Error ? cause.message : String(cause);

function readArguments(given: ReadonlyArray<string>) {
  const plain: Array<string> = [];
  let limit = 180;
  let standIns: string | undefined;
  for (let i = 0; i < given.length; i++) {
    const word = given[i] ?? "";
    if (word === "--limit") limit = Number(given[++i]);
    else if (word === "--stand-ins") standIns = path.resolve(given[++i] ?? "");
    else if (word.startsWith("-")) throw cannotStart(USAGE);
    else plain.push(word);
  }
  const [folder = "", ...numbers] = plain;
  if (folder === "" || !Number.isInteger(limit) || limit < 1)
    throw cannotStart(USAGE);
  let from = "";
  try {
    from = placeOf(folder);
    fs.readdirSync(from);
  } catch (cause) {
    throw cannotStart(
      `${folder} can't be read as a folder: ${messageOf(cause)}`,
    );
  }
  const chosen = DECKS.filter(
    ({ file }) => numbers.length === 0 || numbers.includes(file.slice(0, 2)),
  );
  if (numbers.length > 0 && chosen.length !== new Set(numbers).size)
    throw cannotStart(
      `The decks have the numbers 01 to ${String(DECKS.length)}.`,
    );
  return { from, chosen, limit, standIns };
}

// ---- What open.ps1 writes

const line = <K extends string, A extends Schema.Struct.Fields>(
  kind: K,
  fields: A,
) =>
  Schema.Struct({
    kind: Schema.Literal(kind),
    /** The path of the deck on Windows, or nothing when the line is about the computer. */
    deck: Schema.NullOr(Schema.String),
    ...fields,
  });
const Text = { text: Schema.String };
const Texts = Schema.Array(Schema.String);
const Program = { name: Schema.String, process: Schema.Finite };
/** When a program started, or nothing when Windows keeps that to itself. */
const start = Schema.NullOr(Schema.String);
const Line = Schema.Union([
  /** A program that ran before anything was opened, or one that runs at the end. */
  line("running", Program),
  line("left", Program),
  /** Why a deck wasn't opened: its macros could run. */
  line("macros", Text),
  line("open", { process: Schema.Finite, start, version: Schema.String }),
  line("slides", { count: Schema.Finite }),
  line("picture", { number: Schema.Finite, name: Schema.String }),
  line("chart", {
    number: Schema.Finite,
    /** The number of the error, when "Edit Data" failed. */
    failed: Schema.optionalKey(Schema.String),
    text: Schema.optionalKey(Schema.String),
    cells: Schema.optionalKey(Schema.Record(Schema.String, Schema.String)),
    series: Schema.optionalKey(
      Schema.Array(
        Schema.Struct({
          name: Schema.String,
          categories: Texts,
          values: Texts,
        }),
      ),
    ),
    /** Whether the chart had no series at first. */
    again: Schema.optionalKey(Schema.Boolean),
  }),
  line("dialog", {
    ...Program,
    start,
    title: Schema.String,
    words: Texts,
  }),
  line("memory", { free: Schema.Finite, excels: Schema.Finite }),
  line("fault", Text),
  /** PowerPoint gave no answer to this in time, and the script has ended itself. */
  line("late", Text),
  /** Everything about this deck was asked. */
  line("done", {}),
  line("end", {}),
]);
type Line = typeof Line.Type;
type Of<K extends Line["kind"]> = Extract<Line, { readonly kind: K }>;
const decode = Schema.decodeUnknownSync(Schema.fromJsonString(Line), {
  onExcessProperty: "error",
});

class Answer {
  readonly lines: ReadonlyArray<Line>;
  constructor(lines: ReadonlyArray<Line>) {
    this.lines = lines;
  }
  of<K extends Line["kind"]>(kind: K): ReadonlyArray<Of<K>> {
    return this.lines.filter((one): one is Of<K> => one.kind === kind);
  }
  about(deck: string | null) {
    return new Answer(this.lines.filter((one) => one.deck === deck));
  }
  get faults() {
    return [
      ...this.of("fault").map(({ text }) => text),
      ...this.of("late").map(
        ({ text }) => `PowerPoint gave no answer when it was asked ${text}`,
      ),
    ];
  }
}

// ---- Windows

/** PowerShell, and how both sides call the same file. */
interface Machine {
  readonly start: ReadonlyArray<string>;
  readonly cwd: string;
  readonly theirs: (file: string) => string;
  readonly slash: string;
  readonly temp: string;
  readonly office: string;
}
const spoken = (command: ReadonlyArray<string>, cwd: string) => {
  const { stdout, stderr, exitCode } = Bun.spawnSync([...command], { cwd });
  const out = stdout.toString().trim();
  if (exitCode !== 0 || out === "")
    throw cannotStart(
      `${command[0] ?? ""} gave no answer. ${stderr.toString()}`,
    );
  return out;
};
function findMachine(standIns: string | undefined): Machine {
  const native = standIns === undefined ? null : Bun.which("pwsh");
  if (native === null && !fs.existsSync(POWERSHELL))
    throw cannotStart(
      standIns === undefined
        ? "This needs Windows with PowerPoint, and runs in Linux under it."
        : "This needs PowerShell.",
    );
  const cwd = native === null ? "/mnt/c/Windows" : "/";
  const start = [native ?? POWERSHELL, "-NoProfile", "-NonInteractive"];
  const theirs = (file: string) =>
    native === null ? spoken(["wslpath", "-w", file], cwd) : file;
  const temp = spoken([...start, "-Command", "[IO.Path]::GetTempPath()"], cwd);
  return {
    start,
    cwd,
    theirs,
    slash: native === null ? "\\" : "/",
    temp: native === null ? spoken(["wslpath", "-u", temp], cwd) : temp,
    office: theirs(standIns ?? import.meta.dirname),
  };
}

type Job =
  | { readonly job: "look" }
  | { readonly job: "words" }
  | {
      readonly job: "open";
      readonly decks: ReadonlyArray<{
        readonly path: string;
        readonly hasMacros: boolean;
        readonly charts: ReadonlyArray<{
          readonly number: number;
          readonly slide: number;
          readonly id: number;
          readonly sheet: string | null;
          readonly cells: ReadonlyArray<string>;
        }>;
      }>;
    };

/**
 * Runs open.ps1 once. Its job and its answer go into `folder`. It throws only before the script has started, and later each failure is in
 * `broken`, because decks may be open by then.
 */
async function ask(machine: Machine, folder: string, limit: number, job: Job) {
  const at = (name: string) => path.join(folder, name);
  const written = at(`${job.job}-answer.jsonl`);
  fs.writeFileSync(written, "", { flag: "wx" });
  fs.writeFileSync(
    at(`${job.job}.json`),
    JSON.stringify({ ...job, limit, answer: machine.theirs(written) }),
    { flag: "wx" },
  );
  const child = Bun.spawn(
    [
      ...machine.start,
      "-ExecutionPolicy",
      "Bypass",
      "-File",
      machine.theirs(path.join(import.meta.dirname, "open.ps1")),
      "-Job",
      machine.theirs(at(`${job.job}.json`)),
      "-Office",
      machine.office,
    ],
    { cwd: machine.cwd, stdio: ["ignore", "ignore", "pipe"] },
  );
  const [error] = await Promise.all([
    new Response(child.stderr).text(),
    child.exited,
  ]);
  const lines: Array<Line> = [];
  let unread: string | undefined;
  let text = "";
  try {
    text = fs.readFileSync(written, "utf8");
  } catch (cause) {
    unread = `The answer is gone: ${messageOf(cause)}`;
  }
  // A script that was cut off can leave half a line, which the last piece has.
  for (const one of text.split("\n").slice(0, -1))
    try {
      lines.push(decode(one));
    } catch (cause) {
      unread ??= `A line of the answer can't be read: ${messageOf(cause)}`;
    }
  const answer = new Answer(lines);
  return {
    answer,
    broken:
      unread ??
      (answer.of("end").length + answer.of("late").length === 0 ||
      !text.endsWith("\n")
        ? `The script broke off. ${error.trim()}`
        : undefined),
  };
}

// ---- What is good and what isn't

interface Row {
  readonly title: string;
  readonly faults: Array<string>;
  /** What nobody could check, which is neither good nor a fault. */
  readonly unchecked: Array<string>;
  readonly notes: Array<string>;
}
const newRow = (title: string): Row => ({
  title,
  faults: [],
  unchecked: [],
  notes: [],
});
/** A deck that PowerPoint is asked to open. */
interface Good {
  readonly row: Row;
  readonly deck: Deck;
  readonly bytes: Buffer;
  readonly isOld: boolean;
}

/** Reads the decks that were asked for. What is compared and what PowerPoint opens are these bytes. */
function readDecks(from: string, chosen: typeof DECKS) {
  const rows: Array<Row> = [];
  const good: Array<Good> = [];
  for (const { file, charts } of chosen) {
    const row = newRow(file);
    rows.push(row);
    const place = path.join(from, file);
    if (!fs.existsSync(place)) {
      row.faults.push("It isn't in the folder");
      continue;
    }
    try {
      const bytes = fs.readFileSync(place);
      const deck = readDeck(bytes, file.endsWith(".pptm") ? ".pptm" : ".pptx");
      const outside = deck.charts.filter((x) => x.sheet === undefined).length;
      row.faults.push(...deck.faults);
      if (
        deck.charts.length !== (charts?.count ?? 0) ||
        outside !== (charts?.outside ?? 0)
      )
        row.faults.push("It has other charts than it should have");
      if (row.faults.length === 0)
        good.push({ row, deck, bytes, isOld: charts?.isOld === true });
      else
        row.faults.push(
          "PowerPoint didn't open it, because of that. check.ts says more",
        );
    } catch (cause) {
      row.faults.push(
        `It can't be read in one way, so PowerPoint didn't open it: ${messageOf(cause)}`,
      );
    }
  }
  return { rows, good };
}

const valueOf = (text: string): Value | undefined => {
  const [, kind, rest = ""] = /^(\w+)(?::([^]*))?$/.exec(text) ?? [];
  if (kind === "nothing") return null;
  if (kind === "text") return rest;
  if (kind === "truth") return rest === "true";
  const number = Number(rest);
  return kind === "number" && rest !== "" && Number.isFinite(number)
    ? number
    : undefined;
};

/** Where PowerPoint or the workbook behind "Edit Data" has something else than the file. */
function compareChart(chart: Chart, seen: Of<"chart">): ReadonlyArray<string> {
  const faults: Array<string> = [];
  const series = seen.series ?? [];
  if (series.length !== chart.series.length)
    faults.push(
      `PowerPoint shows ${String(series.length)} series, and the file has ${String(chart.series.length)}`,
    );
  for (const [i, x] of chart.series.entries()) {
    const other = series[i];
    for (const [what, own, there] of [
      ["name", x.name, other === undefined ? undefined : [other.name]],
      ["categories", x.categories, other?.categories],
      ["values", x.values, other?.values],
    ] as const) {
      if (own === undefined) continue;
      const where = `series ${String(i + 1)}, ${what}`;
      if (there !== undefined && there.length !== own.values.length)
        faults.push(
          `${where}: PowerPoint shows ${String(there.length)}, and the file has ${String(own.values.length)}`,
        );
      for (const [k, here] of own.values.entries()) {
        const place = own.cells[k] ?? "";
        const sides: ReadonlyArray<readonly [string, string | undefined]> = [
          ...(there === undefined ? [] : [["PowerPoint", there[k]] as const]),
          [`${place} under "Edit Data"`, seen.cells?.[place]],
        ];
        for (const [who, text] of sides) {
          const value = text === undefined ? undefined : valueOf(text);
          if (value === undefined || !isSame(value, here))
            faults.push(
              `${where}: the file has ${shown(here)}, and ${who} has ${value === undefined ? (text ?? "no answer") : shown(value)}`,
            );
        }
      }
    }
  }
  return faults;
}

/** Whether a file is a whole PNG, with each of its points. */
export function isPicture(bytes: Buffer): boolean {
  try {
    if (!bytes.subarray(0, 8).equals(Buffer.from("89504e470d0a1a0a", "hex")))
      return false;
    const chunks: Array<{ readonly kind: string; readonly data: Buffer }> = [];
    for (let at = 8; at < bytes.length;) {
      const end = at + 8 + bytes.readUInt32BE(at);
      if (
        Bun.hash.crc32(bytes.subarray(at + 4, end)) !== bytes.readUInt32BE(end)
      )
        return false;
      chunks.push({
        kind: bytes.toString("latin1", at + 4, at + 8),
        data: bytes.subarray(at + 8, end),
      });
      at = end + 4;
    }
    const head = chunks[0];
    if (head?.kind !== "IHDR" || chunks.at(-1)?.kind !== "IEND") return false;
    const width = head.data.readUInt32BE(0);
    const height = head.data.readUInt32BE(4);
    const [depth = 0, color = 0, , , woven] = head.data.subarray(8);
    const samples = new Map([
      [0, 1],
      [2, 3],
      [3, 1],
      [4, 2],
      [6, 4],
    ]).get(color);
    // PowerPoint writes none whose lines are woven.
    if (samples === undefined || woven !== 0) return false;
    const points = inflateSync(
      Buffer.concat(
        chunks.filter(({ kind }) => kind === "IDAT").map(({ data }) => data),
      ),
    );
    const stride = 1 + Math.ceil((width * depth * samples) / 8);
    if (width === 0 || height === 0 || points.length !== stride * height)
      return false;
    // Each line starts with its filter, and there are five.
    for (let at = 0; at < points.length; at += stride)
      if ((points[at] ?? 5) > 4) return false;
    return true;
  } catch {
    return false;
  }
}

/** How somebody calls the program of a process. */
const programName = (name: string) =>
  name === "EXCEL" ? "Excel" : "PowerPoint";

function judge({ row, deck, isOld }: Good, answer: Answer, folder: string) {
  const slides = answer.of("slides")[0]?.count;
  const risk = answer.of("macros")[0]?.text;
  if (risk !== undefined) {
    row.unchecked.push(`Not opened, because its macros could run: ${risk}`);
    return;
  }
  for (const { name, title, words } of answer.of("dialog"))
    row.faults.push(
      `${programName(name)} says, in "${title}": ${words.join(" / ") || "(no words)"}`,
    );
  row.faults.push(...answer.faults);
  if (answer.lines.length === 0) {
    row.faults.push("PowerPoint didn't open it, because the program stopped");
    return;
  }
  if (slides === undefined || answer.of("done").length === 0)
    row.faults.push("PowerPoint didn't say everything about it");
  if (slides === undefined) return;
  if (slides !== deck.slides)
    row.faults.push(
      `PowerPoint shows ${String(slides)} slides, and the file has ${String(deck.slides)}`,
    );
  for (let i = 1; i <= deck.slides; i++) {
    const picture = answer.of("picture").find(({ number }) => number === i);
    const file = path.join(folder, picture?.name ?? "");
    if (
      picture === undefined ||
      !fs.existsSync(file) ||
      !isPicture(fs.readFileSync(file))
    )
      row.faults.push(`Slide ${String(i)} has no whole picture`);
  }
  let compared = 0;
  for (const [i, chart] of deck.charts.entries()) {
    if (chart.sheet === undefined) continue;
    const title = `Chart ${String(i + 1)}, "${chart.name}" on slide ${String(chart.slide)}`;
    const seen = answer.of("chart").find(({ number }) => number === i + 1);
    if (seen === undefined)
      row.faults.push(`${title}: "Edit Data" wasn't compared`);
    else if (seen.failed !== undefined) {
      if (isOld && seen.failed === OLD)
        row.unchecked.push(
          `${title}: "Edit Data" fails with ${OLD}, as it does for Microsoft's own template, so its numbers weren't compared.`,
        );
      else row.faults.push(`${title}: "Edit Data" fails: ${seen.text ?? ""}`);
    } else {
      const wrong = compareChart(chart, seen);
      row.faults.push(...wrong.map((text) => `${title}, ${text}`));
      if (wrong.length === 0) compared++;
      if (seen.again === true)
        row.notes.push(
          `${title}: it came back without any series, and was asked again after 2 seconds`,
        );
    }
  }
  const outside = deck.charts.filter(({ sheet }) => sheet === undefined).length;
  if (deck.charts.length > 0)
    row.notes.push(
      `Of ${String(deck.charts.length)} charts, ${String(compared)} agree in the file, in PowerPoint and under "Edit Data"${outside === 0 ? "" : `, and ${String(outside)} have their workbook outside of the deck`}.`,
    );
}

/** PowerPoint's offer to repair a deck, in English and Danish. */
const OFFERS = [
  /^[^\\/]*?PowerPoint found a problem with (?:the |its )?content in (.+?)\.?\s+PowerPoint can (?:attempt|try) to repair the presentation/i,
  /^[^\\/]*?PowerPoint (?:fandt|har fundet) et problem med indhold(?:et)? i (.+?)\.?\s+PowerPoint kan (?:forsøge|prøve) at reparere præsentationen/i,
];
/**
 * Whether a dialog offers to repair the deck with this path. It has to be the whole offer with the name of this deck, so no name of a folder
 * counts, and no other deck that somebody opens meanwhile.
 */
export function isAboutContent(
  words: ReadonlyArray<string>,
  deck: string,
): boolean {
  const text = words.join(" ").replaceAll(/\s+/g, " ");
  // A name that goes over two lines gets a space in the picture.
  const plain = (name: string) =>
    name.toLowerCase().replaceAll(/["'“”„\s]/g, "");
  const own = plain(path.win32.basename(deck));
  return OFFERS.some((offer) => {
    const named = offer.exec(text)?.[1];
    return named !== undefined && [plain(deck), own].includes(plain(named));
  });
}

/** One process, also when Windows gives its ID to another one later. Nothing when nobody knows when it started. */
const identity = (x: {
  readonly process: number;
  readonly start: string | null;
}) => (x.start === null ? undefined : `${String(x.process)} ${x.start}`);

/** PowerPoint has to notice a damaged deck, or its silence about the others means nothing. */
function judgeDamaged(
  row: Row,
  answer: Answer,
  deck: string,
  own: ReadonlySet<string | undefined>,
) {
  if (answer.lines.length === 0) {
    row.unchecked.push("It wasn't opened, because the program stopped before");
    return;
  }
  // Only the PowerPoint that has the other decks can say something about this one.
  const isOwn = (x: Of<"dialog">) =>
    x.name === "POWERPNT" && identity(x) !== undefined && own.has(identity(x));
  const dialogs = answer.of("dialog");
  for (const x of dialogs)
    row.notes.push(
      `${programName(x.name)}${isOwn(x) || x.name === "EXCEL" ? "" : ", one that has none of these decks,"} says: ${x.words.join(" / ") || "(no words)"}`,
    );
  if (answer.of("open").length > 0)
    row.faults.push(
      "PowerPoint showed it, so this program wouldn't notice a damaged deck",
    );
  else if (
    !dialogs.some(
      (x) =>
        isOwn(x) &&
        isAboutContent(
          x.words.filter((word) => word !== x.title),
          deck,
        ),
    )
  )
    row.unchecked.push(
      "PowerPoint doesn't offer to repair this deck, so nobody knows whether PowerPoint noticed the damage",
    );
  row.faults.push(...answer.faults);
}

/** The same deck with the end of its first slide cut off. */
function damaged(file: Buffer) {
  const entries = readZip(file);
  const slide = entries.find(({ name }) =>
    /^ppt\/slides\/[^/]+\.xml$/.test(name),
  );
  return writeZip(
    entries
      .filter(({ name }) => !name.endsWith("/"))
      .map((entry) => ({
        name: entry.name,
        data: entry === slide ? entry.bytes().subarray(0, -12) : entry.bytes(),
      })),
  );
}

// ---- The report

function write(
  rows: ReadonlyArray<Row>,
  faults: ReadonlyArray<string>,
  notes: ReadonlyArray<string>,
) {
  const list = (word: string, all: ReadonlyArray<string>) =>
    all.map((text) => `- ${word}${text}`);
  return [
    "# What PowerPoint said about the decks",
    ...rows.map((row) =>
      [
        `## ${row.title}: ${row.faults.length > 0 ? "a fault" : row.unchecked.length > 0 ? "not fully checked" : "good"}`,
        "",
        ...list("Fault: ", row.faults),
        ...list("Not checked: ", row.unchecked),
        ...list("", row.notes),
      ]
        .join("\n")
        .trim(),
    ),
    [
      "## The computer",
      "",
      ...list("Fault: ", faults),
      ...list("", notes),
    ].join("\n"),
    "",
  ].join("\n\n");
}

async function main(given: ReadonlyArray<string>): Promise<number> {
  const { from, chosen, limit, standIns } = readArguments(given);
  const { rows, good } = readDecks(from, chosen);
  const machine = findMachine(standIns);
  const faults: Array<string> = [];
  const notes: Array<string> = [];

  // This comes before anything is written on Windows.
  const first = fs.mkdtempSync(path.join(tmpdir(), "office-blood-look-"));
  const look = await ask(machine, first, limit, { job: "look" });
  const before = look.answer.of("running");
  const wrong = [...look.answer.faults, look.broken].filter(
    (x) => x !== undefined,
  );
  if (before.length > 0 || wrong.length > 0)
    throw cannotStart(
      `${
        before.length > 0
          ? `This is open: ${before.map(({ name, process }) => `${name} with the ID ${String(process)}`).join(", ")}. Close PowerPoint and Excel first.`
          : `The computer can't be asked: ${wrong.join(" ")}`
      } Nothing was opened or changed on Windows. The folder ${first} on Linux can go.`,
    );
  const root = fs.mkdtempSync(path.join(machine.temp, "office-blood-decks-"));
  const there = machine.theirs(root);
  console.log(`The copies of the decks are in ${there}.`);

  const [source] = good
    .filter(({ deck }) => !deck.hasMacros)
    .toSorted((a, b) => a.bytes.length - b.bytes.length);
  const damagedName = newDamaged();
  const last = newRow("a deck with a damaged slide");
  const copies = [
    ...good.map(({ row, bytes, deck }) => ({
      name: row.title,
      bytes,
      hasMacros: deck.hasMacros,
      charts: deck.charts,
    })),
    // It comes last, because its dialog holds up PowerPoint.
    ...(source === undefined
      ? []
      : [
          {
            name: damagedName,
            bytes: damaged(source.bytes),
            hasMacros: false,
            charts: [],
          },
        ]),
  ].map(({ name, bytes, hasMacros, charts }) => {
    const folder = path.join(
      root,
      name === damagedName ? "damaged" : name.slice(0, 2),
    );
    fs.mkdirSync(folder);
    fs.writeFileSync(path.join(folder, name), bytes, { flag: "wx" });
    return {
      name,
      bytes,
      hasMacros,
      charts,
      folder,
      path: [there, path.basename(folder), name].join(machine.slash),
    };
  });
  if (source === undefined)
    last.unchecked.push("No deck was good enough to damage a copy of it");

  const asked = await ask(machine, root, limit, {
    job: "open",
    decks: copies.map(({ path: place, hasMacros, charts }) => ({
      path: place,
      hasMacros,
      charts: charts.map((chart, i) => ({
        number: i + 1,
        slide: chart.slide,
        id: chart.id,
        sheet: chart.sheet ?? null,
        cells: [
          ...new Set(
            chart.series.flatMap((x) => [
              ...(x.name?.cells ?? []),
              ...x.categories.cells,
              ...x.values.cells,
            ]),
          ),
        ],
      })),
    })),
  });
  const { answer, broken } = asked;
  const own = new Set(answer.of("open").map((x) => identity(x)));
  for (const [i, { name, bytes, folder, path: place }] of copies.entries()) {
    const about = answer.about(place);
    const one = good[i];
    const row = one?.row ?? last;
    // Somebody can move or lock a file at any moment, and the other decks still count.
    try {
      if (one === undefined) judgeDamaged(last, about, place, own);
      else judge(one, about, folder);
      if (!fs.readFileSync(path.join(folder, name)).equals(bytes))
        row.faults.push(
          "Its copy was changed and saved while the program ran. The change is in the copy",
        );
    } catch (cause) {
      row.faults.push(
        `Its copy or its pictures can't be read any more: ${messageOf(cause)}`,
      );
    }
  }

  const computer = answer.about(null);
  faults.push(...computer.faults, ...(broken === undefined ? [] : [broken]));
  for (const { name, process } of computer.of("running"))
    faults.push(
      `${name} with the ID ${String(process)} came before the first deck, so nothing was opened`,
    );
  if (answer.of("late").length > 0) {
    try {
      const words = await ask(machine, root, limit, { job: "words" });
      for (const { name, title, words: said } of words.answer.of("dialog"))
        notes.push(
          `While PowerPoint gave no answer, ${programName(name)} said, in "${title}": ${said.join(" / ") || "(no words)"}`,
        );
      if (words.broken !== undefined) faults.push(words.broken);
    } catch (cause) {
      faults.push(`Nobody could ask for the open dialogs: ${messageOf(cause)}`);
    }
  }
  const version = answer.of("open")[0]?.version;
  if (version !== undefined) notes.push(`PowerPoint is ${version}.`);
  const memory = answer.of("memory");
  const least = memory.toSorted((a, b) => a.free - b.free)[0];
  if (least !== undefined)
    notes.push(
      `At least ${String(least.free)} GB of memory were free, and at most ${String(Math.max(...memory.map(({ excels }) => excels)))} Excel ran at once.`,
    );
  const left = answer.of("left");
  notes.push(
    left.length === 0
      ? "Nobody asked what is open now. Look for PowerPoint and Excel."
      : `This is open now: ${left.map(({ name, process }) => `${name} with the ID ${String(process)}`).join(", ")}.`,
    `Look at each window and close it. The copies, pictures and this report are in ${there}. Save what you changed there somewhere else, and then delete that folder, and ${first} on Linux.`,
  );

  const all = [...rows, last];
  try {
    fs.writeFileSync(path.join(root, "report.md"), write(all, faults, notes), {
      flag: "wx",
    });
  } catch (cause) {
    faults.push(`This report couldn't be saved: ${messageOf(cause)}`);
  }
  console.log(`\n${write(all, faults, notes)}`);
  if (faults.length > 0 || all.some((row) => row.faults.length > 0)) return 1;
  return all.some((row) => row.unchecked.length > 0) ? 3 : 0;
}

if (import.meta.main)
  try {
    process.exitCode = await main(process.argv.slice(2));
  } catch (cause) {
    console.error(cause instanceof CannotStart ? cause.message : cause);
    process.exitCode = 2;
  }

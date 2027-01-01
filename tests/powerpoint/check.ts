/**
 * Opens the decks of `decks.ts` in PowerPoint for Windows, from Linux under Windows, and compares the numbers of each chart:
 * `bun tests/powerpoint/check.ts DECKS RESULTS`. `README.md` beside it says what it needs and what each outcome means.
 *
 * It never ends a program by force, and it closes only what it shows to be its own and unchanged. What stays open, it names.
 */
import { createHash, randomUUID } from "node:crypto";
import * as fs from "node:fs";
import * as path from "node:path";
import { readZip, writeZip } from "../zip.ts";
import { Schema } from "effect";
import { Answer, Ledger } from "./answer.ts";
import type { Program } from "./answer.ts";
import { DECKS } from "./decks.ts";
import { isSame, readDeck, shown } from "./read.ts";
import type { Chart, Deck, Value } from "./read.ts";

const POWERSHELL =
  "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe";
const SCRIPTS = ["check.ps1", "office.ps1"];
/** What "Edit Data" gives for the charts of the old template, in every deck that comes from it. */
const OLD = "0xB0D7019E";
const USAGE = `usage: bun tests/powerpoint/check.ts DECKS RESULTS [NUMBER ...] [--limit SECONDS] [--stand-ins FOLDER]
  DECKS      the folder that decks.ts made
  RESULTS    a folder that isn't there yet, for the report and the pictures
  NUMBER     only these decks, such as 06 25
  --limit    how long one opening may take, 600 seconds without it
  --stand-ins  a folder with an office.ps1 that takes the place of Windows and Office, for the tests`;

/** What somebody has to change before the check can start. */
class CannotStart extends Schema.TaggedError<
  CannotStart,
  { readonly brand: unique symbol }
>()("CannotStart", { message: Schema.String }) {}
const cannotStart = (message: string) => new CannotStart({ message });

function readArguments(given: ReadonlyArray<string>) {
  const plain: Array<string> = [];
  let limit = 600;
  let standIns: string | undefined;
  for (let i = 0; i < given.length; i++) {
    const word = given[i] ?? "";
    if (word === "--limit") limit = Number(given[++i]);
    else if (word === "--stand-ins") standIns = path.resolve(given[++i] ?? "");
    else if (word.startsWith("-")) throw cannotStart(USAGE);
    else plain.push(word);
  }
  const [from, to, ...numbers] = plain;
  if (
    from === undefined ||
    to === undefined ||
    !Number.isInteger(limit) ||
    limit < 1
  )
    throw cannotStart(USAGE);
  const chosen = DECKS.filter(
    ({ file }) => numbers.length === 0 || numbers.includes(file.slice(0, 2)),
  );
  if (numbers.length > 0 && chosen.length !== new Set(numbers).size)
    throw cannotStart("The decks have the numbers 01 to 27.");
  if (!fs.statSync(from, { throwIfNoEntry: false })?.isDirectory())
    throw cannotStart(`${from} isn't a folder.`);
  if (fs.existsSync(to))
    throw cannotStart(`${to} is there already. Name a new folder.`);
  if (
    !fs
      .statSync(path.dirname(path.resolve(to)), { throwIfNoEntry: false })
      ?.isDirectory()
  )
    throw cannotStart(`The folder around ${to} isn't there.`);
  if (
    standIns !== undefined &&
    !fs.existsSync(path.join(standIns, "office.ps1"))
  )
    throw cannotStart(`${standIns} has no office.ps1.`);
  return { from, to: path.resolve(to), chosen, limit, standIns };
}

const messageOf = (cause: unknown) =>
  cause instanceof Error ? cause.message : String(cause);

/** PowerShell, and how both sides call the same file. */
interface Machine {
  readonly start: ReadonlyArray<string>;
  readonly cwd: string;
  readonly theirs: (file: string) => string;
  /** A folder of this run, as we call it and as Windows does. */
  readonly root: string;
  readonly slash: string;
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
  const temp = spoken([...start, "-Command", "[IO.Path]::GetTempPath()"], cwd);
  const ours = (file: string) =>
    native === null ? spoken(["wslpath", "-u", file], cwd) : file;
  const theirs = (file: string) =>
    native === null ? spoken(["wslpath", "-w", file], cwd) : file;
  const root = fs.mkdtempSync(path.join(ours(temp), "office-blood-decks-"));
  for (const name of SCRIPTS)
    fs.copyFileSync(
      path.join(import.meta.dirname, name),
      path.join(root, name),
    );
  return {
    start,
    cwd,
    theirs,
    root,
    slash: native === null ? "\\" : "/",
    office: theirs(standIns ?? root),
  };
}

interface Job {
  readonly job: "look" | "program" | "double-click";
  /** What the report calls this opening. */
  readonly from: string;
  readonly deck?: { readonly name: string; readonly bytes: Buffer };
  readonly charts?: ReadonlyArray<Chart>;
  readonly hasSettings?: boolean;
}

/** One opening, with its folder and the copy of the deck in it. */
interface Kept {
  readonly from: string;
  readonly work: string;
  readonly deck: Job["deck"];
}

/** What is in the folder of an opening that the check didn't put there, or nothing. */
function changeOf({ work, deck }: Kept): string | undefined {
  try {
    const strange = fs
      .readdirSync(work)
      .filter(
        (name) =>
          name !== deck?.name &&
          !/^(?:job\.json|answer\.jsonl|slide-\d+\.png)$/.test(name),
      );
    if (strange.length > 0)
      return `${strange.join(", ")} came into the folder of its copy, so that folder stays`;
    if (
      deck !== undefined &&
      !fs.readFileSync(path.join(work, deck.name)).equals(deck.bytes)
    )
      return "its copy was changed and saved, so it stays";
    return undefined;
  } catch (cause) {
    return `its copy can't be read, so it stays: ${messageOf(cause)}`;
  }
}

class Runner {
  readonly ledger = new Ledger();
  /** A helper that didn't end. It may still drive PowerPoint, so nothing else may. */
  stuck: string | undefined;
  #folder: string | undefined;
  #count = 0;
  readonly #kept: Array<Kept> = [];
  /** What changed in a folder of a copy, by that folder. */
  readonly #changed = new Map<string, string>();

  readonly machine: Machine;
  readonly #limit: number;

  constructor(machine: Machine, limit: number) {
    this.machine = machine;
    this.#limit = limit;
  }

  async ask({ job, from, deck, charts = [], hasSettings = false }: Job) {
    const { machine } = this;
    const opening = randomUUID();
    const name = `${String(++this.#count).padStart(3, "0")}-${job}`;
    const work = path.join(machine.root, name);
    fs.mkdirSync(work);
    this.#folder ??= machine.theirs(machine.root);
    const there = [this.#folder, name].join(machine.slash);
    if (deck !== undefined)
      fs.writeFileSync(path.join(work, deck.name), deck.bytes, { flag: "wx" });
    fs.writeFileSync(
      path.join(work, "job.json"),
      JSON.stringify({
        opening,
        job,
        limit: this.#limit,
        own: this.ledger.own,
        ending: this.ledger.ending,
        stays: this.ledger.decks,
        settings: hasSettings ? this.#folder : null,
        deck:
          deck === undefined ? null : [there, deck.name].join(machine.slash),
        sha:
          deck === undefined
            ? null
            : createHash("sha256").update(deck.bytes).digest("hex"),
        charts: charts.map((chart, i) => ({
          number: i + 1,
          slide: chart.slide,
          name: chart.name,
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
      }),
    );
    const child = Bun.spawn(
      [
        ...machine.start,
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        [this.#folder, "check.ps1"].join(machine.slash),
        "-Job",
        [there, "job.json"].join(machine.slash),
        "-Office",
        machine.office,
      ],
      // Away from the terminal, so that Ctrl+C doesn't cut it off in the middle of a deck.
      {
        cwd: machine.cwd,
        stdio: ["ignore", "ignore", "ignore"],
        detached: true,
      },
    );
    // It ends by itself at its limit, so this is for a PowerShell that can't even do that.
    const { promise, resolve } = Promise.withResolvers<boolean>();
    const timer = setTimeout(
      () => {
        resolve(true);
      },
      2 * this.#limit * 1000,
    );
    const isLate = await Promise.race([
      child.exited.then(() => false),
      promise,
    ]);
    clearTimeout(timer);
    const answer = new Answer(path.join(work, "answer.jsonl"), opening);
    this.ledger.add(from, answer);
    this.#kept.push({ from, work, deck });
    if (isLate) {
      const id = answer.of("helper")[0]?.id;
      this.stuck = `The PowerShell of ${from}${id === undefined ? "" : ` with the ID ${String(id)}`} didn't end, and may still work in PowerPoint`;
      child.unref();
    }
    return { answer, work };
  }

  /** Deletes the copies of all decks that are shown to be closed, and names the folders that stay. */
  clean(isAll = false): ReadonlyArray<string> {
    const stay: Array<string> = [];
    if (this.stuck !== undefined) return [this.machine.root];
    for (const one of this.#kept) {
      if (!fs.existsSync(one.work)) continue;
      const change = this.ledger.isClosed(one.from) ? changeOf(one) : undefined;
      if (change === undefined) this.#changed.delete(one.work);
      else this.#changed.set(one.work, `${one.from}: ${change}`);
      if (change !== undefined || !this.ledger.isClosed(one.from))
        stay.push(one.work);
      else
        try {
          fs.rmSync(one.work, { recursive: true, force: true });
        } catch {
          stay.push(one.work);
        }
    }
    if (isAll && stay.length === 0)
      try {
        const strange = fs
          .readdirSync(this.machine.root)
          .filter((name) => !SCRIPTS.includes(name));
        if (strange.length > 0) return [this.machine.root];
        fs.rmSync(this.machine.root, { recursive: true, force: true });
      } catch {
        stay.push(this.machine.root);
      }
    return stay;
  }

  /** A change that somebody saved in a copy, or a file that somebody put beside it. */
  get changes(): ReadonlyArray<string> {
    return [...this.#changed.values()];
  }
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
function compareChart(chart: Chart, seen: ChartLine): ReadonlyArray<string> {
  const faults: Array<string> = [];
  const series = seen.series ?? [];
  if (series.length !== chart.series.length)
    faults.push(
      `PowerPoint shows ${String(series.length)} series, and the file has ${String(chart.series.length)}`,
    );
  for (const [i, x] of chart.series.entries()) {
    const other = series[i];
    for (const [what, line, there] of [
      ["name", x.name, other === undefined ? undefined : [other.name]],
      ["categories", x.categories, other?.categories],
      ["values", x.values, other?.values],
    ] as const) {
      if (line === undefined) continue;
      const where = `series ${String(i + 1)}, ${what}`;
      if (there !== undefined && there.length !== line.values.length)
        faults.push(
          `${where}: PowerPoint shows ${String(there.length)}, and the file has ${String(line.values.length)}`,
        );
      for (const [k, here] of line.values.entries()) {
        const place = line.cells[k] ?? "";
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
type ChartLine = Extract<Answer["lines"][number], { readonly kind: "chart" }>;

interface Row {
  readonly title: string;
  readonly faults: Array<string>;
  /** What nobody could check, which is neither good nor a fault. */
  readonly unchecked: Array<string>;
  readonly notes: Array<string>;
  deck?: Deck;
  bytes?: Buffer;
}

function judgeProgram(row: Row, deck: Deck, isOld: boolean, answer: Answer) {
  const faults = [...answer.faults];
  const slides = answer.of("slides")[0]?.count;
  if (slides !== undefined && slides !== deck.slides)
    faults.push(
      `PowerPoint shows ${String(slides)} slides, and the file has ${String(deck.slides)}`,
    );
  let compared = 0;
  for (const [i, chart] of deck.charts.entries()) {
    const title = `chart ${String(i + 1)}, "${chart.name}" on slide ${String(chart.slide)}`;
    const [seen, ...more] = answer
      .of("chart")
      .filter(({ number }) => number === i + 1);
    if (chart.sheet === undefined) continue;
    if (seen === undefined || more.length > 0)
      faults.push(`${title}: "Edit Data" wasn't compared`);
    else if (seen.failed !== undefined) {
      if (isOld && seen.failed === OLD)
        row.notes.push(
          `${title}: "Edit Data" fails with ${OLD}, as it does for Microsoft's own template. The file and its workbook agree, and what PowerPoint shows wasn't compared.`,
        );
      else faults.push(`${title}: "Edit Data" fails: ${seen.text ?? ""}`);
    } else {
      const wrong = compareChart(chart, seen);
      faults.push(...wrong.map((text) => `${title}, ${text}`));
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
  if (faults.length === 0 && (slides === undefined || !answer.has("done")))
    faults.push("PowerPoint didn't say that it opened the deck");
  return faults;
}

/** Whether a file is a whole PNG with at least one point. */
function isPicture(bytes: Buffer) {
  const end = Buffer.from("0000000049454e44ae426082", "hex");
  return (
    bytes
      .subarray(0, 16)
      .equals(Buffer.from("89504e470d0a1a0a0000000d49484452", "hex")) &&
    bytes.length > 57 &&
    bytes.readUInt32BE(16) > 0 &&
    bytes.readUInt32BE(20) > 0 &&
    bytes.subarray(-12).equals(end)
  );
}
function keepPictures(work: string, to: string, count: number) {
  const names = Array.from(
    { length: count },
    (_, i) => `slide-${String(i + 1).padStart(2, "0")}.png`,
  );
  fs.mkdirSync(to);
  const missing = names.filter((name) => {
    const file = path.join(work, name);
    const bytes = fs.existsSync(file) ? fs.readFileSync(file) : Buffer.alloc(0);
    if (!isPicture(bytes)) return true;
    fs.writeFileSync(path.join(to, name), bytes, { flag: "wx" });
    return false;
  });
  return missing.length === 0
    ? []
    : [`PowerPoint gave no picture of ${missing.join(", ")}`];
}

const said = (answer: Answer) =>
  answer.of("dialog").map(({ title, words, isRead }) => ({
    isRead,
    // The title is a name and says nothing about the deck.
    body: words.filter((word) => word !== title),
    text: words.length === 0 ? "(no words)" : words.join(" / "),
  }));

function judgeDoubleClick(deck: Deck, answer: Answer) {
  const slides = answer.of("slides")[0]?.count;
  return [
    ...said(answer).map(({ text }) => `A dialog came up: ${text}`),
    ...answer.faults,
    ...(slides !== undefined && slides !== deck.slides
      ? [`PowerPoint shows ${String(slides)} slides`]
      : []),
    ...(answer.faults.length === 0 &&
    (slides === undefined || !answer.has("done"))
      ? ["PowerPoint didn't show the deck"]
      : []),
  ].map((text) => `After a double-click: ${text}`);
}

/**
 * Whether a dialog offers to repair the content of a deck. A name or a path of a file never counts, also one with spaces, and neither does
 * another reason.
 */
export function isAboutContent(body: ReadonlyArray<string>): boolean {
  const words = body
    .map((text) =>
      text
        // A path up to the name of a deck, then any other path up to the end of its line, and then a name alone.
        .replaceAll(/(?:[A-Za-z]:[\\/]|\\\\|\/(?=\S))[^\n]*?\.ppt[xm]/gi, " ")
        .replaceAll(/(?:[A-Za-z]:[\\/]|\\\\|(?<!\S)\/(?=\S))[^\n]*/g, " ")
        .replaceAll(/["'“”„][^"'“”„\n]*\.ppt[xm]["'“”„]/gi, " ")
        .replaceAll(/\S+\.ppt[xm]/gi, " "),
    )
    .join("\n")
    .toLowerCase();
  return (
    /(?:problem with (?:the |its )?content|problem med indhold)/.test(words) &&
    /repair|repar/.test(words) &&
    !/denied|permission|cannot find|can['’]t find|n.gtet adgang/.test(words)
  );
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

/** Why macros could run after a double-click, or nothing when Office keeps them off. */
function whyMacros(look: Answer, version: string | undefined) {
  if (look.faults.length > 0 || !look.has("done"))
    return `Office's settings can't be read: ${look.faults.join(" ")}`;
  if (version?.startsWith("16.0.") !== true)
    return "nobody knows the settings of this version of PowerPoint";
  for (const { key, text } of look.of("warnings"))
    if (text !== "2" && text !== "4") return `${key} has VBAWarnings ${text}`;
  const folder = look.of("folder")[0]?.text.toLowerCase();
  if (folder === undefined) return "the folder of the deck can't be found";
  const trusted = look.of("trusted");
  for (const { key } of look.of("location")) {
    const place = trusted.find((one) => one.key === key)?.text;
    if (place === undefined || place === null)
      return `the trusted location ${key} can't be found`;
    const start = place.toLowerCase().replace(/[\\/]+$/, "");
    if (
      folder === start ||
      ["\\", "/"].some((slash) => folder.startsWith(start + slash))
    )
      return `its folder is in the trusted location ${place}`;
  }
  return undefined;
}

const programsOf = (look: Answer): ReadonlyArray<Program> =>
  look.of("process").map(({ id, start, name }) => ({ id, start, name }));

/** Reads the decks that were asked for. What is compared and what PowerPoint opens are these bytes. */
function readDecks(from: string, chosen: typeof DECKS) {
  const there = fs.readdirSync(from);
  const strange = there.filter(
    (name) =>
      /\.(?:ppt|pot|pps)/i.test(name) &&
      !DECKS.some(({ file }) => file === name),
  );
  const rows = chosen.map(({ file, charts }): Row => {
    const row: Row = { title: file, faults: [], unchecked: [], notes: [] };
    if (!there.includes(file)) {
      row.faults.push("It isn't in the folder");
      return row;
    }
    try {
      row.bytes = fs.readFileSync(path.join(from, file));
      const deck = readDeck(
        row.bytes,
        file.endsWith(".pptm") ? ".pptm" : ".pptx",
      );
      row.faults.push(...deck.faults);
      const outside = deck.charts.filter((x) => x.sheet === undefined).length;
      if (
        deck.charts.length !== (charts?.count ?? 0) ||
        outside !== (charts?.outside ?? 0)
      )
        row.faults.push(
          `It has ${String(deck.charts.length)} charts, ${String(outside)} of them with a workbook outside, in place of ${String(charts?.count ?? 0)} and ${String(charts?.outside ?? 0)}`,
        );
      if (row.faults.length === 0) row.deck = deck;
      else row.faults.push("PowerPoint didn't open it, because of that");
    } catch (cause) {
      row.faults.push(
        `It can't be read in one way, so PowerPoint didn't open it: ${messageOf(cause)}`,
      );
    }
    return row;
  });
  return { rows, strange };
}

async function checkDeck(
  runner: Runner,
  row: Row,
  results: string,
): Promise<void> {
  const { deck, bytes, title } = row;
  if (deck === undefined || bytes === undefined) return;
  const number = title.slice(0, 2);
  const file = { name: title, bytes };
  const isOld = DECKS.some((x) => x.file === title && x.charts?.isOld === true);
  const { answer, work } = await runner.ask({
    job: "program",
    from: `deck ${number}, opened by a program`,
    deck: file,
    charts: deck.charts,
  });
  row.faults.push(...judgeProgram(row, deck, isOld, answer));
  if (answer.has("slides"))
    row.faults.push(
      ...keepPictures(work, path.join(results, number), deck.slides),
    );
  runner.clean();
  if (answer.has("late") || runner.stuck !== undefined) {
    row.faults.push("It wasn't double-clicked, because PowerPoint hangs");
    return;
  }
  if (deck.hasMacros) {
    const look = await runner.ask({
      job: "look",
      from: "a look at the settings",
      hasSettings: true,
    });
    const why = whyMacros(look.answer, answer.of("version")[0]?.text);
    if (why !== undefined) {
      row.unchecked.push(
        `Not double-clicked, because its macros could run: ${why}`,
      );
      return;
    }
  }
  const click = await runner.ask({
    job: "double-click",
    from: `deck ${number}, opened by a double-click`,
    deck: file,
  });
  row.faults.push(...judgeDoubleClick(deck, click.answer));
  runner.clean();
}

/** PowerPoint has to notice a damaged deck, or its silence about the others means nothing. */
async function checkDamaged(runner: Runner, rows: ReadonlyArray<Row>) {
  const row: Row = {
    title: DAMAGED,
    faults: [],
    unchecked: [],
    notes: [],
  };
  const [source] = rows
    .filter(({ deck }) => deck !== undefined && !deck.hasMacros)
    .toSorted((a, b) => (a.bytes?.length ?? 0) - (b.bytes?.length ?? 0));
  if (source?.bytes === undefined) {
    row.unchecked.push("No deck was good enough to damage a copy of it");
    return row;
  }
  const { answer } = await runner.ask({
    job: "double-click",
    from: "the damaged deck, opened by a double-click",
    deck: { name: "one-slide-is-cut.pptx", bytes: damaged(source.bytes) },
  });
  const dialogs = said(answer);
  for (const { text } of dialogs) row.notes.push(`PowerPoint says: ${text}`);
  if (answer.has("slides"))
    row.faults.push(
      "PowerPoint showed it, so this check wouldn't notice a damaged deck",
    );
  else if (!dialogs.some(({ isRead, body }) => isRead && isAboutContent(body)))
    row.unchecked.push(
      "Nothing that PowerPoint said is about the content, so nobody knows whether it noticed the damage",
    );
  // It can't show the deck, and that is what it should say.
  row.faults.push(...answer.faults);
  return row;
}

function write(
  rows: ReadonlyArray<Row>,
  ends: ReadonlyArray<string>,
  notes: ReadonlyArray<string>,
) {
  const list = (word: string, all: ReadonlyArray<string>) =>
    all.map((text) => `- ${word}${text}`);
  const parts = rows.map((row) =>
    [
      `## ${row.title}: ${row.faults.length > 0 ? "a fault" : row.unchecked.length > 0 ? "not fully checked" : "good"}`,
      "",
      ...list("Fault: ", row.faults),
      ...list("Not checked: ", row.unchecked),
      ...list("", row.notes),
    ].join("\n"),
  );
  return [
    "# What PowerPoint said about the decks",
    ...parts,
    ...(ends.length + notes.length === 0
      ? []
      : [
          [
            "## The computer",
            "",
            ...list("Fault: ", ends),
            ...list("", notes),
          ].join("\n"),
        ]),
    "",
  ].join("\n\n");
}

/** What the decks said, and what is left on the computer. */
interface End {
  readonly damaged: Row;
  readonly faults: ReadonlyArray<string>;
  readonly notes: ReadonlyArray<string>;
}
const DAMAGED = "a deck with a damaged slide";
const notOpened = (why: string): Row => ({
  title: DAMAGED,
  faults: [],
  unchecked: [`It wasn't opened, because ${why}`],
  notes: [],
});

async function openAll(
  runner: Runner,
  rows: ReadonlyArray<Row>,
  to: string,
): Promise<End> {
  const first = await runner.ask({ job: "look", from: "the first look" });
  const before = programsOf(first.answer);
  const isOpen = before.some(({ name }) => name === "POWERPNT");
  if (isOpen || first.answer.faults.length > 0) {
    runner.clean(true);
    throw cannotStart(
      isOpen
        ? "PowerPoint is open. Close it first. Nothing was opened or changed."
        : `The computer can't be asked: ${first.answer.faults.join(" ")}`,
    );
  }
  fs.mkdirSync(to);
  console.log(`The copies of the decks are in ${runner.machine.root}.`);

  let isStopped = false;
  const stop = () => {
    isStopped = true;
    console.log("This deck is finished first, and then the check stops.");
  };
  process.on("SIGINT", stop).on("SIGTERM", stop);
  for (const row of rows) {
    const why = isStopped ? "The check was stopped" : runner.stuck;
    if (why !== undefined && row.deck !== undefined)
      row.faults.push(`PowerPoint didn't open it: ${why}`);
    else
      try {
        await checkDeck(runner, row, to);
      } catch (cause) {
        row.faults.push(`The check broke off: ${messageOf(cause)}`);
      }
    console.log(
      `${row.title}: ${[...row.faults, ...row.unchecked][0] ?? "good"}`,
    );
  }
  const damaged =
    isStopped || runner.stuck !== undefined
      ? notOpened("the check stopped before")
      : await checkDamaged(runner, rows);

  const faults: Array<string> = [];
  const notes: Array<string> = [];
  const last =
    runner.stuck === undefined
      ? (await runner.ask({ job: "look", from: "the last look" })).answer
      : undefined;
  if (last?.has("done") === true && last.faults.length === 0) {
    const running = programsOf(last);
    const own = runner.ledger.own;
    faults.push(...runner.ledger.settle(running));
    for (const { name, id, start } of running)
      if (![...before, ...own].some((x) => x.id === id && x.start === start))
        notes.push(
          `${name} with the ID ${String(id)} came during the check, and nothing shows whose it is. It was left alone.`,
        );
  } else
    faults.push(
      runner.stuck ??
        `Nobody knows what still runs: ${last?.faults.join(" ") ?? ""}`,
      // So everything counts as open.
      ...runner.ledger.settle([
        { id: 0, start: "", name: "POWERPNT" },
        { id: 0, start: "", name: "EXCEL" },
        ...runner.ledger.own,
      ]),
    );
  const stay = runner.clean(true);
  faults.push(...runner.changes);
  for (const folder of stay)
    notes.push(
      `The copies in ${folder} stay. Delete them by hand once nothing has them open.`,
    );
  return { damaged, faults, notes };
}

async function main(given: ReadonlyArray<string>): Promise<number> {
  const { from, to, chosen, limit, standIns } = readArguments(given);
  const { rows, strange } = readDecks(from, chosen);
  let end: End = {
    damaged: notOpened("no deck can be read"),
    faults: [],
    notes: [],
  };
  if (rows.some(({ deck }) => deck !== undefined))
    end = await openAll(new Runner(findMachine(standIns), limit), rows, to);
  else fs.mkdirSync(to);

  const all = [...rows, end.damaged];
  const ends = [
    ...strange.map((name) => `${name} isn't one of the 27 decks`),
    ...end.faults,
  ];
  const report = write(all, ends, end.notes);
  fs.writeFileSync(path.join(to, "report.md"), report, { flag: "wx" });
  console.log(`\n${report}`);
  const hasFault =
    ends.length > 0 || all.some(({ faults }) => faults.length > 0);
  const hasGap = all.some(({ unchecked }) => unchecked.length > 0);
  const good = all.filter(
    ({ faults, unchecked }) => faults.length + unchecked.length === 0,
  ).length;
  console.log(
    `${hasFault ? "At least one fault" : hasGap ? "No fault, but something wasn't checked" : "All good"}. ${String(good)} of ${String(all.length)} decks are good, with the damaged one. ${path.join(to, "report.md")} says why.`,
  );
  return hasFault ? 1 : hasGap ? 3 : 0;
}

if (import.meta.main)
  try {
    process.exitCode = await main(process.argv.slice(2));
  } catch (cause) {
    console.error(cause instanceof CannotStart ? cause.message : cause);
    process.exitCode = 2;
  }

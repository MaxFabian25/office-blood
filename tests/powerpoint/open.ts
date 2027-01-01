/**
 * Opens the decks of `decks.ts` in PowerPoint for Windows before a release, and compares the numbers of each chart:
 * `bun tests/powerpoint/open.ts DECKS RESULTS`. `README.md` beside it says what it needs, what it checks and what it leaves open.
 *
 * This part reads the files, judges and reports. `open.ps1` drives PowerPoint, and `office.ps1` is the only file that touches Office.
 */
import { createHash, randomUUID } from "node:crypto";
import * as fs from "node:fs";
import * as path from "node:path";
import { parseArgs } from "node:util";
import { Schema } from "effect";
import { readZip, writeZip } from "../zip.ts";
import { areas, asText, differs, readDeck } from "./charts.ts";
import type { Chart, Deck } from "./charts.ts";
import { NAMES, ROWS } from "./decks.ts";

const USAGE = `usage: bun tests/powerpoint/open.ts DECKS RESULTS [--only 06,25] [--stand-ins FOLDER]

DECKS is the folder that decks.ts made, and RESULTS a new or empty one for the PDFs and report.json.
--only names the numbers of some decks. Without it, each of the 27 has to be there.
--stand-ins names a folder with an office.ps1 and a host.json in place of Office, for the tests.

It ends with 0 when everything is good, 1 for a fault, 2 for a wrong call, 3 when PowerPoint or Excel is open, and 4 when
nothing is wrong and something couldn't be checked.`;

/** What "Edit Data" says for the charts of deck 01. */
const CLOSED = "B0D7019E";
const DAMAGED = "damaged.pptx";

// --- What PowerShell writes -------------------------------------------------------------------------------------

/** PowerShell writes a list of one thing as that thing in some places. */
const list = <A, I>(of: Schema.Codec<A, I>) => Schema.Array(of);
const Seen = Schema.Struct({
  token: Schema.String,
  opened: Schema.Boolean,
  slides: Schema.Finite,
  refused: Schema.String,
  code: Schema.String,
  skipped: Schema.String,
  faults: list(Schema.String),
  titles: list(Schema.String),
  charts: list(
    Schema.Struct({
      slide: Schema.Finite,
      index: Schema.Finite,
      read: Schema.Boolean,
      code: Schema.String,
      why: Schema.String,
      again: Schema.Boolean,
      cells: list(
        Schema.Struct({
          sheet: Schema.String,
          area: Schema.String,
          values: list(Schema.String),
          why: Schema.String,
        }),
      ),
      series: list(
        Schema.Struct({ name: Schema.String, values: list(Schema.String) }),
      ),
    }),
  ),
});
type Seen = typeof Seen.Type;
const program = {
  kind: Schema.String,
  id: Schema.Finite,
  started: Schema.String,
};
const Left = Schema.Struct({
  token: Schema.String,
  /** Whether "Edit Data" may have opened a workbook that isn't in the list. */
  pending: Schema.Boolean,
  before: Schema.NullOr(list(Schema.String)),
  blind: Schema.optional(Schema.Boolean),
  deck: Schema.String,
  why: Schema.String,
  programs: list(
    Schema.Struct({ ...program, state: Schema.String, why: Schema.String }),
  ),
  books: list(
    Schema.Struct({
      id: Schema.Finite,
      started: Schema.String,
      name: Schema.String,
      state: Schema.String,
      why: Schema.String,
    }),
  ),
  dialogs: list(
    Schema.Struct({
      handle: Schema.String,
      title: Schema.String,
      words: list(Schema.String),
      why: Schema.String,
    }),
  ),
  others: list(Schema.Struct({ ...program, maybe: Schema.Boolean })),
});
type Left = typeof Left.Type;
const End = Schema.Struct({ token: Schema.String });
const Start = Schema.Struct({ open: list(Schema.String) });
const Host = Schema.Struct({
  /** The program that runs PowerShell, and what comes before its own arguments. */
  powershell: list(Schema.String),
  temp: Schema.String,
  /** Whether that PowerShell runs on Windows, which writes paths in another way. */
  windows: Schema.optional(Schema.Boolean),
  /** Other waits than those for the real Office, in seconds. */
  pace: Schema.optional(Schema.Record(Schema.String, Schema.Finite)),
});

/** A file that PowerShell may not have written, or only in part when somebody ended it. */
function read<A, I>(file: string, schema: Schema.Codec<A, I>): A | undefined {
  if (!fs.existsSync(file)) return undefined;
  try {
    return Schema.decodeSync(Schema.fromJsonString(schema), {
      onExcessProperty: "error",
    })(fs.readFileSync(file, "utf8").replace(/^\uFEFF/, ""));
  } catch {
    return undefined;
  }
}

/** What one opening wrote about itself. Anything of another opening is as good as nothing. */
function readOwn<A extends { readonly token: string }, I>(
  step: Step,
  name: string,
  schema: Schema.Codec<A, I>,
): A | undefined {
  const found = read(path.join(step.folder, name), schema);
  return found?.token === step.token ? found : undefined;
}

// --- The computer -----------------------------------------------------------------------------------------------

/** In seconds: a whole step, its clean-up, the wait for a double-click, the second look, a question again, and between two looks. */
const PACE = { step: 300, clean: 90, open: 60, look: 3, again: 2, poll: 0.5 };
const WINDOWS = "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe";

interface Computer {
  readonly command: ReadonlyArray<string>;
  /** Where the folder of a run goes. */
  readonly temp: string;
  /** A folder that the programs can start in. */
  readonly start: string;
  readonly office: string;
  /** A path as PowerShell writes it. */
  readonly named: (file: string) => string;
  readonly pace: Readonly<Record<string, number>>;
}

class WrongCall extends Schema.TaggedError<
  WrongCall,
  { readonly brand: unique symbol }
>()("WrongCall", { message: Schema.String }) {}
const wrongCall = (message: string) => new WrongCall({ message });

const output = (command: ReadonlyArray<string>, cwd: string) => {
  const { stdout, stderr, success } = Bun.spawnSync([...command], { cwd });
  if (!success) throw new Error(`${command.join(" ")}: ${stderr.toString()}`);
  return stdout.toString().trim();
};

const onWindows = (file: string) =>
  `${output(["wslpath", "-w", path.dirname(file)], "/")}\\${path.basename(file)}`;

function standIns(folder: string): Computer {
  // A file that is missing here never comes from the real part.
  for (const name of ["office.ps1", "host.json"])
    if (!fs.existsSync(path.join(folder, name)))
      throw wrongCall(`The folder with stand-ins has no ${name}.`);
  const host = read(path.join(folder, "host.json"), Host);
  if (host === undefined)
    throw wrongCall("host.json of the stand-ins can't be read.");
  return {
    command: host.powershell,
    temp: host.temp,
    start: host.temp,
    office: path.resolve(folder, "office.ps1"),
    named: host.windows === true ? onWindows : (file) => file,
    pace: { ...PACE, ...host.pace },
  };
}

function windows(): Computer {
  if (!fs.existsSync(WINDOWS))
    throw wrongCall("This needs Linux under Windows, with PowerPoint there.");
  const command = [
    WINDOWS,
    "-NoProfile",
    "-NonInteractive",
    "-ExecutionPolicy",
    "Bypass",
  ];
  const start = "/mnt/c/Windows";
  const temp = output(
    [...command, "-Command", "[IO.Path]::GetTempPath()"],
    start,
  );
  return {
    command,
    temp: output(["wslpath", "-u", temp], start),
    start,
    office: path.join(import.meta.dirname, "office.ps1"),
    named: onWindows,
    pace: PACE,
  };
}

// --- The run ----------------------------------------------------------------------------------------------------

interface Entry {
  readonly name: string;
  /** Nothing for the deck that is damaged on purpose. */
  readonly row: number | undefined;
  readonly bytes: Buffer;
  readonly deck: Deck | undefined;
}
interface Step {
  readonly entry: Entry;
  readonly mode: "edit" | "click";
  readonly folder: string;
  readonly path: string;
  /** What only the answers of this opening have in them. */
  readonly token: string;
}
interface Outcome {
  readonly seen: Seen | undefined;
  readonly left: Left | undefined;
  /** Whether the step, or the clean-up after it, came to its end. */
  readonly closed: boolean;
  /** Why it has no end of its own, or nothing. */
  readonly broke: string;
}

const hashOf = (bytes: Uint8Array) =>
  createHash("sha256").update(bytes).digest("hex").toUpperCase();

let stopped = false;

/** Runs all steps, in one PowerShell as long as none breaks off. Nothing is there when PowerPoint or Excel was open. */
async function perform(
  computer: Computer,
  work: string,
  steps: ReadonlyArray<Step>,
): Promise<ReadonlyArray<Outcome> | { readonly open: ReadonlyArray<string> }> {
  const at = (...names: ReadonlyArray<string>) => path.join(work, ...names);
  const start = async (...args: ReadonlyArray<string>) => {
    // In a group of its own, so that Ctrl+C reaches only this program, which then closes everything in order.
    const child = Bun.spawn(
      [
        ...computer.command,
        "-File",
        computer.named(at("open.ps1")),
        "-Job",
        computer.named(at("job.json")),
        ...args,
      ],
      {
        cwd: computer.start,
        stdin: "ignore",
        stdout: Bun.file(at("output.txt")),
        stderr: Bun.file(at("errors.txt")),
        detached: true,
      },
    );
    return child;
  };
  const finished = (n: number) => {
    const step = steps[n];
    return step !== undefined && readOwn(step, "done.json", End) !== undefined;
  };
  const { step = 0, clean = 0 } = computer.pace;
  /** The script ends itself at its limits. This is for a Windows that doesn't even do that. */
  const wait = async (child: Bun.Subprocess, from: number) => {
    let [n, last] = [from, Date.now()];
    while (child.exitCode === null && child.signalCode === null) {
      await Promise.race([child.exited, Bun.sleep(250)]);
      if (stopped && !fs.existsSync(at("stop")))
        fs.writeFileSync(at("stop"), "");
      if (finished(n)) [n, last] = [n + 1, Date.now()];
      if (Date.now() - last > (step + clean + 30) * 1000) {
        // Under Windows this ends only the half in Linux. The next PowerShell ends the other one before it does anything.
        child.kill("SIGKILL");
        return;
      }
    }
  };
  const errors = () => fs.readFileSync(at("errors.txt"), "utf8").trim();
  const outcomes: Array<Outcome> = [];
  while (outcomes.length < steps.length && !stopped) {
    const from = outcomes.length;
    await wait(await start("-From", String(from)), from);
    if (from === 0) {
      const began = read(at("start.json"), Start);
      if (began !== undefined && began.open.length > 0) return began;
      if (began === undefined && !fs.existsSync(at("0", "record.json"))) {
        const why = errors();
        // Nothing was opened, so nothing needs the copies.
        fs.rmSync(work, { recursive: true, maxRetries: 10, retryDelay: 300 });
        throw new Error(`PowerShell didn't begin: ${why}`);
      }
    }
    for (const [n, step] of steps.entries()) {
      if (n < from) continue;
      const { folder } = step;
      const seen = readOwn(step, "seen.json", Seen);
      if (finished(n)) {
        const left = readOwn(step, "record.json", Left);
        outcomes.push({ seen, left, closed: left !== undefined, broke: "" });
        continue;
      }
      const broke = stopped
        ? "somebody stopped the check"
        : `it hung or broke off. ${errors()}`.trim();
      // Nothing began, so nothing is open.
      if (fs.existsSync(path.join(folder, "record.json")))
        await wait(await start("-Clean", String(n)), steps.length);
      const left = readOwn(step, "record.json", Left);
      const closed =
        !fs.existsSync(path.join(folder, "record.json")) ||
        (left !== undefined && readOwn(step, "clean.json", End) !== undefined);
      outcomes.push({ seen, left, closed, broke });
      break;
    }
  }
  return outcomes;
}

// --- The judgement ----------------------------------------------------------------------------------------------

interface Verdict {
  readonly faults: Array<string>;
  readonly unchecked: Array<string>;
  readonly notes: Array<string>;
}
interface Counts {
  opened: number;
  clicked: number;
  agree: number;
  outside: number;
  closed: number;
}

const dialogsOf = (left: Left | undefined) =>
  (left?.dialogs ?? []).map(({ title, words, why }) =>
    words.length > 0
      ? `"${title}": ${words.join(" | ")}`
      : `"${title}", whose words can't be read${why === "" ? "" : ` (${why})`}`,
  );

/** What has to hold for the file, before PowerPoint sees it. */
function judgeFile({ row, deck }: Entry, { faults }: Verdict) {
  const { charts = 0, outside = 0 } = ROWS[row ?? 0] ?? {};
  if (deck === undefined) return;
  const found = deck.charts.filter((chart) => chart.outside).length;
  if (deck.charts.length !== charts)
    faults.push(
      `The file has ${String(deck.charts.length)} charts, and should have ${String(charts)}.`,
    );
  if (found !== outside)
    faults.push(
      `${String(found)} charts have their workbook outside of the deck, and ${String(outside)} should.`,
    );
  for (const chart of deck.charts)
    for (const fault of chart.faults)
      faults.push(`${nameOf(chart)} in the file: ${fault}.`);
}
const nameOf = ({ slide, index }: Pick<Chart, "slide" | "index">) =>
  `Chart ${String(index + 1)} of slide ${String(slide)}`;

/** One chart as the file, PowerPoint and its workbook have it. */
function judgeChart(
  chart: Chart,
  seen: Seen["charts"][number] | undefined,
  closed: boolean,
  { faults, notes }: Verdict,
  counts: Counts,
) {
  const name = nameOf(chart);
  if (seen === undefined) {
    faults.push(`PowerPoint doesn't have ${name}.`);
    return;
  }
  if (chart.outside) {
    counts.outside++;
    return;
  }
  if (seen.code !== "") {
    if (closed && seen.code === CLOSED) counts.closed++;
    else
      faults.push(
        `"Edit Data" of ${name} failed with 0x${seen.code}: ${seen.why}`,
      );
    return;
  }
  if (!seen.read) {
    faults.push(`${name} wasn't read: ${seen.why}`);
    return;
  }
  const wrong: Array<string> = [];
  if (seen.again) {
    const answer =
      seen.series.length === 0 ? "and again had none" : "and then had them";
    (seen.series.length === 0 ? wrong : notes).push(
      `${name} came back without series, was asked again ${answer}.`,
    );
  }
  for (const { at, values } of areas(chart)) {
    const cells = seen.cells.find(
      (one) => one.sheet === at.sheet && one.area === at.area,
    );
    const place = `${at.sheet}!${at.area} of "Edit Data"`;
    if (cells === undefined || cells.why !== "")
      wrong.push(`${name}: ${place} can't be read: ${cells?.why ?? ""}`);
    else
      for (const fault of differs(
        values,
        asText(at, cells.values, chart),
        place,
      ))
        wrong.push(`${name}: ${fault}.`);
  }
  const rest = [...seen.series];
  for (const { name: title, numbers } of chart.series) {
    const i = rest.findIndex((one) => one.name === title);
    const [shown] = i < 0 ? [] : rest.splice(i, 1);
    if (shown === undefined)
      wrong.push(`${name}: PowerPoint shows no series "${title}".`);
    else
      for (const fault of differs(
        numbers.values,
        shown.values,
        `PowerPoint shows for "${title}"`,
      ))
        wrong.push(`${name}: ${fault}.`);
  }
  for (const { name: title } of rest)
    wrong.push(
      `${name}: PowerPoint shows a series "${title}" that the file doesn't have.`,
    );
  if (wrong.length === 0) counts.agree++;
  faults.push(...wrong);
}

/** What holds for every step: how it ended, and what it left open. */
function judgeEnd(
  { mode }: Step,
  { seen, left, broke }: Outcome,
  { faults, unchecked }: Verdict,
) {
  const where = mode === "edit" ? "Opened by the program" : "Double-click";
  if (broke !== "") faults.push(`${where}: ${broke}`);
  else if (seen === undefined) faults.push(`${where}: there is no result.`);
  if (seen !== undefined && seen.skipped !== "")
    unchecked.push(`${where}: not checked, because ${seen.skipped}.`);
  for (const fault of seen?.faults ?? []) faults.push(`${where}: ${fault}`);
  if (left === undefined) return;
  if (["ended", "gone"].includes(left.deck))
    faults.push(`${where}: the deck didn't stay open: ${left.why}.`);
  else if (!["none", "closed"].includes(left.deck))
    faults.push(`${where}: the deck stays open, because ${left.why}.`);
  for (const { name, state, why } of left.books)
    if (["ended", "gone"].includes(state))
      faults.push(`${where}: the workbook "${name}" didn't stay open: ${why}.`);
    else if (state !== "closed")
      faults.push(
        `${where}: the workbook "${name}" stays open, because ${why}.`,
      );
  if (left.blind === true) faults.push(`${where}: ${left.why}.`);
}

function judgeEdit(
  { entry }: Step,
  { seen, left }: Outcome,
  verdict: Verdict,
  counts: Counts,
) {
  const { faults } = verdict;
  for (const words of dialogsOf(left))
    faults.push(
      `PowerPoint asked something when the program opened it: ${words}`,
    );
  if (seen === undefined || seen.skipped !== "") return;
  if (seen.refused !== "") {
    faults.push(`PowerPoint refused it without a repair: ${seen.refused}`);
    return;
  }
  if (!seen.opened || entry.deck === undefined) {
    if (seen.faults.length === 0) faults.push("It didn't open.");
    return;
  }
  counts.opened++;
  if (seen.slides !== entry.deck.slides)
    faults.push(
      `PowerPoint has ${String(seen.slides)} slides, and the file ${String(entry.deck.slides)}.`,
    );
  const { closed = false } = ROWS[entry.row ?? 0] ?? {};
  for (const chart of entry.deck.charts)
    judgeChart(
      chart,
      seen.charts.find(
        (one) => one.slide === chart.slide && one.index === chart.index,
      ),
      closed,
      verdict,
      counts,
    );
  for (const extra of seen.charts.filter(
    (one) =>
      entry.deck?.charts.some(
        (chart) => chart.slide === one.slide && chart.index === one.index,
      ) !== true,
  ))
    faults.push(`PowerPoint has ${nameOf(extra)}, and the file doesn't.`);
}

function judgeClick(
  { seen, left }: Outcome,
  { faults }: Verdict,
  counts: Counts,
) {
  const words = dialogsOf(left);
  for (const one of words)
    faults.push(`PowerPoint asked at the double-click: ${one}`);
  if (seen === undefined || seen.skipped !== "") return;
  // Such as "[Repaired]", in the language of that PowerPoint.
  const marked = seen.titles.filter((title) => title.includes("["));
  for (const title of marked)
    faults.push(`The window after the double-click is called "${title}".`);
  if (seen.opened && words.length === 0 && marked.length === 0)
    counts.clicked++;
  else if (!seen.opened && words.length === 0 && seen.faults.length === 0)
    faults.push("It didn't open by a double-click.");
}

/** How PowerPoint speaks of damage, in English and Danish. Other words of it are left to whoever reads the report. */
const DAMAGE =
  /repair|damaged|corrupt|problem with (?:the |its )?content|reparer|beskadig|problem med indhold/i;

/** The damaged deck shows that this check can see damage at all. Only PowerPoint's own words say whether it was this damage. */
function judgeDamaged(
  { mode }: Step,
  { seen, left }: Outcome,
  verdict: Verdict,
) {
  const { faults, unchecked, notes } = verdict;
  if (seen === undefined || seen.skipped !== "") return;
  const words = [
    seen.refused,
    ...(left?.dialogs ?? []).flatMap((dialog) => dialog.words),
  ].filter(Boolean);
  const how = mode === "edit" ? "The program" : "The double-click";
  if (seen.opened)
    faults.push(
      `${how} opened the damaged deck as if nothing was wrong with it.`,
    );
  else if (words.length === 0)
    faults.push(
      [
        `${how} showed no words of PowerPoint about the damage.`,
        ...dialogsOf(left),
      ].join(" "),
    );
  else if (words.some((one) => DAMAGE.test(one)))
    notes.push(`${how} got these words of PowerPoint: ${words.join(" / ")}`);
  else
    unchecked.push(
      `${how}: look whether these words of PowerPoint are about the damage: ${words.join(" / ")}`,
    );
}

/** Whether it can have macros. Its name counts too, because PowerPoint goes by that. */
const hasMacros = (name: string, deck: Deck | undefined) =>
  !name.endsWith(".pptx") || deck?.macros === true;

/** Cuts the first slide in the middle. */
function damage({
  bytes,
  deck,
}: {
  readonly bytes: Buffer;
  readonly deck: Deck | undefined;
}): Buffer {
  return writeZip(
    readZip(bytes).map((part) => {
      const data = part.bytes();
      return {
        name: part.name,
        data:
          part.name.toLowerCase() === deck?.first.toLowerCase()
            ? data.subarray(0, Math.floor(data.length / 2))
            : data,
      };
    }),
  );
}

// --- The command ------------------------------------------------------------------------------------------------

function options() {
  let parsed;
  try {
    parsed = parseArgs({
      allowPositionals: true,
      options: { only: { type: "string" }, "stand-ins": { type: "string" } },
    });
  } catch (error) {
    throw wrongCall(`${String(error)}\n\n${USAGE}`);
  }
  const [from, results, ...more] = parsed.positionals;
  if (from === undefined || results === undefined || more.length > 0)
    throw wrongCall(USAGE);
  const chosen =
    parsed.values.only === undefined
      ? NAMES.map((_, i) => i)
      : parsed.values.only.split(",").map((number) => {
          const row = Number(number) - 1;
          if (!/^\d{1,2}$/.test(number) || NAMES[row] === undefined)
            throw wrongCall(`"${number}" is no number of a deck.`);
          return row;
        });
  return {
    from,
    results,
    chosen: [...new Set(chosen)].toSorted((a, b) => a - b),
    standIns: parsed.values["stand-ins"],
  };
}

async function main(): Promise<number> {
  const { from, results, chosen, standIns: folder } = options();
  if (!fs.statSync(from, { throwIfNoEntry: false })?.isDirectory())
    throw wrongCall(`${from} is no folder.`);
  if (fs.existsSync(results) && fs.readdirSync(results).length > 0)
    throw wrongCall(`${results} isn't empty. Name a new folder.`);
  const computer = folder === undefined ? windows() : standIns(folder);

  // Before the run, which would be lost when this fails after it.
  fs.mkdirSync(results, { recursive: true });

  const verdicts = new Map<string, Verdict>();
  const verdictOf = (name: string) => {
    const known = verdicts.get(name) ?? {
      faults: [],
      unchecked: [],
      notes: [],
    };
    verdicts.set(name, known);
    return known;
  };
  const entries: Array<Entry> = [];
  for (const row of chosen) {
    const name = NAMES[row] ?? "";
    const verdict = verdictOf(name);
    try {
      // What is read here is what PowerPoint gets, also when somebody replaces the file meanwhile.
      const bytes = fs.readFileSync(path.join(from, name));
      let deck: Deck | undefined;
      try {
        deck = readDeck(bytes);
      } catch (error) {
        verdict.faults.push(`The file can't be read: ${String(error)}.`);
        continue;
      }
      const entry = { name, row, bytes, deck };
      judgeFile(entry, verdict);
      entries.push(entry);
    } catch (error) {
      verdict.faults.push(`The deck is missing: ${String(error)}.`);
    }
  }
  const strangers = fs
    .readdirSync(from)
    .filter((name) => /\.pp[a-z]{2}$/i.test(name) && !NAMES.includes(name));
  // Any deck will do, also one that nobody asked for.
  const sound =
    entries.find(({ name, deck }) => !hasMacros(name, deck)) ??
    NAMES.values()
      .filter((name) => fs.existsSync(path.join(from, name)))
      .map((name) => {
        const bytes = fs.readFileSync(path.join(from, name));
        try {
          return { name, bytes, deck: readDeck(bytes) };
        } catch {
          return undefined;
        }
      })
      .find((one) => one !== undefined && !hasMacros(one.name, one.deck));
  if (sound !== undefined)
    entries.push({
      name: DAMAGED,
      row: undefined,
      bytes: damage(sound),
      deck: undefined,
    });
  else
    verdictOf(DAMAGED).unchecked.push(
      "There is no readable deck without macros to damage, so nothing shows that damage is noticed.",
    );

  const work = path.join(computer.temp, `office-blood-${randomUUID()}`);
  fs.mkdirSync(work);
  // A double-click is the last thing for each deck, and the damaged one comes after all others.
  const steps = entries
    .flatMap((entry) =>
      (["edit", "click"] as const).map((mode) => ({ entry, mode })),
    )
    .map(({ entry, mode }, n): Step => {
      const own = path.join(work, String(n));
      fs.mkdirSync(own);
      const file = path.join(own, entry.name);
      fs.writeFileSync(file, entry.bytes, { flag: "wx" });
      return { entry, mode, folder: own, path: file, token: randomUUID() };
    });
  fs.copyFileSync(
    path.join(import.meta.dirname, "open.ps1"),
    path.join(work, "open.ps1"),
  );
  fs.copyFileSync(computer.office, path.join(work, "office.ps1"));
  const base = computer.named(path.join(work, "x")).slice(0, -1);
  const named = (...names: ReadonlyArray<string>) =>
    base + names.join(base.endsWith("\\") ? "\\" : "/");
  fs.writeFileSync(
    path.join(work, "job.json"),
    // PowerShell 5.1 reads a file without a mark as UTF-8 only when it is told to, and only ASCII is the same everywhere.
    JSON.stringify({
      office: named("office.ps1"),
      stop: named("stop"),
      pace: computer.pace,
      steps: steps.map(({ entry, mode, token }, n) => ({
        mode,
        token,
        folder: named(String(n)),
        path: named(String(n), entry.name),
        pdf: named(String(n), "slides.pdf"),
        sha256: hashOf(entry.bytes),
        macros: hasMacros(entry.name, entry.deck),
        charts: (entry.deck?.charts ?? []).map((chart) => ({
          slide: chart.slide,
          index: chart.index,
          edit: !chart.outside,
          areas: areas(chart).map(({ at }) => at),
        })),
      })),
    }).replace(
      /[^\x20-\x7e]/g,
      (letter) => `\\u${letter.charCodeAt(0).toString(16).padStart(4, "0")}`,
    ),
  );

  for (const signal of ["SIGINT", "SIGTERM", "SIGHUP"] as const)
    process.on(signal, () => {
      if (!stopped) console.error("Closing what this check opened ...");
      stopped = true;
    });
  const outcomes = await perform(computer, work, steps);
  if ("open" in outcomes) {
    fs.rmSync(work, { recursive: true });
    console.error(
      `${outcomes.open.join(" and ")} is open. Close it, because this check has to tell its own programs from yours. Nothing was opened.`,
    );
    return 3;
  }

  const counts: Counts = {
    opened: 0,
    clicked: 0,
    agree: 0,
    outside: 0,
    closed: 0,
  };
  /** Each program that isn't shown to be closed, with the last thing known about it. */
  const open = new Map<string, string>();
  const general: Array<string> = [];
  const asides = new Map<string, string>();
  let keep = false;
  for (const [n, step] of steps.entries()) {
    const { entry } = step;
    const verdict = verdictOf(entry.name);
    const outcome = outcomes[n];
    if (outcome === undefined) {
      verdict.unchecked.push(
        `${step.mode === "edit" ? "Opened by the program" : "Double-click"}: not checked, because somebody stopped the check.`,
      );
      continue;
    }
    const { left, closed, broke } = outcome;
    judgeEnd(step, outcome, verdict);
    if (entry.row === undefined) judgeDamaged(step, outcome, verdict);
    else if (step.mode === "edit") judgeEdit(step, outcome, verdict, counts);
    else judgeClick(outcome, verdict, counts);

    for (const { kind, id, started, state, why } of left?.programs ?? []) {
      const key = `${kind} (process ${String(id)})`;
      open.delete(`${key} ${started}`);
      if (state === "ended") continue;
      const reason = closed
        ? why
        : "the clean-up after it gave no answer, so nobody knows what is open in it";
      open.set(
        `${key} ${started}`,
        `${key} stays open since ${entry.name}: ${reason}.`,
      );
    }
    if (!closed && left === undefined) {
      keep = true;
      general.push(
        `Nothing says what ${entry.name} left open. Look for a PowerPoint or an Excel without a window in the Task Manager.`,
      );
    }
    const unsure =
      broke !== "" || (outcome.seen?.faults ?? []).length > 0 || !closed;
    for (const { kind, id, started, maybe } of left?.others ?? []) {
      const key = `${kind} (process ${String(id)})`;
      if (maybe || unsure) {
        keep = true;
        open.set(
          `${key} ${started}`,
          `${key} came up during ${entry.name}. Nothing shows whether this check started it, so it stays open.`,
        );
      } else
        asides.set(
          `${key} ${started}`,
          `${key} came up during ${entry.name}. This check didn't start it and left it alone.`,
        );
    }
    if (
      left !== undefined &&
      (left.blind === true ||
        !["none", "closed", "ended"].includes(left.deck) ||
        left.pending ||
        left.books.some(({ state }) => !["closed", "ended"].includes(state)))
    )
      keep = true;
    else if (closed) {
      try {
        if (hashOf(fs.readFileSync(step.path)) !== hashOf(entry.bytes))
          verdict.faults.push(
            "The file of the deck changed while it was open.",
          );
      } catch (error) {
        verdict.faults.push(
          `The copy of the deck can't be read any more: ${String(error)}.`,
        );
      }
    }
    if (
      step.mode === "edit" &&
      outcome.seen?.opened === true &&
      entry.row !== undefined
    ) {
      const pdf = path.join(step.folder, "slides.pdf");
      const made = fs.existsSync(pdf) ? fs.readFileSync(pdf) : Buffer.alloc(0);
      if (made.toString("latin1", 0, 5) !== "%PDF-")
        verdict.faults.push("There is no PDF of its slides.");
      else
        fs.writeFileSync(
          path.join(results, `${path.parse(entry.name).name}.pdf`),
          made,
          { flag: "wx" },
        );
    }
  }
  general.push(...open.values());
  if (open.size > 0) keep = true;
  if (!keep)
    try {
      fs.rmSync(work, { recursive: true, maxRetries: 10, retryDelay: 300 });
    } catch (error) {
      general.push(
        `The copies of the decks can't be deleted: ${String(error)}.`,
      );
      keep = true;
    }
  if (keep)
    general.push(
      `The copies of the decks stay in ${work}, because something there may still be open. Delete the folder once it isn't.`,
    );

  const lines = [...verdicts].map(([name, { faults, unchecked, notes }]) => {
    const word =
      faults.length > 0
        ? "FAULT"
        : unchecked.length > 0
          ? "NOT CHECKED"
          : "good";
    return [
      `${word.padEnd(12)}${name}`,
      ...[...faults, ...unchecked, ...notes].map((one) => `            ${one}`),
    ].join("\n");
  });
  const all = [...verdicts.values()];
  const faulty =
    general.length > 0 ||
    all.some(({ faults }) => faults.length > 0) ||
    stopped;
  const incomplete = all.some(({ unchecked }) => unchecked.length > 0);
  const total = entries
    .filter(({ row }) => row !== undefined)
    .reduce((sum, { deck }) => sum + (deck?.charts.length ?? 0), 0);
  const of = String(chosen.length);
  const summary = [
    `${String(counts.opened)} of ${of} decks opened without a repair, and ${String(counts.clicked)} of ${of} by a double-click.`,
    `${String(counts.agree)} of ${String(total)} charts have the same numbers in the file, in PowerPoint and under "Edit Data".`,
    ...(counts.outside > 0
      ? [
          `${String(counts.outside)} more have their workbook outside of the deck, so nothing was compared.`,
        ]
      : []),
    ...(counts.closed > 0
      ? [
          `${String(counts.closed)} more don't open "Edit Data", which is known for them. Only their files were compared.`,
        ]
      : []),
    ...(chosen.length < NAMES.length
      ? [`Only ${of} of the ${String(NAMES.length)} decks were asked for.`]
      : []),
    ...strangers.map(
      (name) =>
        `${name} isn't one of the ${String(NAMES.length)} decks, and wasn't opened.`,
    ),
    ...asides.values(),
  ];
  fs.writeFileSync(
    path.join(results, "report.json"),
    `${JSON.stringify(
      {
        good: !faulty && !incomplete,
        stopped,
        counts: { ...counts, charts: total, decks: chosen.length },
        general,
        summary,
        decks: [...verdicts].map(([name, verdict]) => ({
          name,
          sha256: entries
            .filter((entry) => entry.name === name)
            .map(({ bytes }) => hashOf(bytes))[0],
          ...verdict,
        })),
      },
      null,
      2,
    )}\n`,
    { flag: "wx" },
  );
  console.log(
    [
      ...lines,
      "",
      ...general.map((one) => `FAULT       ${one}`),
      ...summary,
    ].join("\n"),
  );
  if (stopped) return 130;
  return faulty ? 1 : incomplete ? 4 : 0;
}

if (import.meta.main)
  try {
    process.exitCode = await main();
  } catch (error) {
    console.error(error instanceof Error ? error.message : String(error));
    process.exitCode = error instanceof WrongCall ? 2 : 1;
  }

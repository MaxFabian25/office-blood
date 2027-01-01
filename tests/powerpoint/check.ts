/**
 * Opens the decks of `decks.ts` in PowerPoint for Windows, from Linux under Windows:
 * `bun tests/powerpoint/check.ts DECKS RESULTS [NUMBER...]`. RESULTS is a new folder. Numbers such as `06 18` name a part
 * of the decks, and without them all 27 have to be there.
 *
 * It ends with 0 when PowerPoint opened every deck without a repair and every chart agrees with its workbook, with 1 when
 * something is wrong or wasn't checked, and with 2 when it didn't start. `README.md` says what it looks at.
 */
import { createHash } from "node:crypto";
import * as fs from "node:fs";
import * as os from "node:os";
import * as path from "node:path";
import { Schema } from "effect";
import { expectedIn, NAMES } from "./list.ts";
import { contentOf, damaged, isSame } from "./numbers.ts";
import type { Block, Chart, Content, Value } from "./numbers.ts";

const POWERSHELL =
  "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe";
const IS_WINDOWS = fs.existsSync(POWERSHELL);
/** For the tests: a folder whose files take the place of `windows.ps1`, so that neither Windows nor Office is asked. */
const STAND_IN = process.env["POWERPOINT_STAND_IN"];
/** How long PowerPoint may take for one deck, in seconds. */
const PATIENCE = Number(process.env["POWERPOINT_PATIENCE"] ?? "300");
/** "Edit Data" of these charts always fails so, and so it does in Microsoft's own template that the deck comes from. */
const KNOWN = { deck: "01", code: "0xB0D7019E" };
/** The damaged deck that shows that a damaged deck is noticed. */
const DAMAGED = "damaged";

const some = Schema.optional;
const Cells = Schema.Array(
  Schema.NullOr(Schema.Union([Schema.String, Schema.Finite, Schema.Boolean])),
);
const ReadChart = Schema.Struct({
  slide: Schema.Finite,
  nth: Schema.Finite,
  /** What PowerPoint shows. */
  shown: some(
    Schema.Array(
      Schema.Struct({
        name: Schema.NullOr(
          Schema.Union([Schema.String, Schema.Finite, Schema.Boolean]),
        ),
        categories: Cells,
        values: Cells,
      }),
    ),
  ),
  /** What the cells of the workbook hold, for each series of the file. */
  cells: some(
    Schema.Array(
      Schema.Struct({
        name: Schema.NullOr(Cells),
        categories: Schema.NullOr(Cells),
        values: Schema.NullOr(Cells),
      }),
    ),
  ),
  askedAgain: some(Schema.Boolean),
  error: some(Schema.String),
  code: some(Schema.String),
});
type ReadChart = typeof ReadChart.Type;

const Answer = Schema.Struct({
  deck: Schema.String,
  sha256: Schema.String,
  opened: Schema.Boolean,
  slides: some(Schema.Finite),
  chartsOnSlides: some(Schema.Array(Schema.Finite)),
  charts: some(Schema.Array(ReadChart)),
  dialogs: some(Schema.Array(Schema.String)),
  notChecked: some(Schema.String),
  error: some(Schema.String),
  code: some(Schema.String),
  ended: some(Schema.Boolean),
});
type Answer = typeof Answer.Type;

const decodeLine = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Union([
      Answer,
      Schema.Struct({ at: Schema.String }),
      Schema.Struct({ powerpoint: Schema.String }),
      Schema.Struct({ stopped: Schema.String }),
      Schema.Struct({ note: Schema.String }),
      Schema.Struct({ left: Schema.String, why: Schema.String }),
      Schema.Struct({ done: Schema.Boolean }),
    ]),
  ),
  { onExcessProperty: "error" },
);
type Line = ReturnType<typeof decodeLine>;

/** Nothing was started, and nothing was changed. */
function stop(why: string): never {
  console.error(why);
  process.exit(2);
}

interface Given {
  readonly name: string;
  readonly file: Buffer;
  readonly sha256: string;
  readonly content: Content;
  /** Why this program can't read the file. PowerPoint is asked about it all the same. */
  readonly unreadable?: string;
}

// --- What is asked for

const [folder = "", results = "", ...numbers] = process.argv.slice(2);
if (folder === "" || results === "")
  stop("usage: bun tests/powerpoint/check.ts DECKS RESULTS [NUMBER...]");
if (!IS_WINDOWS && STAND_IN === undefined)
  stop("This needs Linux under Windows (WSL), with PowerPoint on Windows.");
const numberOf = (name: string) => name.slice(0, 2);
for (const number of numbers)
  if (!NAMES.some((name) => numberOf(name) === number.padStart(2, "0")))
    stop(`No deck has the number ${number}.`);
const asked = NAMES.filter(
  (name) =>
    numbers.length === 0 ||
    numbers.some((number) => number.padStart(2, "0") === numberOf(name)),
);
if (
  fs.existsSync(results) &&
  (!fs.statSync(results).isDirectory() || fs.readdirSync(results).length > 0)
)
  stop(`${results} isn't a new or empty folder. Name a new one.`);
const missing = asked.filter((name) => !fs.existsSync(path.join(folder, name)));
if (missing.length > 0)
  stop(
    `${String(missing.length)} of the ${String(asked.length)} decks aren't in ${folder}:\n${missing.join("\n")}\nName the numbers of the others to check only those.`,
  );

const hash = (file: Buffer) => createHash("sha256").update(file).digest("hex");
const given = (name: string, file: Buffer, content: Content): Given => ({
  name,
  file,
  sha256: hash(file),
  content,
});
const decks = asked.map((name): Given => {
  const file = fs.readFileSync(path.join(folder, name));
  try {
    return given(name, file, contentOf(file));
  } catch (error) {
    return {
      // Nothing shows that it has no macros.
      ...given(name, file, { slides: 0, macros: true, charts: [] }),
      unreadable: String(error),
    };
  }
});
const readable = decks.filter(({ unreadable }) => unreadable === undefined);
const model = readable.find(({ content }) => !content.macros) ?? readable[0];
if (model === undefined)
  stop(
    `None of the decks can be read:\n${decks.map(({ name, unreadable }) => `${name}: ${unreadable ?? ""}`).join("\n")}`,
  );
if (
  STAND_IN !== undefined &&
  !fs.existsSync(path.join(STAND_IN, "windows.ps1"))
)
  stop(`The stand-in has no windows.ps1: ${STAND_IN}`);
const control = given(
  `${DAMAGED}${path.extname(model.name)}`,
  damaged(model.file),
  {
    ...model.content,
    charts: [],
  },
);

// --- The jobs

function powershell(...args: ReadonlyArray<string>) {
  const shell = IS_WINDOWS ? POWERSHELL : (Bun.which("pwsh") ?? "pwsh");
  const child = Bun.spawn(
    [shell, "-NoProfile", "-NonInteractive", ...args],
    // The programs of Windows can't start in a folder of Linux.
    {
      cwd: IS_WINDOWS ? "/mnt/c/Windows" : os.tmpdir(),
      stdout: "pipe",
      stderr: "pipe",
    },
  );
  const said = Promise.all([
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
    child.exited,
  ]).then(([out, err]) => ({ out: out.trim(), err: err.trim() }));
  return { said, child };
}

const wslpath = (way: "-u" | "-w", file: string) =>
  Bun.spawnSync(["wslpath", way, file]).stdout.toString().trim();

/** PowerPoint gives the whole path of a deck with long names only, and the folder for temporary files can have a short one. */
const temporary = async () => {
  if (!IS_WINDOWS) return fs.realpathSync(os.tmpdir());
  const { out, err } = await powershell(
    "-Command",
    "[Console]::OutputEncoding = New-Object Text.UTF8Encoding $false; [Environment]::GetFolderPath('LocalApplicationData')",
  ).said;
  const found = out === "" ? "" : path.join(wslpath("-u", out), "Temp");
  return fs.existsSync(found)
    ? found
    : stop(`Windows named no folder for temporary files: ${out} ${err}`);
};

const work = fs.mkdtempSync(
  path.join(await temporary(), "office-blood-powerpoint-"),
);
const there = IS_WINDOWS ? wslpath("-w", work) : work;
/** The same place for PowerShell. */
const at = (...names: ReadonlyArray<string>) =>
  [there, ...names].join(IS_WINDOWS ? "\\" : "/");

let isInterrupted = false;
for (const signal of ["SIGINT", "SIGTERM"] as const)
  process.on(signal, () => {
    isInterrupted = true;
  });

let jobs = 0;
/** What one run of `powerpoint.ps1` said, and whether it came to its end. */
async function job(
  mode: "open" | "click" | "end",
  spec: object,
): Promise<{ readonly lines: ReadonlyArray<Line>; readonly late: boolean }> {
  const name = `${String(jobs++)}-${mode}`;
  const said = path.join(work, `${name}.jsonl`);
  fs.writeFileSync(said, "");
  fs.writeFileSync(
    path.join(work, `${name}.json`),
    JSON.stringify({ ...spec, mode, said: at(`${name}.jsonl`) }),
  );
  const { said: answer, child } = powershell(
    "-ExecutionPolicy",
    "Bypass",
    "-File",
    at("powerpoint.ps1"),
    "-Job",
    at(`${name}.json`),
  );
  let isOver = false;
  const over = answer.then((end) => {
    isOver = true;
    return end;
  });
  let size = 0;
  let quiet = performance.now();
  while (!isOver) {
    await Promise.race([over, Bun.sleep(500)]);
    const now = fs.statSync(said).size;
    if (now !== size) [size, quiet] = [now, performance.now()];
    if (
      (isInterrupted && mode !== "end") ||
      performance.now() - quiet > PATIENCE * 1000
    )
      break;
  }
  const lines = fs
    .readFileSync(said, "utf8")
    .split("\n")
    .slice(0, -1)
    .map((line) => decodeLine(line));
  const cleanUp = () =>
    job("end", {
      paths: [control, ...decks].map(({ name: deck }) => at(mode, deck)),
    });
  if (isOver && lines.some((line) => "done" in line)) {
    // A job that broke off can have left something, once it has started to keep a list of what is its own.
    const isBroken =
      mode !== "end" &&
      lines.some((line) => "stopped" in line) &&
      fs.existsSync(path.join(work, "own.json"));
    return {
      lines: isBroken ? [...lines, ...(await cleanUp()).lines] : lines,
      late: false,
    };
  }
  const why = isOver
    ? await over.then(({ out, err }) => `PowerShell stopped. ${out} ${err}`)
    : isInterrupted
      ? "Somebody stopped this program."
      : `PowerPoint gave no answer for ${String(PATIENCE)} seconds.`;
  // Under Windows this ends only the half in Linux, and `end` stops the other one.
  child.kill();
  if (mode === "end")
    return {
      lines: [
        ...lines,
        {
          left: "what the last job started",
          why: `the clean-up didn't end: ${why}`,
        },
      ],
      late: true,
    };
  const after = await cleanUp();
  return {
    lines: [...lines, { stopped: why }, ...after.lines],
    late: true,
  };
}

const notes = new Set<string>();
const left = new Set<string>();
const stops: Array<string> = [];
let version = "";
let isFirst = true;

/** The answers about the decks, by name. A job that stops at a deck gets a new one for those after it. */
async function ask(
  mode: "open" | "click",
  all: ReadonlyArray<Given>,
): Promise<ReadonlyMap<string, Answer>> {
  const answers = new Map<string, Answer>();
  let rest = all;
  while (rest.length > 0 && !isInterrupted) {
    const { lines } = await job(mode, {
      // Later, only a PowerPoint is in the way, and `click` looks for one before each deck.
      closed: isFirst
        ? ["POWERPNT", "EXCEL"]
        : mode === "open"
          ? ["POWERPNT"]
          : [],
      decks: rest.map(({ name, content }) => ({
        name,
        path: at(mode, name),
        pictures: at("pictures", path.parse(name).name),
        macros: content.macros,
        charts: content.charts.map(({ slide, nth, workbook, series }) => ({
          slide,
          nth,
          workbook,
          series: series.map(({ name: title, categories, values }) => ({
            name: title?.at ?? null,
            categories: categories?.at ?? null,
            values: values?.at ?? null,
          })),
        })),
      })),
    });
    let last = "";
    let stopped = "";
    for (const line of lines) {
      if ("deck" in line) answers.set(line.deck, line);
      else if ("at" in line) last = line.at;
      else if ("powerpoint" in line) version = line.powerpoint;
      else if ("note" in line) notes.add(line.note);
      else if ("left" in line) left.add(`${line.left}: ${line.why}`);
      else if ("stopped" in line) stopped = line.stopped;
    }
    if (stopped !== "" && isFirst && last === "" && left.size === 0) {
      fs.rmSync(work, { recursive: true, force: true });
      stop(stopped);
    }
    isFirst = false;
    if (stopped !== "")
      stops.push(last === "" ? stopped : `${last}: ${stopped}`);
    const reached = rest.findIndex(({ name }) => name === last);
    // A job that reached no deck would do the same again.
    if (reached === -1) break;
    rest = rest.slice(reached + 1);
  }
  return answers;
}

// --- What is wrong

const show = (value: Value | undefined) =>
  value === undefined ? "nothing" : JSON.stringify(value);

function blockFaults(
  what: string,
  file: Block | null,
  shown: ReadonlyArray<Value>,
  cells: ReadonlyArray<Value> | null | undefined,
): ReadonlyArray<string> {
  if (file === null) return [];
  if (file.at === null || cells === null || cells === undefined)
    return [`${what}: the file names no cells that can be compared`];
  const length = Math.max(file.shown.length, shown.length, cells.length);
  return Array.from({ length }, (_, i) => i)
    .filter(
      (i) =>
        !isSame(file.shown[i], shown[i]) || !isSame(file.shown[i], cells[i]),
    )
    .map(
      (i) =>
        `${what} ${String(i + 1)}: ${show(file.shown[i])} in the file, ${show(shown[i])} in PowerPoint and ${show(cells[i])} in the workbook`,
    );
}

interface Counted {
  readonly kind: "agrees" | "wrong" | "known" | "outside" | "none";
  readonly faults: ReadonlyArray<string>;
}

function judgeChart(
  deck: string,
  chart: Chart,
  read: ReadChart | undefined,
): Counted {
  if (chart.workbook === "none")
    return { kind: "none", faults: ["the file names no workbook for it"] };
  // How many a deck may have is in the list.
  if (chart.workbook === "outside") return { kind: "outside", faults: [] };
  if (read === undefined)
    return { kind: "wrong", faults: ["it wasn't checked"] };
  if (numberOf(deck) === KNOWN.deck && read.code === KNOWN.code)
    return { kind: "known", faults: [] };
  const { shown = [], cells = [] } = read;
  const faults =
    read.error !== undefined
      ? [
          `"Edit Data" failed: ${read.error}${read.code === undefined ? "" : ` (${read.code})`}`,
        ]
      : chart.series.length === 0
        ? ["the file has no series to compare"]
        : shown.length !== chart.series.length
          ? [
              `PowerPoint shows ${String(shown.length)} series${read.askedAgain === true ? ", also when it was asked again after 2 seconds" : ""}, and the file has ${String(chart.series.length)}`,
            ]
          : chart.series.flatMap((series, i) => {
              const [there, cell] = [shown[i], cells[i]];
              const head = `series ${String(i + 1)}`;
              return [
                ...blockFaults(
                  `${head}, name`,
                  series.name,
                  [there?.name ?? null],
                  cell?.name,
                ),
                ...blockFaults(
                  `${head}, category`,
                  series.categories,
                  there?.categories ?? [],
                  cell?.categories,
                ),
                ...(series.values?.shown.some((value) => value !== null) !==
                true
                  ? [`${head}: the file has no values`]
                  : blockFaults(
                      `${head}, value`,
                      series.values,
                      there?.values ?? [],
                      cell?.values,
                    )),
              ];
            });
  return { kind: faults.length === 0 ? "agrees" : "wrong", faults };
}

/** What both ways of opening have in common. */
function openFaults(
  deck: Given,
  answer: Answer | undefined,
): ReadonlyArray<string> {
  if (answer === undefined) return ["it wasn't checked"];
  if (answer.sha256 !== deck.sha256)
    return ["it isn't the file that was copied for PowerPoint"];
  if (answer.notChecked !== undefined)
    return [`it wasn't checked: ${answer.notChecked}`];
  return [
    ...(answer.opened ? [] : ["it didn't open"]),
    ...(answer.dialogs ?? []).map((words) => `PowerPoint showed: ${words}`),
    ...(answer.error === undefined
      ? []
      : [
          `${answer.error}${answer.code === undefined ? "" : ` (${answer.code})`}`,
        ]),
    ...(answer.ended === true ? ["PowerPoint ended while it was open"] : []),
    ...(answer.opened &&
    deck.unreadable === undefined &&
    answer.slides !== deck.content.slides
      ? [
          `it has ${String(deck.content.slides)} slides, and PowerPoint shows ${String(answer.slides ?? 0)}`,
        ]
      : []),
  ];
}

const PNG = Buffer.from("\x89PNG\r\n\x1a\n", "latin1");

/** Keeps the pictures of a deck, and says which slides have none. */
function keepPictures({ name, content }: Given): ReadonlyArray<string> {
  const own = path.parse(name).name;
  const lost: Array<number> = [];
  for (let slide = 1; slide <= content.slides; slide++) {
    const picture = `slide-${String(slide).padStart(2, "0")}.png`;
    const from = path.join(work, "pictures", own, picture);
    const bytes = fs.existsSync(from) ? fs.readFileSync(from) : Buffer.alloc(0);
    if (bytes.subarray(0, PNG.length).equals(PNG)) {
      fs.mkdirSync(path.join(results, own), { recursive: true });
      fs.writeFileSync(path.join(results, own, picture), bytes, {
        flag: "wx",
      });
    } else lost.push(slide);
  }
  return lost.length === 0
    ? []
    : [`no picture was saved of slide ${lost.join(", ")}`];
}

function judge(
  deck: Given,
  opened: Answer | undefined,
  clicked: Answer | undefined,
) {
  const { name, content } = deck;
  const charts = content.charts.map((chart) => {
    const read = opened?.charts?.find(
      ({ slide, nth }) => slide === chart.slide && nth === chart.nth,
    );
    return {
      where: `slide ${String(chart.slide)}, chart ${String(chart.nth)}`,
      askedAgain: read?.askedAgain === true,
      ...judgeChart(name, chart, read),
    };
  });
  const counts = Array.from(
    { length: content.slides },
    (_, i) => content.charts.filter(({ slide }) => slide === i + 1).length,
  );
  const byProgram = openFaults(deck, opened);
  const expected = expectedIn(name);
  const outside = content.charts.filter(
    ({ workbook }) => workbook === "outside",
  ).length;
  const faults = [
    ...(deck.unreadable !== undefined
      ? [`its file can't be read: ${deck.unreadable}`]
      : content.charts.length !== expected.charts ||
          outside !== expected.outside
        ? [
            `its file has ${String(content.charts.length)} charts, ${String(outside)} of them with a workbook outside of the deck, and it should have ${String(expected.charts)} and ${String(expected.outside)}`,
          ]
        : []),
    ...byProgram,
    ...(opened?.opened === true
      ? [
          ...keepPictures(deck),
          ...counts.flatMap((count, i) =>
            opened.chartsOnSlides?.[i] === count
              ? []
              : [
                  `slide ${String(i + 1)} has ${String(count)} charts, and PowerPoint shows ${String(opened.chartsOnSlides?.[i] ?? 0)}`,
                ],
          ),
          ...charts.flatMap(({ where, faults: wrong }) =>
            wrong.map((fault) => `${where}: ${fault}`),
          ),
        ]
      : []),
    ...openFaults(deck, clicked).map((fault) => `by a double-click: ${fault}`),
  ];
  return {
    deck: name,
    sha256: deck.sha256,
    openedByProgram: opened?.opened === true,
    openedByDoubleClick: clicked?.opened === true,
    dialogs: clicked?.dialogs ?? [],
    slides: content.slides,
    charts,
    faults,
  };
}

// --- The run

fs.copyFileSync(
  path.join(import.meta.dirname, "powerpoint.ps1"),
  path.join(work, "powerpoint.ps1"),
);
// Only one of the two is ever there, so a stand-in with a missing file can't reach Office.
if (STAND_IN === undefined)
  fs.copyFileSync(
    path.join(import.meta.dirname, "windows.ps1"),
    path.join(work, "windows.ps1"),
  );
else fs.cpSync(STAND_IN, work, { recursive: true });
for (const mode of ["open", "click"]) {
  fs.mkdirSync(path.join(work, mode));
  for (const { name, file } of [control, ...decks])
    fs.writeFileSync(path.join(work, mode, name), file);
}

const opened = await ask("open", [control, ...decks]);
const clicked = await ask("click", [control, ...decks]);
const judged = decks.map((deck) =>
  judge(deck, opened.get(deck.name), clicked.get(deck.name)),
);

const general: Array<string> = [];
const [byProgram, byClick] = [
  opened.get(control.name),
  clicked.get(control.name),
];
if (byProgram === undefined || byProgram.opened)
  general.push(
    "A program opened the deck that was damaged for this check, so the answers of the others say nothing.",
  );
if (
  byClick === undefined ||
  byClick.opened ||
  (byClick.dialogs ?? []).length === 0
)
  general.push(
    `The double-click on the deck that was damaged for this check showed no dialog, so the answers of the others say nothing. ${byClick?.notChecked ?? byClick?.error ?? ""}`.trim(),
  );
// Somebody has to see that PowerPoint refused it because of the damage, and not for a reason that has nothing to do with it.
if (byProgram !== undefined && byClick !== undefined)
  notes.add(
    `The deck that was damaged for this check: a program got ${JSON.stringify(byProgram.error ?? "no error")}${byProgram.code === undefined ? "" : ` (${byProgram.code})`}, and a double-click showed ${JSON.stringify(byClick.dialogs ?? [])}.`,
  );
if (isInterrupted) general.push("Somebody stopped this program.");
general.push(
  ...stops,
  ...[...left].map((what) => `This was left open: ${what}.`),
);

const count = (kind: Counted["kind"]) =>
  judged.flatMap(({ charts }) => charts).filter((chart) => chart.kind === kind)
    .length;
const total = judged.reduce((sum, { charts }) => sum + charts.length, 0);
const good = judged.filter(({ faults }) => faults.length === 0).length;
const is_good = general.length === 0 && good === asked.length;
const again = judged.flatMap(({ deck, charts }) =>
  charts
    .filter(({ askedAgain }) => askedAgain)
    .map(
      ({ where }) =>
        `${deck}, ${where}: it came back without any series, and was asked again after 2 seconds.`,
    ),
);

const summary = [
  ...judged.map(({ deck, faults }) =>
    faults.length === 0
      ? `ok     ${deck}`
      : `FAULT  ${deck}\n${faults.map((fault) => `         ${fault}`).join("\n")}`,
  ),
  ...[...notes, ...again].map((note) => `note   ${note}`),
  ...general.map((fault) => `FAULT  ${fault}`),
  "",
  ...(STAND_IN === undefined
    ? []
    : ["Stand-ins took the place of Office, so this says nothing about it."]),
  `PowerPoint ${version === "" ? "(unknown)" : version}: ${String(good)} of ${String(asked.length)} decks have no fault${asked.length < NAMES.length ? `. Only these of the ${String(NAMES.length)} were named: ${asked.map(numberOf).join(", ")}` : ""}.`,
  `Opened without a repair by a program: ${String(judged.filter(({ openedByProgram }) => openedByProgram).length)}. By a double-click: ${String(judged.filter(({ openedByDoubleClick, dialogs }) => openedByDoubleClick && dialogs.length === 0).length)}.`,
  `Charts: ${String(total)}. The file, PowerPoint and the workbook agree in ${String(count("agrees"))}. Wrong or not checked: ${String(count("wrong"))}. Can't open their data, as in Microsoft's template: ${String(count("known"))}. Workbook outside of the deck: ${String(count("outside"))}. Without a workbook: ${String(count("none"))}.`,
];
console.log(summary.join("\n"));
fs.mkdirSync(results, { recursive: true });
fs.writeFileSync(
  path.join(results, "report.json"),
  `${JSON.stringify(
    {
      good: is_good,
      powerpoint: version,
      standIn: STAND_IN !== undefined,
      asked: asked.length,
      of: NAMES.length,
      damagedDeck: {
        byProgram: byProgram?.error ?? null,
        byDoubleClick: byClick?.dialogs ?? [],
      },
      faults: general,
      notes: [...notes, ...again],
      decks: judged,
    },
    null,
    2,
  )}\n`,
  { flag: "wx" },
);
// What is still open may need its file.
if (left.size > 0) console.log(`The copies stay in ${work}.`);
else
  try {
    fs.rmSync(work, { recursive: true, force: true, maxRetries: 10 });
  } catch (error) {
    console.log(`The copies stay in ${work}: ${String(error)}`);
  }
// Not even a PowerShell that can't be stopped keeps this program from its end.
process.exit(is_good ? 0 : 1);

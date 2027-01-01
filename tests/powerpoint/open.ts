/**
 * Opens the decks of `decks.ts` in PowerPoint for Windows, and compares each chart with its file and with the cells behind "Edit Data":
 * `bun tests/powerpoint/open.ts DECKS`, from Linux under Windows. It works on copies in a new folder. It closes no program, no deck and no
 * workbook, and deletes nothing, because Windows can't show for certain which of them are its own.
 */
import { createHash } from "node:crypto";
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";
import { readZip, writeZip } from "../zip.ts";
import { choose, messageOf, openFolder, readRow } from "./check.ts";
import type { DECKS } from "./decks.ts";
import { Eyes, Helper, seconds, sleep, windowsPath } from "./office.ts";
import type { Cell, Look, Outcome, Process, Window } from "./office.ts";
import { pictureFault } from "./picture.ts";
import { isSame, shown } from "./read.ts";
import type { Chart, Line, Value } from "./read.ts";

/** Where this program lies, for the tests. */
export const PROGRAM = import.meta.path;

const USAGE = `usage: bun tests/powerpoint/open.ts DECKS [NUMBER ...]
  DECKS    the folder that decks.ts made
  NUMBER   only these decks, such as 06 25
It ends with 0 when all is good, 1 for a fault, 2 when it couldn't start, and 3 when something couldn't be checked.`;

/** How wide each picture is, in points. */
const WIDTH = 1280;
const HIDDEN =
  "Windows hides when its PowerPoint was started, so nobody can tell it from another one";
/** What "Edit Data" says for the charts that don't open their data in PowerPoint either way. */
const CLOSED = "0xB0D7019E";

/** What is known about one deck, or about the run as a whole. */
class Row {
  readonly faults: Array<string> = [];
  readonly unchecked: Array<string> = [];
  readonly notes: Array<string> = [];
  /** Whether PowerPoint was asked to open it. */
  isClicked = false;
  /** How many slides PowerPoint shows. */
  slides: number | undefined;
  /** The SHA-256 of its copy, and of each picture that is whole. */
  readonly files = new Map<string, string>();
  readonly name: string;
  constructor(name: string) {
    this.name = name;
  }
}

interface Job {
  readonly row: Row;
  readonly deck: (typeof DECKS)[number];
  readonly read: NonNullable<ReturnType<typeof readRow>["read"]>;
}

/** Nothing more may be opened. The reason stands in a row already. */
class Stop extends Schema.TaggedError<
  Stop,
  { readonly brand: unique symbol }
>()("Stop", {}) {}
/** PowerPoint or Excel was started just before the first double-click. */
class Running extends Schema.TaggedError<
  Running,
  { readonly brand: unique symbol }
>()("Running", {}) {}

const PROGRAMS = new Map([
  ["POWERPNT", "PowerPoint"],
  ["EXCEL", "Excel"],
]);
const programOf = ({ name }: Process) => PROGRAMS.get(name) ?? name;
const keyOf = ({ process, handle }: Window) => `${String(process)}:${handle}`;

/** Words without their spaces, signs and accents, because the text recognition breaks lines where the window does. */
const plain = (text: string) =>
  text
    .normalize("NFD")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]/gu, "");
/**
 * Whether PowerPoint offers to repair a deck. "Preparing" has the same letters, and "cannot repair" the same word, so only the sentence of the
 * offer counts. In another language than English, no offer is known, and then the damaged deck is a fault that shows the words.
 */
const offersRepair = (words: string) =>
  plain(words).includes("canattempttorepair");

const sumOf = (file: Uint8Array) =>
  createHash("sha256").update(file).digest("hex");

/** Words that nobody takes for another one, for a name that no earlier run had. */
const WORDS =
  "anchor banana bridge candle carpet castle cherry copper cotton desert dragon engine falcon finger flower forest garden guitar hammer harbor island jungle kettle ladder lantern marble market meadow mirror monkey needle orange oyster pencil pepper planet pocket rabbit ribbon rocket saddle school shadow silver spider spring square summer temple ticket timber tunnel turtle valley velvet violin walnut window winter wizard".split(
    " ",
  );
const randomName = () =>
  Array.from(
    crypto.getRandomValues(new Uint32Array(3)),
    (x) => WORDS[x % WORDS.length] ?? "",
  ).join(" ");

/** A deck whose first slide stops in the middle of its XML. PowerPoint offers to repair such a deck. */
function damaged(file: Buffer): Buffer {
  let count = 0;
  const entries = readZip(file).map((entry) => {
    const data = entry.bytes();
    if (!/^ppt\/slides\/[^/]+\.xml$/.test(entry.name) || count++ > 0)
      return { name: entry.name, data };
    return { name: entry.name, data: data.subarray(0, data.length - 12) };
  });
  return writeZip(entries);
}

/** A cell as `read.ts` has it, or the words for something that a good chart never has. */
type Seen = { readonly value: Value } | { readonly odd: string };
const seenOf = ([kind, text]: Cell): Seen => {
  if (kind === "none") return { value: null };
  if (kind === "text") return { value: text };
  if (kind === "bool") return { value: text === "true" };
  return kind === "number"
    ? { value: Number(text) }
    : { odd: `the error ${text}` };
};
const shownSeen = (seen: Seen | undefined) =>
  seen === undefined
    ? "no such point"
    : "odd" in seen
      ? seen.odd
      : shown(seen.value);
const agrees = (seen: Seen | undefined, value: Value) =>
  seen !== undefined && "value" in seen && isSame(seen.value, value);

const areaOf = ({ cells }: Line) =>
  cells.length === 1
    ? (cells[0] ?? "")
    : `${cells[0] ?? ""}:${cells.at(-1) ?? ""}`;

class Run {
  readonly eyes: Eyes;
  readonly folder: string;
  readonly whole = new Row("The run");
  readonly #hands = new Helper();
  /** Windows that stand in a row already. */
  readonly #reported = new Set<string>();
  /** The PowerPoint that has the decks. */
  #office: Process | undefined;
  /** Whether Windows has stopped saying when that PowerPoint was started. */
  #isHidden = false;
  /** What PowerPoint or a dialog said last. */
  #words = "";
  /** The name of the damaged deck, from just before its double-click. */
  #damaged: string | undefined;
  /** The window that offers to repair it. */
  #offer = "";
  /** The last deck that was clicked. A dialog before the next click belongs to it. */
  #last: Row = this.whole;

  constructor(eyes: Eyes, folder: string) {
    this.eyes = eyes;
    this.folder = folder;
  }

  /**
   * Writes each window that asks somebody something into a row, and ends the run. Every list of windows comes here first, so that none is lost
   * when the list was only asked for something else. Once the damaged deck is clicked, its own offer is given back and nothing ends.
   */
  async #account(
    row: Row,
    look: Look,
    beforeClick = false,
  ): Promise<string | undefined> {
    let offer: string | undefined;
    let isAsked = false;
    const isOver = !beforeClick && this.#damaged !== undefined && row.isClicked;
    for (const window of look.windows) {
      if (window.kind === "other" || this.#reported.has(keyOf(window)))
        continue;
      const words = await this.eyes.words(window);
      if (words !== "") this.#words = words;
      const isOffer = offersRepair(words);
      // PowerPoint also has a bare window while a deck opens, and that asks nothing.
      if (window.kind === "bare" && !isOffer) continue;
      const text = this.#describe(window, look, words);
      if (
        isOffer &&
        !beforeClick &&
        this.#damaged !== undefined &&
        window.process === this.#office?.id &&
        plain(words).includes(this.#damaged)
      ) {
        offer = text;
        this.#offer = keyOf(window);
        continue;
      }
      this.#reported.add(keyOf(window));
      (isOver ? this.whole : row).faults.push(text);
      isAsked = true;
    }
    if (isAsked && !isOver) throw new Stop();
    return offer;
  }

  /** What stands on the screen, or the end of the run when Windows doesn't say or somebody has to answer a dialog. */
  async #look(row: Row): Promise<Look & { readonly offer?: string }> {
    try {
      const end = performance.now() + seconds(5);
      for (;;) {
        const seen = await this.eyes.look();
        const offer = await this.#account(row, seen);
        const look = offer === undefined ? seen : { ...seen, offer };
        const office = this.#office;
        if (office === undefined) return look;
        const now = look.processes.find(({ id }) => id === office.id);
        if (now?.start === office.start) return look;
        if (now?.start !== null) {
          row.faults.push("The PowerPoint that had the decks has ended");
          throw new Stop();
        }
        // Windows also hides the start of a program that is just ending.
        if (!this.#isHidden && performance.now() < end) {
          await sleep(1);
          continue;
        }
        this.#isHidden = true;
        if (!row.unchecked.includes(HIDDEN)) row.unchecked.push(HIDDEN);
        return look;
      }
    } catch (cause) {
      if (cause instanceof Stop) throw cause;
      row.faults.push(
        `Nobody could look for dialogs, because Windows didn't list the windows: ${messageOf(cause)}`,
      );
      throw new Stop();
    }
  }

  /** The program of a window, its title and its words. */
  #describe(window: Window, look: Look, words: string) {
    const program = look.processes.find(({ id }) => id === window.process);
    const title = window.title === "" ? "without a title" : `"${window.title}"`;
    return `${program === undefined ? "A program" : programOf(program)} (process ${String(window.process)}) shows a window ${title}${words === "" ? ", and its words can't be read" : `: ${words}`}`;
  }

  /** Writes each of these windows into a row, once. */
  async #report(row: Row, windows: ReadonlyArray<Window>, look: Look) {
    for (const window of windows) {
      if (this.#reported.has(keyOf(window))) continue;
      this.#reported.add(keyOf(window));
      row.faults.push(
        this.#describe(window, look, await this.eyes.words(window)),
      );
    }
  }

  /** Waits for an answer and looks for dialogs meanwhile, because PowerPoint gives none while one is open. */
  async #during<A>(
    row: Row,
    what: string,
    limit: number,
    asked: Promise<Outcome<A>>,
  ): Promise<Outcome<A>> {
    const answer = asked.then(
      (outcome) => ({ outcome }),
      (cause: unknown) => ({ gone: messageOf(cause) }),
    );
    const end = performance.now() + seconds(limit);
    for (;;) {
      const now = await Promise.race([answer, sleep(1)]);
      if (now !== undefined) {
        if ("gone" in now) {
          row.faults.push(`${what}: ${now.gone}`);
          throw new Stop();
        }
        return now.outcome;
      }
      if (performance.now() > end) {
        row.faults.push(`${what}: no answer within ${String(limit)} seconds`);
        const look = await this.#look(row);
        await this.#report(
          row,
          look.windows.filter(({ kind }) => kind !== "other"),
          look,
        );
        throw new Stop();
      }
      await this.#look(row);
    }
  }

  async #act<A>(
    row: Row,
    what: string,
    limit: number,
    asked: Promise<Outcome<A>>,
  ) {
    const outcome = await this.#during(row, what, limit, asked);
    await this.#look(row);
    return outcome;
  }

  /** Whether PowerPoint was asked to open a file, as somebody does with a double-click. */
  async #click(row: Row, file: string, macros: boolean): Promise<boolean> {
    const end = performance.now() + seconds(30);
    for (;;) {
      const asked = this.#hands.ask("click", {
        path: windowsPath(this.folder, file),
        sum: row.files.get(file) ?? "",
        macros,
        first: this.#last === this.whole,
      });
      const during = new Row(row.name);
      let outcome: Awaited<typeof asked>;
      try {
        outcome = await this.#during(during, "The double-click", 120, asked);
      } catch (cause) {
        // Only the answer says whether a dialog was there before the double-click, and so which deck it belongs to.
        const late = await Promise.race([
          asked.catch(() => undefined),
          sleep(10),
        ]);
        const answer =
          late !== undefined && "value" in late ? late.value : undefined;
        if (answer?.why === "running") throw new Running();
        const isBefore = answer?.clicked === false;
        if (answer?.clicked === true) {
          row.isClicked = true;
          this.#last = row;
        }
        const isOver = this.#damaged !== undefined && row.isClicked;
        (isBefore ? this.#last : isOver ? this.whole : row).faults.push(
          ...during.faults,
        );
        row.unchecked.push(...during.unchecked);
        if (answer?.why === "windows" && answer.look !== null)
          await this.#account(this.#last, answer.look, true);
        if (isOver) return true;
        throw cause;
      }
      row.unchecked.push(...during.unchecked);
      if ("said" in outcome) {
        row.faults.push(`It wasn't opened: ${outcome.said}`);
        return false;
      }
      const { clicked, why, said, look } = outcome.value;
      if (clicked) {
        row.isClicked = true;
        this.#last = row;
        return true;
      }
      if (why === "file") {
        row.faults.push(said ?? "It wasn't opened");
        return false;
      }
      if (why === "macros") {
        row.unchecked.push(
          `It stays closed, because its macros might run: ${said ?? "nobody knows the settings"}`,
        );
        return false;
      }
      if (why === "running" || look === null) throw new Running();
      await this.#account(this.#last, look, true);
      const open = look.windows.filter(({ kind }) => kind !== "other");
      // What PowerPoint shows while a deck opens can stay for some seconds.
      if (
        open.some(({ kind }) => kind === "dialog") ||
        performance.now() > end
      ) {
        await this.#report(this.#last, open, look);
        throw new Stop();
      }
      await sleep(1);
    }
  }

  async #wait({ row, deck }: Job) {
    const end = performance.now() + seconds(120);
    this.#words = "";
    let named: number | undefined;
    for (;;) {
      // PowerPoint answers nobody while it offers a repair, so the look comes first.
      await this.#look(row);
      const state = await this.#act(
        row,
        "Waiting for the deck",
        60,
        this.#hands.ask("state", { path: windowsPath(this.folder, deck.file) }),
      );
      if ("said" in state) this.#words = state.said;
      else if (state.value.open) {
        await this.#account(row, state.value.look);
        // The window of a deck gets its title a little later, and only that says which PowerPoint it is.
        named ??= performance.now() + seconds(10);
        if (
          (state.value.process?.start ?? null) !== null ||
          performance.now() > named
        )
          return state.value;
      } else this.#words = state.value.said ?? this.#words;
      if (performance.now() > end) {
        row.faults.push(
          `PowerPoint didn't open it within 120 seconds${this.#words === "" ? "" : `. The last words were: ${this.#words}`}`,
        );
        throw new Stop();
      }
      await sleep(1);
    }
  }

  /** The decks count for one PowerPoint only, which its number and its start tell apart from every other one. */
  #belongs(row: Row, process: Process | null) {
    if (process === null)
      row.unchecked.push("Windows doesn't say which PowerPoint has it");
    else if (process.start === null) {
      if (!row.unchecked.includes(HIDDEN)) row.unchecked.push(HIDDEN);
    } else if (this.#office === undefined) this.#office = process;
    else if (
      this.#office.id !== process.id ||
      this.#office.start !== process.start
    ) {
      row.faults.push("It opened in another PowerPoint than the decks before");
      throw new Stop();
    }
  }

  async open(job: Job) {
    const { row, deck, read } = job;
    if (!(await this.#click(row, deck.file, read.deck.hasMacros))) return;
    const state = await this.#wait(job);
    this.#belongs(row, state.process);
    if (state.readonly)
      row.faults.push(
        'PowerPoint opened it read-only, and "Edit Data" needs a deck that can be written',
      );
    if (state.slides !== read.deck.slides)
      row.faults.push(
        `PowerPoint shows ${String(state.slides)} slides, and the file has ${String(read.deck.slides)}`,
      );
    const listed = (charts: ReadonlyArray<readonly [number, number]>) =>
      charts
        .map(([slide, shape]) => `${String(slide)}/${String(shape)}`)
        .toSorted()
        .join(", ");
    const [there, here] = [
      listed(state.charts),
      listed(read.deck.charts.map(({ slide, shape }) => [slide, shape])),
    ];
    if (there !== here)
      row.faults.push(
        `PowerPoint has other charts than the file, by slide and number: ${there || "none"} in place of ${here || "none"}`,
      );
    await this.#pictures(job, state);
    await this.#charts(job);
  }

  async #pictures(
    { row, deck }: Job,
    state: { slides: number; width: number; height: number },
  ) {
    const height = Math.round((WIDTH * state.height) / state.width);
    row.slides = state.slides;
    for (let slide = 1; slide <= state.slides; slide++) {
      const name = `${deck.file.slice(0, 2)}-slide-${String(slide).padStart(2, "0")}.png`;
      const outcome = await this.#act(
        row,
        `The picture of slide ${String(slide)}`,
        120,
        this.#hands.ask("picture", {
          path: windowsPath(this.folder, deck.file),
          slide,
          to: windowsPath(this.folder, name),
          width: WIDTH,
          height,
        }),
      );
      let fault = "said" in outcome ? outcome.said : undefined;
      try {
        const file = fs.readFileSync(path.join(this.folder, name));
        fault ??= await pictureFault(file, WIDTH, height);
        if (fault === undefined) row.files.set(name, sumOf(file));
      } catch (cause) {
        fault ??= messageOf(cause);
      }
      if (fault !== undefined) row.faults.push(`${name}: ${fault}`);
    }
  }

  async #charts({ row, deck, read }: Job) {
    const inside = read.deck.charts.filter(({ sheet }) => sheet !== undefined);
    let good = 0;
    for (const chart of inside) {
      const where = `"${chart.name}" on slide ${String(chart.slide)}`;
      const faults = await this.#compare(row, deck, chart, where);
      if (faults === undefined) continue;
      if (faults.length === 0) good++;
      row.faults.push(
        ...faults.slice(0, 10),
        ...(faults.length > 10
          ? [`${where}: ${String(faults.length - 10)} more places differ`]
          : []),
      );
    }
    const outside = read.deck.charts.length - inside.length;
    if (inside.length > 0)
      row.notes.push(
        `${String(good)} of ${String(inside.length)} charts are the same in the file, in PowerPoint and behind "Edit Data"`,
      );
    if (outside > 0)
      row.notes.push(
        `${String(outside)} more charts have their workbook outside of the deck, so nobody can compare them`,
      );
  }

  /** Where the three disagree, or nothing when they couldn't be compared and a row says why. */
  async #compare(
    row: Row,
    { file, charts }: Job["deck"],
    { slide, shape, sheet = "", series }: Chart,
    where: string,
  ): Promise<ReadonlyArray<string> | undefined> {
    const at = { path: windowsPath(this.folder, file), slide, shape };
    const lines = series.flatMap((x) => [x.name, x.categories, x.values]);
    // Reading the series before "Edit Data" can end PowerPoint.
    const cells = await this.#act(
      row,
      `"Edit Data" of ${where}`,
      120,
      this.#hands.ask("cells", {
        ...at,
        sheet,
        areas: lines.map((line) => (line === undefined ? "" : areaOf(line))),
      }),
    );
    if ("said" in cells) {
      const isKnown =
        (charts?.closed ?? 0) > 0 &&
        cells.code.toLowerCase() === CLOSED.toLowerCase();
      (isKnown ? row.unchecked : row.faults).push(
        `${where} wasn't compared, because "Edit Data" failed with ${cells.code}: ${cells.said}`,
      );
      return undefined;
    }
    const ask = () =>
      this.#act(
        row,
        `The series of ${where}`,
        120,
        this.#hands.ask("series", at),
      );
    let found = await ask();
    if ("value" in found && found.value.series.length === 0) {
      await sleep(2);
      found = await ask();
      row.notes.push(
        `${where} came back without any series, and was asked again after 2 seconds`,
      );
    }
    if ("said" in found) {
      row.faults.push(
        `${where} wasn't compared, because PowerPoint didn't give its series: ${found.said}`,
      );
      return undefined;
    }
    const shownSeries = found.value.series;
    if (shownSeries.length !== series.length)
      return [
        `${where} has ${String(shownSeries.length)} series in PowerPoint, and ${String(series.length)} in the file`,
      ];
    return series.flatMap((one, i) => {
      const inPowerPoint = shownSeries[i];
      return (["name", "categories", "values"] as const).flatMap((part, k) => {
        const line = one[part];
        const behind = cells.value.areas[i * 3 + k] ?? [];
        const given =
          part === "name"
            ? inPowerPoint === undefined
              ? []
              : [inPowerPoint.name]
            : (inPowerPoint?.[part] ?? []);
        const length = Math.max(
          line?.values.length ?? 0,
          behind.length,
          given.length,
        );
        return Array.from({ length }, (_, p) => {
          const value = line?.values[p] ?? null;
          const [x, y] = [given[p], behind[p]].map((cell) =>
            cell === undefined ? undefined : seenOf(cell),
          );
          return p < (line?.values.length ?? 0) &&
            agrees(x, value) &&
            agrees(y, value)
            ? undefined
            : `${where}, series ${String(i + 1)}, ${line?.cells[p] ?? `point ${String(p + 1)} of its ${part}`}: the file has ${shown(value)}, PowerPoint has ${shownSeen(x)}, and "Edit Data" has ${shownSeen(y)}`;
        }).filter((x) => x !== undefined);
      });
    });
  }

  /**
   * Opens a damaged deck at the very end, because PowerPoint opens nothing else while it offers a repair. Without this, a run in which nobody
   * can see such an offer would look good.
   */
  async damage(row: Row, file: string) {
    const office = this.#office;
    if (office === undefined) {
      row.unchecked.push(
        "It wasn't opened, because nobody knows which PowerPoint has the other decks",
      );
      return;
    }
    const name = plain(path.parse(file).name);
    this.#damaged = name;
    if (!(await this.#click(row, file, false))) return;
    this.#words = "";
    const end = performance.now() + seconds(90);
    while (performance.now() < end) {
      const { windows, offer } = await this.#look(row);
      if (offer !== undefined) {
        // Reading the words took a while. By now another PowerPoint can have the number, or a dialog can be there.
        await this.#look(row);
        this.#reported.add(this.#offer);
        row.notes.push(`PowerPoint noticed the damage. ${offer}`);
        return;
      }
      if (
        windows.some(
          ({ kind, process, title }) =>
            kind === "other" &&
            process === office.id &&
            plain(title).startsWith(name),
        )
      ) {
        row.faults.push("PowerPoint opened it without a word");
        return;
      }
      await sleep(1);
    }
    row.faults.push(
      `PowerPoint didn't offer to repair it within 90 seconds${this.#words === "" ? "" : `. The last words were: ${this.#words}`}`,
    );
  }

  end() {
    this.#hands.end();
  }

  /** The last look: what is open, and dialogs that no row has yet. */
  async finish(): Promise<ReadonlyArray<string>> {
    try {
      await sleep(2);
      const look = await this.eyes.look();
      await this.#report(
        this.whole,
        look.windows.filter(({ kind }) => kind !== "other"),
        look,
      );
      return look.processes.length === 0
        ? ["Neither PowerPoint nor Excel runs."]
        : look.processes.map((program) => {
            const titles = look.windows
              .filter(
                ({ process, title }) => process === program.id && title !== "",
              )
              .map(({ title }) => title);
            return `${programOf(program)} (process ${String(program.id)}): ${titles.join(", ") || "no window"}`;
          });
    } catch (cause) {
      const why = `Windows didn't say which programs and windows are open: ${messageOf(cause)}`;
      this.whole.faults.push(why);
      return [`${why}. Look for PowerPoint and Excel yourself.`];
    }
  }
}

const stateOf = ({ faults, unchecked }: Row) =>
  faults.length > 0 ? "a fault" : unchecked.length > 0 ? "not checked" : "good";

/** Looks at the copy and the pictures of a deck once more, because somebody can change or move them until the end. */
function lookAgain(
  { name, slides, files, faults, notes }: Row,
  folder: string,
) {
  let pictures = 0;
  for (const [file, sum] of files) {
    const isCopy = file === name;
    const place = path.join(folder, file);
    let fault: string;
    try {
      if (sumOf(fs.readFileSync(place)) === sum) {
        if (!isCopy) pictures++;
        continue;
      }
      fault = `Somebody changed ${isCopy ? "its copy" : file}`;
    } catch (cause) {
      fault = `${isCopy ? "Its copy" : file} ${fs.existsSync(place) ? `can't be read: ${messageOf(cause)}` : "isn't in the folder any more"}`;
    }
    // The double-click can have said so already.
    if (!faults.includes(fault)) faults.push(fault);
  }
  if (slides !== undefined)
    notes.push(
      `${String(pictures)} of ${String(slides)} slides have a picture`,
    );
}

function reportOf(
  rows: ReadonlyArray<Row>,
  open: ReadonlyArray<string>,
  folder: string,
) {
  const count = (state: string) =>
    String(rows.filter((row) => stateOf(row) === state).length);
  return `# What PowerPoint made of the decks

${count("good")} good, ${count("a fault")} with a fault, ${count("not checked")} not checked. The last rows are a damaged deck, which PowerPoint should offer to repair, and the run as a whole.

${rows
  .map((row) =>
    [
      `- **${row.name}: ${stateOf(row)}**`,
      ...row.faults.map((x) => `  - Fault: ${x}`),
      ...row.unchecked.map((x) => `  - Not checked: ${x}`),
      ...row.notes.map((x) => `  - ${x}`),
    ]
      .map((line) => line.replace(/\s+$/gm, "").replace(/\r?\n/g, " "))
      .join("\n"),
  )
  .join("\n")}

## What is open

${open.map((line) => `- ${line}`).join("\n")}

The copies and the pictures are in \`${folder}\`. This program closed nothing and deleted nothing.

## What to do now

1. Look at the pictures, and compare them with what \`README.md\` beside the decks says.
2. If anybody changed one of the open decks or workbooks, save that somewhere else first.
3. Then close only the test files. Answer an offer to repair with "Cancel". Close the decks in PowerPoint before you touch Excel, because Excel gives no answer while PowerPoint holds its workbooks. Nothing else has to be saved.
4. Delete the folder once nothing in it is needed any more.
`;
}

async function main(given: ReadonlyArray<string>): Promise<number> {
  const refuse = (why: string) => {
    console.error(why);
    return 2;
  };
  const [place, ...numbers] = given;
  if (place === undefined || place.startsWith("-")) return refuse(USAGE);
  const chosen = choose(numbers);
  if (typeof chosen === "string") return refuse(chosen);
  const opened = openFolder(place);
  if (typeof opened === "string") return refuse(opened);

  const eyes = new Eyes();
  let run: Run | undefined;
  try {
    let folder: string;
    try {
      const temp = await eyes.temp();
      const { processes } = await eyes.look();
      if (processes.length > 0)
        return refuse(
          `${[...new Set(processes.map(programOf))].join(" and ")} is running. Close PowerPoint and Excel first. Nothing was changed.`,
        );
      folder = fs.mkdtempSync(path.join(temp, "office-blood-decks-"));
    } catch (cause) {
      return refuse(`It couldn't start: ${messageOf(cause)}`);
    }
    process.once("SIGINT", () => {
      console.error(
        `Stopped. PowerPoint and Excel can have test files open, and the copies are in ${folder}. Nothing was closed or deleted.`,
      );
      process.exit(130);
    });
    console.error(`The copies and pictures go to ${folder}`);

    const rows: Array<Row> = [];
    const jobs: Array<Job> = [];
    for (const deck of chosen) {
      const row = new Row(deck.file);
      rows.push(row);
      const { read, faults } = readRow(opened, deck);
      row.faults.push(...faults);
      if (read === undefined) continue;
      try {
        // "wx" never writes over a file.
        fs.writeFileSync(path.join(folder, deck.file), read.bytes, {
          flag: "wx",
        });
        row.files.set(row.name, sumOf(read.bytes));
        jobs.push({ row, deck, read });
      } catch (cause) {
        row.faults.push(`It couldn't be copied: ${messageOf(cause)}`);
      }
    }
    run = new Run(eyes, folder);
    const broken = new Row(`Damaged ${randomName()}.pptx`);
    rows.push(broken, run.whole);
    const [source] = jobs
      .filter(({ read }) => !read.deck.hasMacros)
      .toSorted((a, b) => a.read.bytes.length - b.read.bytes.length);
    try {
      if (source !== undefined) {
        const file = damaged(source.read.bytes);
        fs.writeFileSync(path.join(folder, broken.name), file, { flag: "wx" });
        broken.files.set(broken.name, sumOf(file));
      }
      for (const job of jobs) {
        await run.open(job);
        console.error(`${job.row.name}: ${stateOf(job.row)}`);
      }
      if (source === undefined)
        broken.unchecked.push("No deck of this run can be damaged for it");
      else await run.damage(broken, broken.name);
    } catch (cause) {
      if (cause instanceof Running)
        return refuse(
          `PowerPoint or Excel was started meanwhile, so no deck was opened. The copies stay in ${folder}.`,
        );
      if (!(cause instanceof Stop))
        run.whole.faults.push(`The program failed: ${messageOf(cause)}`);
      for (const row of [...jobs.map((job) => job.row), broken])
        if (!row.isClicked && row.faults.length + row.unchecked.length === 0)
          row.unchecked.push("It wasn't opened, because the run ended before");
    }

    const open = await run.finish();
    for (const row of rows) lookAgain(row, folder);
    const codeOf = () =>
      rows.some(({ faults }) => faults.length > 0)
        ? 1
        : rows.some(({ unchecked }) => unchecked.length > 0)
          ? 3
          : 0;
    const file = path.join(folder, "report.md");
    try {
      fs.writeFileSync(file, reportOf(rows, open, folder), { flag: "wx" });
    } catch (cause) {
      run.whole.faults.push(
        `The report isn't in the folder: ${messageOf(cause)}`,
      );
    }
    console.log(reportOf(rows, open, folder));
    return codeOf();
  } finally {
    eyes.end();
    run?.end();
  }
}

if (import.meta.main) process.exit(await main(process.argv.slice(2)));

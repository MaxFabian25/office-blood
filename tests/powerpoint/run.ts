/** Runs `check.ts` as somebody does, on a computer whose Windows, PowerPoint and Excel are stand-ins. */
import * as fs from "node:fs";
import { availableParallelism, tmpdir } from "node:os";
import * as path from "node:path";
import { Effect, Schema, Semaphore } from "effect";
import { madeDeck, SHOWN } from "./made.ts";

const HERE = import.meta.dirname;
const Process = Schema.Struct({
  id: Schema.Finite,
  name: Schema.String,
  start: Schema.String,
  command: Schema.String,
  answers: Schema.Boolean,
  ends: Schema.Finite,
  decks: Schema.Array(Schema.Unknown),
  books: Schema.Array(Schema.Unknown),
  dialogs: Schema.Array(Schema.Unknown),
  views: Schema.Finite,
});
const World = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.StructWithRest(
      Schema.Struct({
        clock: Schema.Finite,
        processes: Schema.Array(Process),
        log: Schema.Array(Schema.String),
      }),
      // What only the stand-ins need.
      [Schema.Record(Schema.String, Schema.Unknown)],
    ),
  ),
  { onExcessProperty: "error" },
);

/** What PowerPoint asks about a damaged deck. */
export const DAMAGE =
  "PowerPoint found a problem with content in one-slide-is-cut.pptx. PowerPoint can attempt to repair the presentation.";

/** One point, as a PNG. */
const PICTURE =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAAAAAA6fptVAAAACklEQVR4nGP4DwABAQEAsTj2FAAAAABJRU5ErkJggg==";

export const program = (
  id: number,
  name: "POWERPNT" | "EXCEL",
  more: Partial<typeof Process.Type> = {},
) => ({
  id,
  name,
  start: `1${String(id)}`,
  command: "",
  answers: true,
  ends: -1,
  decks: [],
  books: [],
  dialogs: [],
  views: 0,
  ...more,
});

export interface Setting {
  /** The numbers of the decks that are asked for. */
  readonly only?: ReadonlyArray<string>;
  /** The decks in the folder, when they aren't the ones that are asked for. */
  readonly decks?: ReadonlyArray<{
    readonly file: string;
    readonly bytes: Buffer;
  }>;
  /** PowerShell that runs at each event of the computer, with `$event`, `$deck`, `$chart` and `$World`. */
  readonly on?: string;
  readonly world?: Readonly<Record<string, unknown>>;
  readonly limit?: number;
  /** Presses Ctrl+C once the computer has done this. */
  readonly stopAfter?: string;
  /** Changes the folders before the check starts. */
  readonly before?: (folder: string) => void;
}

/** Each run starts a PowerShell for every opening, so only as many go side by side as the computer has room for. */
const AT_ONCE = Math.min(
  6,
  Math.max(2, Math.floor(availableParallelism() / 2)),
);
const places = Semaphore.makeUnsafe(AT_ONCE);
export const check = (setting: Setting) =>
  Effect.runPromise(places.withPermit(Effect.promise(() => runOnce(setting))));

/** What somebody sees of one run, and what is left of it. */
async function runOnce({
  only = ["24"],
  decks = only.map((number) => madeDeck(number)),
  on = "",
  world = {},
  limit = 60,
  before,
  stopAfter,
}: Setting) {
  const folder = fs.mkdtempSync(path.join(tmpdir(), "office-blood-check-"));
  const at = (name: string) => path.join(folder, name);
  let copies = "";
  try {
    fs.mkdirSync(at("decks"));
    for (const { file, bytes } of decks)
      fs.writeFileSync(path.join(at("decks"), file), bytes);
    fs.mkdirSync(at("stand-ins"));
    const standIn = (name: string, text: string) => {
      fs.writeFileSync(path.join(at("stand-ins"), name), text);
    };
    standIn(
      "office.ps1",
      fs.readFileSync(path.join(HERE, "stand-ins/office.ps1"), "utf8"),
    );
    standIn("decks.json", JSON.stringify(SHOWN));
    standIn(
      "world.json",
      JSON.stringify({
        clock: 1000,
        // No real process has such an ID, so none is the PowerShell that runs the check.
        next: 100_000_001,
        processes: [],
        log: [],
        settings: [],
        damage: [DAMAGE],
        fail: [],
        readOnly: 0,
        picture: PICTURE,
        excelDelay: 1500,
        noSeries: false,
        noBook: false,
        noList: false,
        noSettings: false,
        skip: false,
        late: 0,
        other: "",
        reuse: "none",
        ...world,
      }),
    );
    standIn(
      "scenario.ps1",
      `function On([string] $event, [string] $deck, [int] $chart) {\n${on}\n}\n`,
    );
    before?.(folder);
    const child = Bun.spawn(
      [
        process.execPath,
        "--no-env-file",
        path.join(HERE, "check.ts"),
        at("decks"),
        at("results"),
        ...only,
        "--limit",
        String(limit),
        "--stand-ins",
        at("stand-ins"),
      ],
      { stdout: "pipe", stderr: "pipe" },
    );
    const computer = at("stand-ins/world.json");
    const watch = setInterval(() => {
      if (
        stopAfter === undefined ||
        !fs.readFileSync(computer, "utf8").includes(stopAfter)
      )
        return;
      clearInterval(watch);
      child.kill("SIGINT");
    }, 20);
    const [out, err, code] = await Promise.all([
      new Response(child.stdout).text(),
      new Response(child.stderr).text(),
      child.exited,
    ]);
    clearInterval(watch);
    copies = /The copies of the decks are in (.*)\.\n/.exec(out)?.[1] ?? "";
    const report = at("results/report.md");
    const names = (place: string) =>
      fs.existsSync(place)
        ? fs
            .readdirSync(place, { recursive: true })
            .map(String)
            .filter((name) => /\.pp|\.png$|\.md$/.test(name))
            .toSorted()
        : [];
    return {
      code,
      out: out + err,
      report: fs.existsSync(report) ? fs.readFileSync(report, "utf8") : "",
      ...World(fs.readFileSync(at("stand-ins/world.json"), "utf8")),
      /** The copies of decks that stay, because something may have them open. */
      copies: names(copies),
      results: names(at("results")),
    };
  } finally {
    fs.rmSync(folder, { recursive: true, force: true });
    if (copies !== "") fs.rmSync(copies, { recursive: true, force: true });
  }
}

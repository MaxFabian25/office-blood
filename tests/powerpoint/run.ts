/** Runs `open.ts` as somebody does, on a computer whose Windows, PowerPoint and Excel are stand-ins. */
import * as fs from "node:fs";
import { availableParallelism, tmpdir } from "node:os";
import * as path from "node:path";
import { Effect, Schema, Semaphore } from "effect";
import { DECKS } from "./decks.ts";
import { madeDeck, SHOWN } from "./made.ts";

const HERE = import.meta.dirname;
const World = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Struct({
      processes: Schema.Array(
        Schema.Struct({
          id: Schema.Finite,
          name: Schema.String,
          start: Schema.Unknown,
          books: Schema.Finite,
          decks: Schema.Array(Schema.Struct({ path: Schema.String })),
          dialogs: Schema.Array(Schema.Unknown),
          messages: Schema.Array(Schema.Unknown),
        }),
      ),
      log: Schema.Array(Schema.String),
      // The stand-ins alone use these.
      clock: Schema.Unknown,
      next: Schema.Unknown,
      settings: Schema.Unknown,
      damage: Schema.Unknown,
      fail: Schema.Unknown,
      readOnly: Schema.Unknown,
      picture: Schema.Unknown,
      noSeries: Schema.Unknown,
      noList: Schema.Unknown,
      skip: Schema.Unknown,
    }),
  ),
  { onExcessProperty: "error" },
);

/** What PowerPoint asks about a damaged deck. The stand-in puts the name of the deck in. */
export const DAMAGE =
  "PowerPoint found a problem with content in DECK. PowerPoint can attempt to repair the presentation.";
/** One point, as a PNG. */
export const PICTURE =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAAAAAA6fptVAAAACklEQVR4nGP4DwABAQEAsTj2FAAAAABJRU5ErkJggg==";

export const program = (id: number, name: "POWERPNT" | "EXCEL") => ({
  id,
  name,
  start: "1",
  decks: [],
  books: 0,
  dialogs: [],
  messages: [],
});

export interface Setting {
  /** The numbers of the decks that are asked for. */
  readonly only?: ReadonlyArray<string>;
  /** The decks in the folder, when they aren't the ones that are asked for. */
  readonly decks?: ReadonlyArray<string>;
  /** PowerShell that runs at each event of the computer, with `$event`, `$path`, `$deck`, `$chart` and `$World`. */
  readonly on?: string;
  readonly world?: Readonly<Record<string, unknown>>;
  /** What the stand-in shows, when it isn't what the decks have. */
  readonly shown?: (text: string) => string;
  readonly limit?: number;
  /** The path that the program gets for the folder with the decks, when it isn't the plain one. */
  readonly place?: (folder: string) => string;
}

/** Each run starts PowerShell twice, so only as many go side by side as the computer has room for. */
const places = Semaphore.makeUnsafe(
  Math.min(6, Math.max(2, Math.floor(availableParallelism() / 2))),
);
export const open = (setting: Setting) =>
  Effect.runPromise(places.withPermit(Effect.promise(() => runOnce(setting))));

/** What somebody sees of one run, and what is left of it. */
async function runOnce({
  only = ["24"],
  decks = only,
  on = "",
  world = {},
  shown = (text) => text,
  limit = 60,
  place = (folder) => folder,
}: Setting) {
  const folder = fs.mkdtempSync(path.join(tmpdir(), "office-blood-open-"));
  const at = (name: string) => path.join(folder, name);
  let root = "";
  try {
    fs.mkdirSync(at("decks"));
    for (const number of decks) {
      const { file, bytes } = madeDeck(number);
      fs.writeFileSync(path.join(at("decks"), file), bytes);
    }
    fs.mkdirSync(at("stand-ins"));
    const standIn = (name: string, text: string) => {
      fs.writeFileSync(path.join(at("stand-ins"), name), text);
    };
    standIn(
      "office.ps1",
      fs.readFileSync(path.join(HERE, "stand-ins/office.ps1"), "utf8"),
    );
    standIn("decks.json", shown(JSON.stringify(SHOWN)));
    standIn(
      "world.json",
      JSON.stringify({
        clock: 1000,
        // No real process has such an ID, so none is the PowerShell that runs the script.
        next: 100_000_001,
        processes: [],
        log: [],
        settings: [],
        damage: [DAMAGE],
        fail: [],
        readOnly: 0,
        picture: PICTURE,
        noSeries: false,
        noList: false,
        skip: false,
        ...world,
      }),
    );
    standIn(
      "scenario.ps1",
      `function On([string] $event, [string] $path, [string] $deck, [int] $chart) {\n${on}\n}\n`,
    );
    const child = Bun.spawn(
      [
        process.execPath,
        "--no-env-file",
        path.join(HERE, "open.ts"),
        place(at("decks")),
        ...only,
        "--limit",
        String(limit),
        "--stand-ins",
        at("stand-ins"),
      ],
      // The first look at the computer writes here.
      {
        stdout: "pipe",
        stderr: "pipe",
        env: { ...process.env, TMPDIR: folder },
      },
    );
    const [out, err, code] = await Promise.all([
      new Response(child.stdout).text(),
      new Response(child.stderr).text(),
      child.exited,
    ]);
    const named = /The copies of the decks are in (.*)\.\n/.exec(out)?.[1];
    if (named !== undefined)
      root = named.includes("\\")
        ? Bun.spawnSync(["wslpath", "-u", named]).stdout.toString().trim()
        : named;
    const files = new Map(
      root === ""
        ? []
        : fs
            .readdirSync(root, { recursive: true })
            .map(String)
            .filter((name) => fs.statSync(path.join(root, name)).isFile())
            .map((name) => [name, fs.readFileSync(path.join(root, name))]),
    );
    const kept = new Map(
      decks.map((number) => {
        const { file, bytes } = madeDeck(number);
        return [
          number,
          fs.readFileSync(path.join(at("decks"), file)).equals(bytes),
        ];
      }),
    );
    const { processes, log } = World(
      fs.readFileSync(at("stand-ins/world.json"), "utf8"),
    );
    return {
      code,
      out: out + err,
      processes,
      // Each run gives the damaged deck another name.
      log: log.map((x) => x.replace(/cut-.*/, "the damaged deck")),
      /** Everything in the folder that the program made on Windows. */
      files,
      /** Whether the deck that was given is as before. */
      isSame: (number: string) => kept.get(number) === true,
      isCopySame: (number: string) => {
        const { file, bytes } = madeDeck(number);
        return files.get(path.join(number, file))?.equals(bytes) === true;
      },
    };
  } finally {
    fs.rmSync(folder, { recursive: true, force: true });
    if (root !== "") fs.rmSync(root, { recursive: true, force: true });
  }
}

export const nameOf = (number: string) =>
  DECKS.find(({ file }) => file.startsWith(number))?.file ?? "";

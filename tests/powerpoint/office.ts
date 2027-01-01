/** Two helpers in Windows PowerShell, `open.ps1`: one looks at the windows while the other one waits for PowerPoint. */
import { spawn } from "node:child_process";
import * as path from "node:path";
import { createInterface } from "node:readline";
import { Schema } from "effect";

const POWERSHELL =
  "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe";
/** The tests name a program here that takes the place of Windows and Office. Then no PowerShell starts. */
const STAND_IN = process.env["POWERPOINT_STAND_IN"];
/** A stand-in answers at once, so nobody has to wait as long for it. */
const PACE = STAND_IN === undefined ? 1 : 0.05;
export const seconds = (count: number) => count * 1000 * PACE;
export const sleep = (count: number) => Bun.sleep(seconds(count));

const known = new Map<string, string>();
function converted(file: string, form: "-w" | "-u"): string {
  if (STAND_IN !== undefined) return file;
  const before = known.get(form + file);
  if (before !== undefined) return before;
  const { stdout, exitCode } = Bun.spawnSync(["wslpath", form, file]);
  if (exitCode !== 0) throw new Error(`Windows has no path for ${file}`);
  const found = stdout.toString().trim();
  known.set(form + file, found);
  return found;
}
/** A file in a folder, as Windows calls it. */
export const windowsPath = (folder: string, file: string) =>
  STAND_IN === undefined
    ? `${converted(folder, "-w")}\\${file}`
    : path.join(folder, file);
export const linuxPath = (file: string) => converted(file, "-u");

const Process = Schema.Struct({
  name: Schema.String,
  id: Schema.Finite,
  /** Nothing when Windows hides it. */
  start: Schema.NullOr(Schema.String),
});
export type Process = typeof Process.Type;
const Window = Schema.Struct({
  handle: Schema.String,
  process: Schema.Finite,
  /** "bare" is what PowerPoint shows while a deck opens, and also its offer to repair one. */
  kind: Schema.Literals(["dialog", "bare", "other"]),
  title: Schema.String,
  class: Schema.String,
});
export type Window = typeof Window.Type;
const Look = Schema.Struct({
  processes: Schema.Array(Process),
  windows: Schema.Array(Window),
});
export type Look = typeof Look.Type;
const Words = Schema.Struct({
  words: Schema.Array(Schema.String),
  why: Schema.NullOr(Schema.String),
});
const Cell = Schema.Tuple([
  Schema.Literals(["none", "text", "bool", "number", "error"]),
  Schema.String,
]);
export type Cell = typeof Cell.Type;

/** What each request gives. */
const SCHEMAS = {
  hello: Schema.Struct({ temp: Schema.String }),
  look: Look,
  words: Words,
  names: Words,
  click: Schema.Struct({
    clicked: Schema.Boolean,
    why: Schema.NullOr(
      Schema.Literals(["file", "macros", "running", "windows"]),
    ),
    said: Schema.NullOr(Schema.String),
    look: Schema.NullOr(Look),
  }),
  state: Schema.Union([
    Schema.Struct({
      open: Schema.Literal(true),
      slides: Schema.Finite,
      width: Schema.Finite,
      height: Schema.Finite,
      /** The slide and the number of the frame of each chart. */
      charts: Schema.Array(Schema.Tuple([Schema.Finite, Schema.Finite])),
      readonly: Schema.Boolean,
      look: Look,
      process: Schema.NullOr(Process),
    }),
    Schema.Struct({
      open: Schema.Literal(false),
      said: Schema.NullOr(Schema.String),
    }),
  ]),
  picture: Schema.Struct({}),
  cells: Schema.Struct({ areas: Schema.Array(Schema.Array(Cell)) }),
  series: Schema.Struct({
    series: Schema.Array(
      Schema.Struct({
        name: Cell,
        categories: Schema.Array(Cell),
        values: Schema.Array(Cell),
      }),
    ),
  }),
};
type Answers = {
  readonly [K in keyof typeof SCHEMAS]: (typeof SCHEMAS)[K]["Type"];
};
/** An answer with more in it comes from another version of `open.ps1`. */
const reader = <A>(schema: Schema.Decoder<A>): ((x: unknown) => A) =>
  Schema.decodeUnknownSync(schema, { onExcessProperty: "error" });
const READERS: {
  readonly [K in keyof Answers]: (x: unknown) => Answers[K];
} = {
  hello: reader(SCHEMAS.hello),
  look: reader(SCHEMAS.look),
  words: reader(SCHEMAS.words),
  names: reader(SCHEMAS.names),
  click: reader(SCHEMAS.click),
  state: reader(SCHEMAS.state),
  picture: reader(SCHEMAS.picture),
  cells: reader(SCHEMAS.cells),
  series: reader(SCHEMAS.series),
};

/** What `open.ps1` is asked for. */
export interface Requests {
  readonly hello: object;
  readonly look: object;
  readonly words: { readonly handle: string };
  readonly names: { readonly handle: string };
  readonly click: {
    readonly path: string;
    /** Its SHA-256. A copy that somebody changed stays closed. */
    readonly sum: string;
    readonly macros: boolean;
    /** Nothing of Office may run yet. */
    readonly first: boolean;
  };
  readonly state: { readonly path: string };
  readonly picture: {
    readonly path: string;
    readonly slide: number;
    readonly to: string;
    readonly width: number;
    readonly height: number;
  };
  readonly cells: {
    readonly path: string;
    readonly slide: number;
    readonly shape: number;
    readonly sheet: string;
    /** Such as `B2:B5`. */
    readonly areas: ReadonlyArray<string>;
  };
  readonly series: {
    readonly path: string;
    readonly slide: number;
    readonly shape: number;
  };
}

export type Outcome<A> =
  | { readonly value: A }
  /** It says that it didn't work, and another request may. */
  | { readonly said: string; readonly code: string };

const decodeLine = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Union([
      Schema.Struct({
        id: Schema.Finite,
        ok: Schema.Literal(true),
        value: Schema.Unknown,
      }),
      Schema.Struct({
        id: Schema.Finite,
        ok: Schema.Literal(false),
        said: Schema.String,
        code: Schema.String,
      }),
    ]),
  ),
  { onExcessProperty: "error" },
);

/** One helper. It ends when its input does, and it never ends anything else. */
export class Helper {
  readonly #child;
  readonly #waiting = new Map<
    number,
    { readonly done: (line: string) => void; readonly fail: (x: Error) => void }
  >();
  #last = 0;
  #errors = "";
  #gone: Error | undefined;

  constructor() {
    this.#child =
      STAND_IN === undefined
        ? spawn(
            POWERSHELL,
            [
              "-NoProfile",
              "-NonInteractive",
              "-ExecutionPolicy",
              "Bypass",
              "-File",
              windowsPath(import.meta.dirname, "open.ps1"),
            ],
            // The programs of Windows can't start in a folder of Linux.
            { cwd: "/mnt/c/Windows" },
          )
        : spawn(process.execPath, ["--no-env-file", STAND_IN]);
    createInterface({ input: this.#child.stdout }).on("line", (line) => {
      const id = /"id":(\d+)/.exec(line)?.[1];
      const waiting = this.#waiting.get(Number(id));
      this.#waiting.delete(Number(id));
      waiting?.done(line);
    });
    this.#child.stderr.on("data", (x: Buffer) => {
      this.#errors = `${this.#errors}${x.toString()}`.slice(-2000);
    });
    const end = (why: string) => {
      this.#gone = new Error(`The helper in Windows ended. ${why}`.trim());
      for (const { fail } of this.#waiting.values()) fail(this.#gone);
      this.#waiting.clear();
    };
    this.#child.on("error", ({ message }) => {
      end(message);
    });
    this.#child.on("close", () => {
      end(this.#errors.trim());
    });
    // Without this, a helper that is gone already would end this program.
    this.#child.stdin.on("error", () => undefined);
  }

  /** Rejects when the helper is gone, or says something that nobody understands. */
  async ask<K extends keyof Requests>(
    kind: K,
    what: Requests[K],
  ): Promise<Outcome<Answers[K]>> {
    if (this.#gone !== undefined) throw this.#gone;
    const id = ++this.#last;
    const { promise, resolve, reject } = Promise.withResolvers<string>();
    this.#waiting.set(id, { done: resolve, fail: reject });
    this.#child.stdin.write(`${JSON.stringify({ id, do: kind, ...what })}\n`);
    const answer = decodeLine(await promise);
    if (!answer.ok) return answer;
    return { value: READERS[kind](answer.value) };
  }

  end() {
    this.#child.stdin.end();
    // When Windows doesn't answer at all, this program still has to end.
    this.#child.unref();
    this.#child.stdout.destroy();
    this.#child.stderr.destroy();
  }
}

/** Looks at the windows of Office. It never waits for long, and another helper takes over from one that gives no answer. */
export class Eyes {
  #helper = new Helper();

  async #ask<K extends "hello" | "look" | "words" | "names">(
    kind: K,
    what: Requests[K],
    limit: number,
  ): Promise<Answers[K]> {
    const late = Symbol("late");
    try {
      const answer = await Promise.race([
        this.#helper.ask(kind, what),
        sleep(limit).then(() => late),
      ]);
      if (typeof answer === "symbol")
        throw new Error("Windows gave no answer in time");
      if ("value" in answer) return answer.value;
      throw new Error(answer.said);
    } catch (cause) {
      this.#helper.end();
      this.#helper = new Helper();
      throw cause;
    }
  }

  /** The folder of Windows for temporary files. PowerShell may still be starting. */
  async temp() {
    return linuxPath((await this.#ask("hello", {}, 100)).temp);
  }
  look() {
    return this.#ask("look", {}, 100);
  }

  /** What a window says, and nothing when nobody can read it: what Windows reads from its picture, and then the names of its parts. */
  async words({ handle, kind }: Window): Promise<string> {
    const found: Array<string> = [];
    for (const way of kind === "bare"
      ? (["words"] as const)
      : (["words", "names"] as const))
      try {
        const words = (await this.#ask(way, { handle }, 40)).words.join(" ");
        if (words.trim() !== "") found.push(words);
      } catch {
        // The window is reported without these words.
      }
    return found.join(" | ");
  }

  end() {
    this.#helper.end();
  }
}

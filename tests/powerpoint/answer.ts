/** What `check.ps1` writes about one opening, and what may be open after it. */
import * as fs from "node:fs";
import { Schema } from "effect";

const Process = { id: Schema.Finite, start: Schema.String };
const Text = { text: Schema.String };
const line = <A extends Schema.Struct.Fields, K extends string>(
  kind: K,
  fields: A,
) =>
  Schema.Struct({
    kind: Schema.Literal(kind),
    opening: Schema.String,
    ...fields,
  });
const Values = Schema.Array(Schema.String);

const Line = Schema.Union([
  line("helper", Process),
  line("late", Text),
  line("fault", Text),
  line("note", Text),
  line("open", { key: Schema.String, ...Text }),
  line("shut", { key: Schema.String }),
  line("own", { ...Process, name: Schema.String }),
  line("quit", Process),
  line("gone", Process),
  line("version", Text),
  line("slides", { count: Schema.Finite }),
  line("charts", {
    charts: Schema.Array(
      Schema.Struct({ slide: Schema.Finite, name: Schema.String }),
    ),
  }),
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
          categories: Values,
          values: Values,
        }),
      ),
    ),
    /** Whether the chart had no series at first. */
    again: Schema.optionalKey(Schema.Boolean),
  }),
  line("picture", { name: Schema.String, sha: Schema.String }),
  line("dialog", {
    window: Schema.String,
    /** Whether it came from the PowerPoint that this opening started. */
    isOwn: Schema.Boolean,
    title: Schema.String,
    words: Values,
    isRead: Schema.Boolean,
  }),
  line("process", { ...Process, name: Schema.String }),
  line("folder", Text),
  line("location", { key: Schema.String }),
  line("trusted", { key: Schema.String, text: Schema.NullOr(Schema.String) }),
  line("warnings", { key: Schema.String, ...Text }),
  line("done", {}),
  line("end", {}),
]);
type Line = typeof Line.Type;
type Kind = Line["kind"];
type Of<K extends Kind> = Extract<Line, { readonly kind: K }>;

const decode = Schema.decodeUnknownSync(Schema.fromJsonString(Line), {
  onExcessProperty: "error",
});

export class Answer {
  readonly lines: ReadonlyArray<Line>;
  /** Why it doesn't count as a whole answer to this opening. */
  readonly broken: string | undefined;

  constructor(file: string, opening: string) {
    const lines: Array<Line> = [];
    let broken: string | undefined;
    try {
      const text = fs.readFileSync(file, "utf8");
      for (const one of text.split("\n").slice(0, -1)) {
        const read = decode(one);
        if (read.opening !== opening)
          throw new Error("it has a line of another opening");
        lines.push(read);
      }
      if (!text.endsWith("\n")) throw new Error("its last line is cut");
    } catch (cause) {
      broken = `The answer can't be used: ${cause instanceof Error ? cause.message : String(cause)}`;
    }
    this.lines = lines;
    this.broken =
      broken ??
      (this.of("late").length === 0 && lines.at(-1)?.kind !== "end"
        ? "The check broke off"
        : undefined);
  }

  of<K extends Kind>(kind: K): ReadonlyArray<Of<K>> {
    return this.lines.filter((one): one is Of<K> => one.kind === kind);
  }
  has(kind: Kind) {
    return this.of(kind).length > 0;
  }
  /** What the check itself says is wrong. */
  get faults(): ReadonlyArray<string> {
    return [
      ...this.of("fault").map(({ text }) => text),
      ...this.of("late").map(({ text }) => `It hangs: ${text}`),
      ...(this.broken === undefined ? [] : [this.broken]),
    ];
  }
}

export interface Program {
  readonly id: number;
  readonly start: string;
  readonly name: string;
}
interface Entry {
  readonly key: string;
  readonly text: string;
}

const isSame = (a: Omit<Program, "name">, b: Omit<Program, "name">) =>
  a.id === b.id && a.start === b.start;

/** Every program of this check and everything that it opened, until it is shown to be closed. */
export class Ledger {
  readonly #own: Array<
    Program & { state: "running" | "quit" | "gone"; readonly from: string }
  > = [];
  readonly #open = new Map<string, Array<Entry>>();

  /** An answer that can't be used says nothing, so everything may be open then. */
  add(from: string, answer: Answer) {
    const entries = [...(this.#open.get(from) ?? [])];
    for (const one of answer.lines)
      if (one.kind === "open") entries.push({ key: one.key, text: one.text });
      else if (one.kind === "shut") {
        const at = entries.findIndex(({ key }) => key === one.key);
        if (at >= 0) entries.splice(at, 1);
      } else if (one.kind === "own")
        this.#own.push({
          id: one.id,
          start: one.start,
          name: one.name,
          state: "running",
          from,
        });
      else if (one.kind === "quit" || one.kind === "gone") {
        const found = this.#own.find((process) => isSame(process, one));
        if (found !== undefined) found.state = one.kind;
      }
    if (answer.broken?.startsWith("The answer") === true)
      entries.push({
        key: "deck",
        text: "whatever this opening opened",
      });
    this.#open.set(from, entries);
  }

  get own(): ReadonlyArray<Program> {
    return this.#own.filter(({ state }) => state !== "gone");
  }
  get ending(): ReadonlyArray<Program> {
    return this.#own.filter(({ state }) => state === "quit");
  }
  /** The paths of the copies that may be open. */
  get decks(): ReadonlyArray<string> {
    return [...this.#open.values()]
      .flat()
      .filter(({ key }) => key === "deck")
      .map(({ text }) => text);
  }
  isClosed(from: string) {
    return (this.#open.get(from) ?? []).length === 0;
  }

  /** Compares with what runs at the end, and says what may be open still, or has ended by itself. */
  settle(running: ReadonlyArray<Program>): ReadonlyArray<string> {
    // Nothing is open in a program that doesn't run.
    for (const [from, entries] of this.#open)
      this.#open.set(
        from,
        entries.filter(({ key }) =>
          running.some(
            ({ name }) =>
              name === (key.startsWith("edit-") ? "EXCEL" : "POWERPNT"),
          ),
        ),
      );
    return [
      ...this.#own.flatMap((process) => {
        const isThere = running.some(
          (one) =>
            one.id === process.id &&
            (one.start === "" || one.start === process.start),
        );
        const who = `${process.name} with the ID ${String(process.id)}, from ${process.from}`;
        if (isThere) return [`${who}, still runs. Look at it and close it`];
        return process.state === "running" ? [`${who}, ended by itself`] : [];
      }),
      ...[...this.#open].flatMap(([from, entries]) =>
        entries.map(
          ({ text }) => `This may still be open, from ${from}: ${text}`,
        ),
      ),
    ];
  }
}

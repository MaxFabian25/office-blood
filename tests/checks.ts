/** Runs `dist/checks`, the program that uses the package. */
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";

const PROGRAM =
  process.env["CHECKS"] ?? path.resolve(import.meta.dirname, "../dist/checks");

export interface Outcome {
  readonly code: number;
  readonly out: string;
  readonly err: string;
  readonly seconds: number;
  /** The most memory that it held, in MB. Only Linux says so. */
  readonly memory: number;
}

const PEAK = /VmHWM:\s+(\d+) kB\n/;

export async function run(...args: ReadonlyArray<string>): Promise<Outcome> {
  const start = performance.now();
  const child = Bun.spawn([PROGRAM, "--peak", ...args], {
    stdout: "pipe",
    stderr: "pipe",
  });
  const [out, notes, code] = await Promise.all([
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
    child.exited,
  ]);
  return {
    code,
    out,
    err: notes.replace(PEAK, ""),
    seconds: (performance.now() - start) / 1000,
    memory: Number(PEAK.exec(notes)?.[1] ?? 0) / 1024,
  };
}

/** One answer for each file. A program that stops early gives fewer, and that is an error here. */
const asker = <A>(command: string, schema: Schema.Decoder<A>) => {
  const decode = Schema.decodeUnknownSync(Schema.fromJsonString(schema), {
    onExcessProperty: "error",
  });
  return async (
    files: ReadonlyArray<string>,
    ...before: ReadonlyArray<string>
  ): Promise<ReadonlyArray<A>> => {
    const { code, out, err } = await run(command, ...before, ...files);
    const lines = out.split("\n").filter(Boolean);
    if (code !== 0 || lines.length !== files.length)
      throw new Error(
        `checks ${command} ended with ${String(code)} at ${files[lines.length] ?? "the end"}: ${err}`,
      );
    return lines.map((line) => decode(line));
  };
};

const head = { file: Schema.String, refused: Schema.String };
const Listed = Schema.Struct({
  ...head,
  parts: Schema.Array(
    Schema.Struct({
      name: Schema.String,
      size: Schema.Finite,
      crc: Schema.Finite,
    }),
  ),
});

const Cost = Schema.Struct({
  ...head,
  /** How much of each kind there was, or the parts that changed. */
  found: Schema.String,
  milliseconds: Schema.Finite,
  megabytes: Schema.Finite,
});
export type Cost = typeof Cost.Type;

/** What each call on a deck takes. Calls that follow each other have the names of all of them. */
const DeckCost = Schema.Struct({
  file: Schema.String,
  calls: Schema.Array(
    Schema.Struct({
      name: Schema.String,
      milliseconds: Schema.Finite,
      megabytes: Schema.Finite,
      refused: Schema.String,
    }),
  ),
});
export type DeckCost = typeof DeckCost.Type;

export interface Job {
  readonly file: string;
  /** Whether Excel isn't asked to calculate again. */
  readonly leave: boolean;
  /** Whether locked cells are changed too. */
  readonly protected: boolean;
  readonly steps: ReadonlyArray<{
    readonly kind: string;
    /** Nothing for the first one. */
    readonly sheet: string;
    /** A cell, or the name of a table for a new row. */
    readonly place: string;
    readonly text: string;
  }>;
}
const Edited = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Struct({ ...head, parts: Schema.Array(Schema.String) }),
  ),
  { onExcessProperty: "error" },
);

const Refused = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Struct({ refused: Schema.Array(Schema.String) }),
  ),
  { onExcessProperty: "error" },
);

export const ask = {
  /** Puts each formula into a cell of its own, one below the other, and says why it is refused, or nothing. `out` gets the others. */
  formulas: async (
    out: string,
    column: {
      readonly file: string;
      readonly sheet: string;
      readonly column: string;
      readonly first: number;
      readonly fills: boolean;
      readonly formulas: ReadonlyArray<string>;
    },
  ) => {
    const list = `${out}.json`;
    fs.writeFileSync(list, JSON.stringify(column));
    const { code, out: answer, err } = await run("formulas", out, list);
    fs.rmSync(list);
    if (code !== 0) throw new Error(`checks formulas: ${err}`);
    return Refused(answer).refused;
  },
  /** Changes workbooks. The new ones are called 0, 1 and so on in `folder`. */
  edit: async (folder: string, jobs: ReadonlyArray<Job>) => {
    const list = path.join(folder, "jobs.json");
    await Bun.write(list, JSON.stringify({ jobs }));
    const { code, out, err } = await run("edit", folder, list);
    const lines = out.split("\n").filter(Boolean);
    if (code !== 0 || lines.length !== jobs.length)
      throw new Error(
        `checks edit ended with ${String(code)} at ${jobs[lines.length]?.file ?? "the end"}: ${err}`,
      );
    return lines.map((line) => Edited(line));
  },
  parts: asker("parts", Listed),
  zip: asker("zip", Listed),
  change: asker("change", Listed),
  book: asker("book", Listed),
  edited: asker("edited", Listed),
  deckEdited: asker("deck-edited", Listed),
  /** Gives every column of every table another name, which is the file that stays, and then the old one again. */
  rename: asker(
    "rename",
    Schema.Struct({ ...head, columns: Schema.Finite, same: Schema.Boolean }),
  ),
  /** What each file takes when it is read or changed within the limits that a caller gets without naming any. */
  cost: asker("cost", Cost),
  /** The same within the limits of a Worker. */
  costInWorker: asker("cost-worker", Cost),
  deck: asker("deck", DeckCost),
  /** What 10 and then 50 copies of the first slide take, each with its own words, and the file with them. */
  copies: (files: ReadonlyArray<string>) => ask.deck(files, "copies"),
  same: asker("same", Schema.Struct({ ...head, same: Schema.Boolean })),
  relations: asker(
    "relations",
    Schema.Struct({
      ...head,
      main: Schema.String,
      relations: Schema.Array(
        Schema.Struct({
          source: Schema.String,
          id: Schema.String,
          written: Schema.String,
          part: Schema.String,
          refused: Schema.String,
        }),
      ),
    }),
  ),
  xml: asker(
    "xml",
    Schema.Struct({
      ...head,
      parts: Schema.Array(
        Schema.Struct({
          name: Schema.String,
          elements: Schema.Finite,
          attributes: Schema.Finite,
          text: Schema.Finite,
          sheet: Schema.Finite,
          refused: Schema.String,
        }),
      ),
    }),
  ),
};

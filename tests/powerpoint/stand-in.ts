/**
 * Takes the place of Windows, PowerPoint and Excel for the tests of `open.ts`. It answers the same requests as `open.ps1`, and every mishap that a
 * test plans happens at a certain request for a certain deck. `open.ts` starts it twice, and both share the folder of the plan.
 */
import { createHash } from "node:crypto";
import * as fs from "node:fs";
import * as path from "node:path";
import { createInterface } from "node:readline";
import { crc32, deflateSync } from "node:zlib";
import { Schema } from "effect";
import { DECKS } from "./decks.ts";
import { ROWS } from "./made.ts";
import type { Look, Requests } from "./office.ts";

/** Where this program lies, for the tests. */
export const STAND_IN = import.meta.path;

export type Mishap =
  /** A window comes up, and somebody closes it after some milliseconds when `for` says so. */
  | {
      readonly do: "window";
      readonly program: "POWERPNT" | "EXCEL";
      readonly kind: "dialog" | "bare";
      /** "NAME" becomes the file of the request. */
      readonly words: string;
      readonly for?: number;
      /** It is in so many lists of windows that somebody asks for, and then it is gone. */
      readonly looks?: number;
      /** Only the answer to this request has it, and it is gone for everybody who looks later. Its words can still be read. */
      readonly onlyInAnswer?: true;
      /** Another PowerPoint shows it. */
      readonly elsewhere?: true;
    }
  | { readonly do: "hang" }
  /** The answer comes some milliseconds later. */
  | { readonly do: "slow"; readonly for: number }
  /** The answer comes once somebody has read the words of a window. */
  | { readonly do: "late" }
  | { readonly do: "fail"; readonly said: string; readonly code: string }
  /** PowerPoint ends, and another one gets its number. */
  | { readonly do: "replace" }
  /** It gives this in place of its answer. */
  | { readonly do: "answer"; readonly value: unknown }
  /** Windows hides when PowerPoint was started. */
  | { readonly do: "hide" }
  /** From here on, nobody can list the windows. */
  | { readonly do: "blind" }
  /** Another file comes into the folder, or one goes. */
  | { readonly do: "write"; readonly file: string }
  | { readonly do: "remove"; readonly file: string }
  /** These words of the answer become others. */
  | { readonly do: "change"; readonly from: string; readonly to: string }
  /** The macros may run from here on. */
  | { readonly do: "macros" };

export interface Plan {
  readonly running?: ReadonlyArray<"POWERPNT" | "EXCEL">;
  /** What PowerPoint says about a damaged deck. "NAME" becomes its name. Nothing means that it opens it. */
  readonly offer?: string | null;
  readonly mishaps?: ReadonlyArray<
    Mishap & {
      readonly at: keyof Requests;
      /** The first letters of the file. */
      readonly deck?: string;
      /** Before the request does anything, or else after it. */
      readonly before?: true;
      /** Only at this request of its kind for the deck, from 1. */
      readonly nth?: number;
    }
  >;
}

interface State {
  processes: Array<{ name: string; id: number; start: string | null }>;
  windows: Array<
    Look["windows"][number] & {
      readonly words: string;
      until: number;
      looks?: number;
      onlyInAnswer?: true;
    }
  >;
  hasMacros: boolean;
  isBlind: boolean;
}

/** A picture with points of one colour. */
function picture(width: number, height: number): Buffer {
  const head = Buffer.alloc(13);
  head.writeUInt32BE(width);
  head.writeUInt32BE(height, 4);
  head.set([8, 2], 8);
  const chunk = (kind: string, data: Buffer) => {
    const body = Buffer.concat([Buffer.from(kind, "latin1"), data]);
    const [size, sum] = [Buffer.alloc(4), Buffer.alloc(4)];
    size.writeUInt32BE(data.length);
    sum.writeUInt32BE(crc32(body));
    return Buffer.concat([size, body, sum]);
  };
  return Buffer.concat([
    Buffer.from("\x89PNG\r\n\x1a\n", "latin1"),
    chunk("IHDR", head),
    chunk("IDAT", deflateSync(Buffer.alloc((width * 3 + 1) * height))),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

type Answer = { readonly value: unknown } | { said: string; code: string };
type Ask = { readonly id: number } & {
  [K in keyof Requests]: { readonly do: K } & Requests[K];
}[keyof Requests];

const cellOf = (value: string | number | undefined) =>
  value === undefined || value === ""
    ? ["none", ""]
    : [typeof value === "number" ? "number" : "text", String(value)];

/** Only the tests and `office.ts` write what this program reads. */
const parsed = <A>(text: string): A =>
  Schema.decodeSync(
    Schema.fromJsonString(Schema.declare((_x): _x is A => true)),
    { onExcessProperty: "error" },
  )(text);

function serve(folder: string) {
  const plan: Plan = parsed(
    fs.readFileSync(path.join(folder, "plan.json"), "utf8"),
  );
  const stateFile = path.join(folder, "state.json");
  /** Is there once somebody has read the words of a window. The other helper waits for it with a late answer. */
  const wordsRead = path.join(folder, "words-read");
  const load = (): State => {
    if (fs.existsSync(stateFile))
      return parsed(fs.readFileSync(stateFile, "utf8"));
    return {
      processes: (plan.running ?? []).map((name, i) => ({
        name,
        id: 50 + i,
        start: "1",
      })),
      windows: [],
      hasMacros: false,
      isBlind: false,
    };
  };
  const save = (state: State) => {
    const next = `${stateFile}.${String(process.pid)}`;
    fs.writeFileSync(next, JSON.stringify(state));
    fs.renameSync(next, stateFile);
  };
  const counts = new Map<string, number>();

  const program = (state: State, name: string, id: number) => {
    if (!state.processes.some((x) => x.id === id))
      state.processes.push({ name, id, start: `start of ${String(id)}` });
    return id;
  };
  const add = (
    state: State,
    process: number,
    kind: "dialog" | "bare" | "other",
    title: string,
    words = "",
    until = Number.MAX_SAFE_INTEGER,
  ) =>
    state.windows.push({
      handle: String(
        1 + Math.max(1000, ...state.windows.map((x) => Number(x.handle))),
      ),
      process,
      kind,
      title,
      class: kind === "dialog" ? "NUIDialog" : "PPTFrameClass",
      words,
      until,
    });
  const lookOf = (state: State): Look => ({
    processes: state.processes,
    windows: state.windows
      .filter(({ until }) => until > Date.now())
      .map(
        ({
          words: _words,
          until: _until,
          looks: _looks,
          onlyInAnswer: _onlyInAnswer,
          ...window
        }) => window,
      ),
  });

  function happen(state: State, mishap: Mishap, ask: Ask): Answer | undefined {
    const deck = "path" in ask ? ask.path : "";
    const near = deck === "" ? folder : path.dirname(deck);
    switch (mishap.do) {
      case "window": {
        const id =
          mishap.elsewhere === true ? 9 : mishap.program === "EXCEL" ? 8 : 7;
        add(
          state,
          program(state, mishap.program, id),
          mishap.kind,
          mishap.kind === "bare" ? "PowerPoint" : "Microsoft Office",
          mishap.words.replace("NAME", path.basename(deck)),
          mishap.for === undefined ? undefined : Date.now() + mishap.for,
        );
        const added = state.windows.at(-1);
        if (added !== undefined && mishap.looks !== undefined)
          added.looks = mishap.looks;
        if (added !== undefined && mishap.onlyInAnswer === true)
          added.onlyInAnswer = true;
        return undefined;
      }
      case "fail":
        return { said: mishap.said, code: mishap.code };
      case "answer":
        return { value: mishap.value };
      case "replace":
        for (const x of state.processes) if (x.id === 7) x.start = "later";
        return undefined;
      case "hide":
        for (const x of state.processes) if (x.id === 7) x.start = null;
        return undefined;
      case "blind":
        state.isBlind = true;
        return undefined;
      case "write":
        fs.writeFileSync(path.join(near, mishap.file), "mine");
        return undefined;
      case "remove":
        fs.renameSync(
          path.join(near, mishap.file),
          path.join(folder, mishap.file),
        );
        return undefined;
      case "macros":
        state.hasMacros = true;
        return undefined;
      case "hang":
      case "slow":
      case "late":
      case "change":
        return undefined;
    }
  }

  function answer(state: State, ask: Ask): unknown {
    switch (ask.do) {
      case "hello":
        return { temp: path.join(folder, "temp") };
      case "look":
        if (state.isBlind) throw new Error("Access is denied");
        {
          const look = lookOf(state);
          for (const x of state.windows) if (x.looks !== undefined) x.looks--;
          state.windows = state.windows.filter(({ looks }) => looks !== 0);
          return look;
        }
      case "names":
        return { words: [], why: null };
      case "words":
        fs.writeFileSync(wordsRead, "");
        return {
          words: [
            state.windows.find(({ handle }) => handle === ask.handle)?.words ??
              "",
          ],
          why: null,
        };
      case "click": {
        const no = (why: string, said: string | null, look: Look | null) => ({
          clicked: false,
          why,
          said,
          look,
        });
        if (!fs.existsSync(ask.path))
          return no("file", "Its copy isn't in the folder any more", null);
        if (
          createHash("sha256")
            .update(fs.readFileSync(ask.path))
            .digest("hex") !== ask.sum
        )
          return no("file", "Somebody changed its copy", null);
        if (ask.macros && state.hasMacros)
          return no("macros", "VBAWarnings 1", null);
        const look = lookOf(state);
        if (ask.first && look.processes.length > 0)
          return no("running", null, look);
        if (look.windows.some(({ kind }) => kind !== "other"))
          return no("windows", null, look);
        const name = path.parse(ask.path).name;
        const id = program(state, "POWERPNT", 7);
        fs.appendFileSync(path.join(folder, "clicks"), `${name}\n`);
        if (name.startsWith("Damaged") && plan.offer !== null)
          add(
            state,
            id,
            "bare",
            "PowerPoint",
            (
              plan.offer ??
              "PowerPoint found a problem with content in NAME.pptx. PowerPoint can attempt to re pair the presentation."
            ).replace("NAME", name.replace(" ", "\n")),
          );
        else add(state, id, "other", `${name} - PowerPoint`);
        return { clicked: true, why: null, said: null, look: null };
      }
      case "state": {
        const name = path.basename(ask.path);
        const count =
          DECKS.find(({ file }) => file === name)?.charts?.count ?? 0;
        return {
          open: true,
          slides: 2,
          width: 720,
          height: 405,
          charts: Array.from({ length: count }, (_, i) => [2, i + 1]),
          readonly: false,
          look: lookOf(state),
          process: state.processes.find(({ id }) => id === 7) ?? null,
        };
      }
      case "picture":
        try {
          fs.writeFileSync(ask.to, picture(ask.width, ask.height), {
            flag: "wx",
          });
        } catch {
          throw new Error("A file with its name was there already");
        }
        return {};
      case "cells": {
        const id = program(state, "EXCEL", 8);
        add(state, id, "other", `Chart in ${path.basename(ask.path)} - Excel`);
        if (ask.sheet !== "S1") throw new Error(`No sheet ${ask.sheet}`);
        const columns = ["A", "B", "C"];
        return {
          areas: ask.areas.map((area) => {
            const [from = "", to = from] = area.split(":");
            const column = columns.indexOf(from.slice(0, 1));
            return ROWS.slice(
              Number(from.slice(1)) - 1,
              Number(to.slice(1)),
            ).map((row) => cellOf(row[column]));
          }),
        };
      }
      case "series":
        return {
          series: [1, 2].map((column) => ({
            name: cellOf(ROWS[0]?.[column]),
            categories: ROWS.slice(1).map((row) => cellOf(row[0])),
            values: ROWS.slice(1).map((row) => cellOf(row[column])),
          })),
        };
    }
  }

  createInterface({ input: process.stdin }).on("line", (line) => {
    const ask: Ask = parsed(line);
    const deck = "path" in ask ? path.basename(ask.path) : "";
    const state = load();
    const isCounted = state.windows.some(({ looks }) => looks !== undefined);
    const planned = (plan.mishaps ?? []).filter((x, i) => {
      if (x.at !== ask.do || !deck.startsWith(x.deck ?? "")) return false;
      const count = (counts.get(String(i)) ?? 0) + 1;
      counts.set(String(i), count);
      return x.nth === undefined || x.nth === count;
    });
    let given: Answer | undefined;
    for (const x of planned)
      if (x.before === true) given ??= happen(state, x, ask);
    try {
      given ??= { value: answer(state, ask) };
    } catch (cause) {
      given = {
        said: cause instanceof Error ? cause.message : String(cause),
        code: "0x80131500",
      };
    }
    for (const x of state.windows) if (x.onlyInAnswer === true) x.until = 0;
    // This goes before the state is saved, because nobody can see a new window earlier.
    const isLate = planned.some((x) => x.do === "late");
    if (isLate) fs.rmSync(wordsRead, { force: true });
    for (const x of planned)
      if (x.before !== true) given = happen(state, x, ask) ?? given;
    if (
      planned.length > 0 ||
      (isCounted && ask.do === "look") ||
      !["hello", "look", "words", "names"].includes(ask.do)
    )
      save(state);
    let text = JSON.stringify(
      "value" in given
        ? { id: ask.id, ok: true, value: given.value }
        : { id: ask.id, ok: false, ...given },
    );
    for (const x of planned)
      if (x.do === "change") {
        if (!text.includes(x.from)) throw new Error(`No ${x.from} in ${text}`);
        text = text.replace(x.from, () => x.to);
      }
    if (planned.some((x) => x.do === "hang")) return;
    if (isLate) {
      const timer = setInterval(() => {
        if (!fs.existsSync(wordsRead)) return;
        clearInterval(timer);
        console.log(text);
      }, 2);
      timer.unref();
      return;
    }
    const wait = planned.find((x) => x.do === "slow")?.for;
    if (wait === undefined) console.log(text);
    else
      setTimeout(() => {
        console.log(text);
      }, wait);
  });
}

if (import.meta.main) serve(process.env["POWERPOINT_STAND_IN_PLAN"] ?? "");

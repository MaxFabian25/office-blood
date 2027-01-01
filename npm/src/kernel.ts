/** The way into the WebAssembly module. Each call gets an instance of its own, so nothing of one file is there for the next. */
import { Effect } from "effect";
import { KernelFailure } from "./errors.ts";

const ALIGNMENT = 16;
/** How much is copied in or out at a time. The memory of a module never shrinks, so a second copy of a file would stay. */
const PIECE = 1_048_576;
/** The kinds of trap, in Blood's order. */
const TRAPS = [
  "integer overflow",
  "division by zero",
  "shift out of bounds",
  "index out of bounds",
];

export interface Reply {
  readonly text: string;
  readonly bytes: Uint8Array<ArrayBuffer>;
}

/** Everything that a call uses. */
const NEEDED = [
  "memory",
  "blood_alloc",
  "__wasm_call_ctors",
  "__blood_last_trap_ptr",
  "office_start",
  "office_file",
  "office_give",
  "office_call",
  "office_length",
  "office_take",
];

/** The error for something of the host or the module that didn't work. */
export const stopped = (what: string) => (cause: unknown) =>
  new KernelFailure({
    message: `${what}: ${cause instanceof Error ? cause.message : String(cause)}`,
    cause,
  });

/** Compiles the module, unless the host did, and refuses one that wants something from it. */
export const load = Effect.fnUntraced(function* (
  source: WebAssembly.Module | BufferSource,
) {
  const failed = stopped("The module can't be loaded");
  const module =
    source instanceof WebAssembly.Module
      ? source
      : yield* Effect.tryPromise({
          try: () => WebAssembly.compile(source),
          catch: failed,
        });
  return yield* Effect.try({
    try: () => {
      if (WebAssembly.Module.imports(module).length > 0)
        throw new Error("The module must import nothing from its host.");
      const there = new Set(
        WebAssembly.Module.exports(module).map(({ name }) => name),
      );
      if (!NEEDED.every((name) => there.has(name)))
        throw new Error("This isn't the office.wasm of office-blood.");
      return module;
    },
    catch: failed,
  });
  // Nothing can stop a compilation of WebAssembly.
}, Effect.uninterruptible);

type Argument = number | bigint;

/** Runs one request about some files. */
export const call = Effect.fnUntraced(function* (
  module: WebAssembly.Module,
  request: string,
  files: ReadonlyArray<Uint8Array>,
) {
  const failed = stopped("The call failed");
  // A browser lets its main thread start a large module only this way.
  const { exports } = yield* Effect.tryPromise({
    try: () => WebAssembly.instantiate(module, {}),
    catch: failed,
  });
  return yield* Effect.try({
    try: (): Reply => {
      const { memory } = exports;
      if (!(memory instanceof WebAssembly.Memory))
        throw new Error("The module has no memory.");
      const run = (
        name: string,
        ...args: ReadonlyArray<Argument>
      ): Argument => {
        const found = exports[name];
        if (typeof found !== "function")
          throw new Error(`The module has no ${name}.`);
        const answer: unknown = Reflect.apply(found, undefined, args);
        return typeof answer === "bigint" ? answer : Number(answer);
      };
      // The addresses are unsigned, and WebAssembly gives them to JavaScript as signed numbers.
      const alloc = (length: number) => {
        const at =
          Number(run("blood_alloc", Math.max(length, 1), ALIGNMENT)) >>> 0;
        if (at === 0)
          throw new Error("The host has no more memory for the call.");
        return at;
      };
      try {
        // The host of a WebAssembly library runs this once before any other call.
        run("__wasm_call_ctors");
        const words = new TextEncoder().encode(request);
        const said = alloc(words.length);
        new Uint8Array(memory.buffer, said, words.length).set(words);
        const room = alloc(PIECE);
        const started = run("office_start", said, words.length);
        for (const file of files) {
          // The module says whether it takes a file of this size, and its reply says why not.
          if (run("office_file", started, BigInt(file.length)) === 0) break;
          for (let at = 0; at < file.length; at += PIECE) {
            const piece = file.subarray(at, at + PIECE);
            // A call can grow the memory, which replaces its buffer, so each view is made after it.
            new Uint8Array(memory.buffer, room, piece.length).set(piece);
            run("office_give", started, room, piece.length);
          }
        }
        const reply = run("office_call", started);
        if (BigInt(reply) === 0n)
          throw new Error("The module could keep no reply.");
        const take = (part: 0 | 1) => {
          const whole = new Uint8Array(
            Number(run("office_length", reply, part)),
          );
          for (let done = 0; done < whole.length;) {
            const count = Number(
              run("office_take", reply, part, BigInt(done), room, PIECE),
            );
            if (count === 0) throw new Error("The module lost its reply.");
            whole.set(new Uint8Array(memory.buffer, room, count), done);
            done += count;
          }
          return whole;
        };
        return {
          text: new TextDecoder("utf-8", { fatal: true }).decode(take(0)),
          bytes: take(1),
        };
      } catch (cause) {
        if (!(cause instanceof WebAssembly.RuntimeError)) throw cause;
        // WebAssembly says only that the module stopped. Blood leaves the kind of its last trap in the memory.
        const kind = new DataView(memory.buffer).getUint32(
          Number(run("__blood_last_trap_ptr")) >>> 0,
          true,
        );
        throw new Error(
          `The module stopped: ${TRAPS[kind - 1] ?? (kind === 0 ? cause.message : `trap ${String(kind)}`)}.`,
          { cause },
        );
      }
    },
    catch: failed,
  });
  // Nothing can stop a call into WebAssembly.
}, Effect.uninterruptible);

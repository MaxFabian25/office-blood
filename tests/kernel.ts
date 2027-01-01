/** Calls `dist/checks.wasm` from a host of WebAssembly. A Worker of Cloudflare runs this file too, so it uses no other. */

const ALIGNMENT = 16;

/** Runs one function of the module on some bytes. An empty answer is a refusal. */
export function callKernel(
  module: WebAssembly.Module,
  name:
    | "check_new"
    | "check_changed"
    | "check_edited"
    | "check_written"
    | "check_report"
    | "check_deck_new"
    | "check_deck_edited"
    | "check_read_in_worker"
    | "check_edit_in_worker"
    | "check_deck_in_worker",
  input: Uint8Array,
  /** The bytes that the answer may need. The module says when it needs more. */
  answer = input.length + 65536,
  /** Gets the size of the module's memory at the end. It never shrinks, so this is the most that the call took. */
  grown?: (bytes: number) => void,
): Uint8Array<ArrayBuffer> {
  if (WebAssembly.Module.imports(module).length > 0)
    throw new Error("The module must import nothing from its host.");
  const { exports } = new WebAssembly.Instance(module, {});
  const { memory } = exports;
  if (!(memory instanceof WebAssembly.Memory))
    throw new Error("The module has no memory.");
  const call = (fn: string, ...args: ReadonlyArray<number>) => {
    const found = exports[fn];
    if (typeof found !== "function")
      throw new Error(`The module has no ${fn}.`);
    return Number(Reflect.apply(found, undefined, args));
  };
  // The addresses are unsigned, and WebAssembly gives them to JavaScript as signed numbers.
  const alloc = (length: number) => {
    const at = call("blood_alloc", Math.max(length, 1), ALIGNMENT) >>> 0;
    if (at === 0) throw new Error("The module is out of memory.");
    return at;
  };
  // The host of a WebAssembly library runs this once before any other call.
  call("__wasm_call_ctors");
  const from = alloc(input.length);
  new Uint8Array(memory.buffer, from, input.length).set(input);
  for (let room = answer; ;) {
    const to = alloc(room);
    const length = call(name, from, input.length, to, room);
    // A call can grow the memory, which replaces its buffer, so the view is made after it.
    if (length <= room) {
      grown?.(memory.buffer.byteLength);
      return new Uint8Array(memory.buffer, to, length).slice();
    }
    call("blood_free", to, room);
    room = length;
  }
}

export async function sha256(bytes: Uint8Array<ArrayBuffer>): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  return new Uint8Array(digest).toHex();
}

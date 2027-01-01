/** How much memory a call of the npm package takes in a Worker. */
import * as fs from "node:fs";
import * as path from "node:path";
import { Effect } from "effect";
import { Office } from "office-blood";

const WASM = path.resolve(import.meta.dirname, "../../dist/office.wasm");
const MEGABYTE = 1024 * 1024;

/**
 * Makes a change with the limits of a Worker, and gives the megabytes of the module's memory, which never shrinks, with the old
 * file and the new one, which stand beside it in JavaScript. `others` are more files of the call.
 */
export async function changeInWorker<E>(
  file: Uint8Array,
  change: (
    office: Office["Service"],
  ) => Effect.Effect<{ readonly file: Uint8Array }, E>,
  others: ReadonlyArray<Uint8Array> = [],
): Promise<number> {
  const memories: Array<WebAssembly.Memory> = [];
  const { instantiate } = WebAssembly;
  Object.assign(WebAssembly, {
    instantiate: async (module: WebAssembly.Module) => {
      const instance = await instantiate(module, {});
      const { memory } = instance.exports;
      if (memory instanceof WebAssembly.Memory) memories.push(memory);
      return instance;
    },
  });
  try {
    const changed = await Effect.runPromise(
      Effect.provide(
        Office.use(change),
        Office.layer({
          module: await WebAssembly.compile(fs.readFileSync(WASM)),
          limits: { base: "worker" },
        }),
      ),
    );
    if (memories.length === 0) throw new Error("Nobody started the module.");
    // One call follows the other, and the host drops the module of each one.
    const most = Math.max(...memories.map(({ buffer }) => buffer.byteLength));
    const held = [file, changed.file, ...others];
    return held.reduce((sum, { length }) => sum + length, most) / MEGABYTE;
  } finally {
    Object.assign(WebAssembly, { instantiate });
  }
}

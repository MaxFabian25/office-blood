/** Runs the recipe in a page, on its main thread. */
import { Office } from "office-blood";
import { runRecipe } from "./recipe.ts";

const answer = async () =>
  runRecipe(
    Office.layer({
      module: await WebAssembly.compileStreaming(fetch("/office.wasm")),
    }),
  );
/** The test asks for this. */
Reflect.set(
  globalThis,
  "answer",
  answer().then(
    (out) => JSON.stringify(out),
    (cause: unknown) => `failed: ${String(cause)}`,
  ),
);

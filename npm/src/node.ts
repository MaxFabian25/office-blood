/** The service for Node and Bun, which find the module beside this file. */
import { readFile } from "node:fs/promises";
import { Effect, Layer } from "effect";
import { KernelFailure } from "./errors.ts";
import { Office } from "./office.ts";
import type { Limits } from "./office.ts";

/** The service with the `office.wasm` of this package. */
export const layer = (
  options: { readonly limits?: Limits } = {},
): Layer.Layer<Office, KernelFailure> =>
  Layer.unwrap(
    Effect.tryPromise({
      try: (signal) =>
        readFile(new URL("./office.wasm", import.meta.url), { signal }),
      catch: (cause) =>
        new KernelFailure({
          message: "The package has no office.wasm beside its code.",
          cause,
        }),
    }).pipe(Effect.map((module) => Office.layer({ ...options, module }))),
  );

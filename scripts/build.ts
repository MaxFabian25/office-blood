/** Builds what the tests run, `dist/checks` and `dist/checks.wasm`, and the npm package, `dist/npm`. */
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { Effect } from "effect";
import { main, toolchain } from "./blood.ts";
import type { ToolchainError } from "./blood.ts";
import { packNpm } from "./npm.ts";

const DIST = path.resolve(import.meta.dirname, "../dist");

/**
 * Blood orders a rebuild by what its store holds, so only an empty store gives the same bytes again. A store for each
 * build also lets two builds run at once.
 */
const build = (
  blood: (args: ReadonlyArray<string>) => Effect.Effect<void, ToolchainError>,
  name: string,
  args: ReadonlyArray<string>,
) =>
  Effect.acquireUseRelease(
    Effect.sync(() => fs.mkdtempSync(path.join(tmpdir(), "blood-build-"))),
    (work) =>
      Effect.gen(function* () {
        const built = path.join(work, name);
        yield* blood([
          "build",
          ...args,
          "--release",
          "--db",
          path.join(work, "store"),
          "-o",
          built,
        ]);
        fs.mkdirSync(DIST, { recursive: true });
        const draft = path.join(DIST, `${name}.${String(process.pid)}`);
        fs.copyFileSync(built, draft);
        fs.renameSync(draft, path.join(DIST, name));
      }),
    (work) =>
      Effect.sync(() => {
        fs.rmSync(work, { recursive: true, force: true });
      }),
  );

await main(
  toolchain.pipe(
    Effect.flatMap((blood) =>
      Effect.all(
        [
          build(blood, "checks", ["checks.main.main"]),
          build(blood, "checks.wasm", [
            "checks",
            "--cdylib",
            "--target",
            "wasm32-unknown-unknown",
          ]),
          // Everybody who opens a page with it waits for its download. `s` makes it a fifth smaller, and calls take a sixth longer.
          build(blood, "office.wasm", [
            "office_kernel",
            "--cdylib",
            "--target",
            "wasm32-unknown-unknown",
            "--opt",
            "s",
          ]).pipe(Effect.andThen(packNpm)),
        ],
        { concurrency: 3, discard: true },
      ),
    ),
  ),
);

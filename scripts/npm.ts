/**
 * Puts the npm package together in `dist/npm`, from `npm/` and `dist/office.wasm`: `bun scripts/npm.ts`. `scripts/build.ts` does it
 * too. Nothing here publishes it.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { Effect } from "effect";
import { main, run } from "./blood.ts";

const ROOT = path.resolve(import.meta.dirname, "..");
const SOURCE = path.join(ROOT, "npm");
const OUT = path.join(ROOT, "dist/npm");

export const packNpm = Effect.gen(function* () {
  fs.rmSync(OUT, { recursive: true, force: true });
  yield* run(
    [
      process.execPath,
      path.join(ROOT, "node_modules/.bin/effect-tsgo"),
      "tsc",
      "-p",
      path.join(SOURCE, "tsconfig.build.json"),
      "--outDir",
      OUT,
    ],
    {},
    ROOT,
  );
  for (const file of [
    path.join(SOURCE, "package.json"),
    path.join(SOURCE, "office.wasm.d.ts"),
    path.join(SOURCE, "README.md"),
    path.join(ROOT, "LICENSE"),
    path.join(ROOT, "dist/office.wasm"),
  ])
    fs.copyFileSync(file, path.join(OUT, path.basename(file)));
});

if (import.meta.main) await main(packNpm);

/**
 * Puts the second reader into `dist`, which reads workbooks with calamine: `bun scripts/second-reader.ts`. The tests
 * compare its answers with the ones of `xlsx-blood`.
 *
 * It is a Rust program, and Rust isn't built any more. So this copies the last one that was built, and the tests with
 * calamine are skipped on a computer that has no copy.
 */
import { createHash } from "node:crypto";
import * as fs from "node:fs";
import { homedir } from "node:os";
import * as path from "node:path";
import { Console, Effect } from "effect";
import { main, ToolchainError } from "./blood.ts";

const SOURCE = path.resolve(import.meta.dirname, "../tests/calamine");
const PROGRAM = path.resolve(import.meta.dirname, "../dist/second-reader");
const SAVED = path.join(
  homedir(),
  ".local/share/kept-programs/office-blood-2026-12-27/second-reader",
);

/** The source that the saved program was built from: `Cargo.toml`, `Cargo.lock` and `src/main.rs`, one after the other. */
const SOURCE_SHA256 =
  "fc6b9659c790b80c45beeba96d5466e70d2e2120a20f87053fdf5ea9422b04ec";
const SAVED_SHA256 =
  "cadcbe73b55ff85687b18e17f284068f3e0168a3db187fc49886f5b8581fdebd";

const sha256 = (...files: ReadonlyArray<string>) => {
  const hash = createHash("sha256");
  for (const file of files) hash.update(fs.readFileSync(file));
  return hash.digest("hex");
};

const attempt = <A>(work: () => A) =>
  Effect.try({
    try: work,
    catch: (cause) => new ToolchainError({ message: String(cause) }),
  });

export const putSecondReader = Effect.gen(function* () {
  const source = yield* attempt(() =>
    sha256(
      ...["Cargo.toml", "Cargo.lock", "src/main.rs"].map((name) =>
        path.join(SOURCE, name),
      ),
    ),
  );
  if (source !== SOURCE_SHA256)
    return yield* new ToolchainError({
      message:
        "tests/calamine changed, but Rust isn't built any more, so the tests would use a program from the old source. Undo the change, or write the second reader anew in another language.",
    });
  yield* attempt(() => fs.rmSync(PROGRAM, { force: true }));
  if (!fs.existsSync(SAVED))
    return yield* Console.warn(
      `The tests with calamine are skipped, because there is no second reader at ${SAVED}.`,
    );
  if ((yield* attempt(() => sha256(SAVED))) !== SAVED_SHA256)
    return yield* new ToolchainError({
      message: `${SAVED} isn't the program that the tests expect.`,
    });
  yield* attempt(() => {
    fs.mkdirSync(path.dirname(PROGRAM), { recursive: true });
    fs.copyFileSync(SAVED, PROGRAM);
  });
});

if (import.meta.main) await main(putSecondReader);

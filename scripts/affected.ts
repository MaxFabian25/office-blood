/**
 * Prints which names in `.effect-tests.json` the changes since the commit $BASE_SHA can affect: `BASE_SHA=origin/main bun
 * scripts/affected.ts`. A pull request runs those, and the daily run all of them. A file that no rule knows runs every test.
 * With `PART=decks` or `PART=others` it prints only the names of that part, because a pull request runs the two side by side.
 */
import { execFileSync } from "node:child_process";
import * as fs from "node:fs";
import * as path from "node:path";
import { Config, Console, Effect, Schema } from "effect";

export class CannotChoose extends Schema.TaggedError<
  CannotChoose,
  { readonly brand: unique symbol }
>()("CannotChoose", { message: Schema.String }) {}

const cannot = (cause: unknown) => new CannotChoose({ message: String(cause) });

/** The tests in Blood and the examples in the documentation. */
const BLOOD = "blood";
/** The slow tests with their largest files. They take half an hour, so the daily run does them, and a pull request for a new compiler. */
const FULL = "full sizes";

/** These run only what `packages/xlsx` and `packages/opc` do. Neither uses `packages/pptx`. */
const WITHOUT_DECKS: ReadonlySet<string> = new Set(
  [
    "arguments",
    "cells",
    "growth",
    "places",
    "products",
    "random",
    "renamed",
    "writing",
    "written",
  ].map((name) => `tests/${name}.test.ts`),
);
/**
 * These run the npm package, or compare its version. The program of the other tests holds its kernel too, and only these ask for it.
 */
const NPM = ["elsewhere", "memory", "npm-office", "npm-package"].map(
  (name) => `tests/${name}.test.ts`,
);
/** The test files, each with the files of this repository that it imports, also through others. */
const readTests = Effect.try({
  try: (): ReadonlyMap<string, ReadonlySet<string>> => {
    const transpiler = new Bun.Transpiler({ loader: "ts" });
    const importsOf = (test: string) => {
      const found = new Set([test]);
      for (const file of found)
        for (const { path: to } of transpiler.scanImports(
          fs.readFileSync(file, "utf8"),
        ))
          if (to.startsWith("."))
            found.add(path.join(path.dirname(file), to).replaceAll("\\", "/"));
      return found;
    };
    return new Map(
      [...new Bun.Glob("tests/**/*.test.ts").scanSync(".")]
        .toSorted()
        .map((test) => [test, importsOf(test)] as const),
    );
  },
  catch: cannot,
});

type Names = ReadonlyArray<string>;

/** About half of the work of a pull request, on a computer of its own. Everything else is the other half. */
const LARGE_DECKS: ReadonlySet<string> = new Set([
  "tests/deck-growth.test.ts",
  "tests/deck-products.test.ts",
  FULL,
]);
export const PARTS = ["all", "decks", "others"] as const;
/**
 * The names that belong to a part. Each is in one of the two, but a test file that changed is in both: `effect-config tests` takes a
 * choice without it for a mistake, and then runs everything.
 */
export const inPart = (
  part: (typeof PARTS)[number],
  names: Names,
  changed: Names,
): Names =>
  part === "all"
    ? names
    : names.filter(
        (name) =>
          LARGE_DECKS.has(name) === (part === "decks") ||
          changed.includes(name),
      );

interface All {
  /** The tests in Blood and every test file. */
  readonly everyTest: Names;
  /** Those that a change of `packages/pptx` can affect. */
  readonly decks: Names;
  readonly importing: (file: string) => Names;
}

/** The first row that fits a file names what runs. */
const ROWS: ReadonlyArray<
  readonly [RegExp, (all: All, file: string) => Names]
> = [
  // A new compiler, or another version of its packages, can make any code slower.
  [
    /^(?:scripts\/(?:blood|build)\.ts|workspace\.blood|package\.lock)$/,
    ({ everyTest }) => [FULL, ...everyTest],
  ],
  // The files in `tests/` don't read the tests in Blood.
  [/^(?:packages\/\w+|npm\/kernel)\/src\/\w+_tests\.blood$/, () => [BLOOD]],
  [/^npm\/|^scripts\/npm\.ts$/, () => [BLOOD, ...NPM]],
  // It says how long the slowest call may take.
  [
    /^packages\/pptx\/README\.md$/,
    () => [BLOOD, "tests/deck-growth.test.ts", "tests/elsewhere.test.ts"],
  ],
  [/^packages\/\w+\/README\.md$/, () => [BLOOD, "tests/elsewhere.test.ts"]],
  [/^packages\/pptx\//, ({ decks }) => [BLOOD, ...decks]],
  [/^README\.md$/, () => ["tests/elsewhere.test.ts"]],
  [/^scripts\/examples\.ts$/, () => [BLOOD]],
  // `bun run check` and the shared workflow run these.
  [/^scripts\/caps\.ts$|^\.oxlintrc\.json$/, () => []],
  // It says where the name of the npm package leads, and its build extends it.
  [/^tsconfig\.json$/, () => NPM],
  [
    /^(?:AGENTS|GOALS)\.md$|^LICENSE$|^\.gitignore$|^docs\/|^\.vscode\//,
    () => [],
  ],
  [/^tests\/excel\/answers\.json$/, () => ["tests/cells.test.ts"]],
  [
    /^tests\/decks\/golden\//,
    () => ["tests/golden.test.ts", "tests/same-bytes.test.ts"],
  ],
  // The test gives its path to Bun's bundler.
  [/^tests\/worker\.ts$/, () => ["tests/same-bytes.test.ts"]],
  // The test starts these three by their paths.
  [
    /^tests\/npm\/(?:browser|node|worker)\.ts$/,
    () => ["tests/npm-package.test.ts"],
  ],
  // Someone starts these by hand.
  [
    /^tests\/calamine\/|^tests\/powerpoint\/README\.md$|^tests\/(?:excel|decks)\/(?:sdk\/|\w+\.(?:py|ps1)$)/,
    () => [],
  ],
  // A new test or helper can need a rule here, and this test says so.
  [
    /^tests\/.*\.ts$/,
    ({ importing }, file) => ["tests/affected.test.ts", ...importing(file)],
  ],
  // The commands of `package.json` start the others.
  [
    /^scripts\/(?:affected|files)\.ts$/,
    ({ importing }, file) => importing(file),
  ],
];

/** Says what the change of some files can affect, in the order of the names. */
export const chooser = Effect.map(readTests, (tests) => {
  const names = [...tests.keys()];
  const all: All = {
    everyTest: [BLOOD, ...names],
    decks: names.filter((test) => !WITHOUT_DECKS.has(test)),
    importing: (file) =>
      names.filter((test) => tests.get(test)?.has(file) === true),
  };
  return (files: Names): Names =>
    [
      ...new Set(
        files.flatMap(
          (file) =>
            ROWS.find(([known]) => known.test(file))?.[1](all, file) ??
            all.everyTest,
        ),
      ),
    ].toSorted();
});

const main = Effect.gen(function* () {
  const base = yield* Config.String("BASE_SHA");
  const part = yield* Config.Literals(PARTS, "PART").pipe(
    Config.withDefault("all"),
  );
  const files = yield* Effect.try({
    try: () =>
      execFileSync(
        "git",
        ["diff", "--name-only", "--no-renames", "--no-ext-diff", "-z", base],
        { encoding: "utf8" },
      )
        .split("\0")
        .filter((file) => file !== ""),
    catch: cannot,
  });
  yield* Console.log(
    JSON.stringify(inPart(part, (yield* chooser)(files), files)),
  );
});

if (import.meta.main) await Effect.runPromise(main);

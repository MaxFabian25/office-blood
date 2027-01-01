/** A pull request runs only the tests that `scripts/affected.ts` names, so a name that it forgets is a fault that nobody sees that day. */
import { expect, test } from "bun:test";
import { execFileSync } from "node:child_process";
import * as fs from "node:fs";
import { Effect } from "effect";
import { chooser, inPart } from "../scripts/affected.ts";

const affected = await Effect.runPromise(chooser);

const tests = [...new Bun.Glob("tests/**/*.test.ts").scanSync(".")].toSorted();
const every = ["blood", ...tests];
/** Each change of a test or its helpers runs this file too. */
const THIS = "tests/affected.test.ts";
const slow = ["growth", "deck-growth", "deck-products"].map(
  (name) => `tests/${name}.test.ts`,
);

test("code of a package runs every test that uses it", () => {
  for (const file of [
    "packages/opc/src/xml.blood",
    "packages/xlsx/src/book.blood",
    "packages/xlsx/package.blood",
    "checks/src/deck_cost.blood",
  ])
    expect(affected([file]), file).toEqual(every);
  const left = tests.filter(
    (name) => !affected(["packages/pptx/src/deck.blood"]).includes(name),
  );
  expect(left).toContain("tests/growth.test.ts");
  // What is left out asks the program nothing about decks.
  for (const name of left)
    expect(fs.readFileSync(name, "utf8"), name).not.toMatch(
      /ask\.(?:deck|copies)|"deck|publicFiles\("deck|pptx/,
    );
});

test("the npm package runs every test that uses it", () => {
  const users = tests.filter(
    (name) =>
      name !== THIS &&
      /npm\/|dist\/office\.wasm|from "office-blood/.test(
        fs.readFileSync(name, "utf8"),
      ),
  );
  expect(users).toContain("tests/npm-package.test.ts");
  for (const file of [
    "npm/src/deck.ts",
    "npm/kernel/src/call.blood",
    "scripts/npm.ts",
  ])
    expect(affected([file]), file).toEqual(["blood", ...users]);
  expect(affected(["tsconfig.json"])).toEqual(users);
});

test("a file that no rule knows runs everything but the daily test, and a compiler that one too", () => {
  for (const file of ["package.json", "new/thing.blood", "scripts/new.ts"])
    expect(affected(["AGENTS.md", file]), file).toEqual(every);
  expect(affected(["scripts/blood.ts"])).toEqual(
    [...every, "full sizes"].toSorted(),
  );
});

test("the two parts of a pull request run each test once", () => {
  const all = affected(["scripts/blood.ts"]);
  const [decks, others] = [inPart("decks", all), inPart("others", all)];
  expect([...decks, ...others].toSorted()).toEqual([...all]);
  // A name that no test has any more would leave its part empty without a word.
  expect(decks).toEqual([
    "full sizes",
    "tests/deck-growth.test.ts",
    "tests/deck-products.test.ts",
  ]);
  expect(inPart("all", all)).toEqual(all);
});

test("a helper runs the tests that import it, also through another one", () => {
  expect(affected(["tests/growth.ts"])).toEqual([
    THIS,
    "tests/growth.test.ts",
    "tests/writing.test.ts",
  ]);
  for (const name of slow)
    expect(affected(["tests/zip.ts", "tests/size.ts"])).toContain(name);
  expect(affected(["tests/hostile.test.ts"])).toEqual([
    THIS,
    "tests/hostile.test.ts",
  ]);
});

test("every file that affects no other test is one that nobody runs here", () => {
  const files = execFileSync("git", ["ls-files", "-z"], { encoding: "utf8" })
    .split("\0")
    .filter(
      (file) => file !== "" && affected([file]).every((name) => name === THIS),
    )
    .filter(
      (file) =>
        !/^(?:scripts|tests)\/affected\./.test(file) &&
        !/^(?:[^/]*\.(?:md|json)|LICENSE|\.gitignore)$|^(?:docs|\.vscode)\/|^tests\/calamine\/|\/sdk\/|\.(?:py|ps1)$/.test(
          file,
        ),
    );
  expect(files).toEqual([
    "scripts/caps.ts",
    "tests/decks/validate.ts",
    "tests/excel/alike.ts",
    "tests/excel/edited.ts",
    "tests/excel/excel.ts",
    "tests/excel/formulas.ts",
    "tests/excel/placed.ts",
    "tests/excel/public.ts",
    "tests/excel/random.ts",
    "tests/excel/typed.ts",
    "tests/excel/written.ts",
    "tests/modules.d.ts",
  ]);
});

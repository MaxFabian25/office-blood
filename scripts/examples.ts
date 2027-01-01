/**
 * Runs the example of every public function, and those in the READMEs: `bun scripts/examples.ts`.
 *
 * It copies the packages into an empty workspace and gives each example a file of its own there. An example that starts
 * with `fn` has to compile. Every other one also has to run, and its `assert`s have to hold.
 */
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { Console, Effect } from "effect";
import { main, toolchain, ToolchainError } from "./blood.ts";

const ROOT = path.resolve(import.meta.dirname, "..");
const PACKAGES = path.join(ROOT, "packages");

interface Example {
  /** Such as `opc/parts.blood:35 pub fn Package.open`. */
  readonly of: string;
  readonly code: string;
}

/** The examples of one file, and the public functions and types that have none. */
export function examplesOf(file: string, text: string) {
  const examples: Array<Example> = [];
  const missing: Array<string> = [];
  let comment: Array<string> = [];
  for (const [i, line] of text.split("\n").entries()) {
    if (line.startsWith("///")) {
      comment.push(line.replace(/^\/\/\/ ?/, ""));
      continue;
    }
    // An attribute stands between a comment and what it is about.
    if (line.startsWith("@")) continue;
    const item = /^pub (?:fn|struct|enum|const) [\w.]+/.exec(line)?.[0];
    if (item !== undefined) {
      const of = `${file}:${String(i + 1)} ${item}`;
      const code = /```blood\n(.*?)```/s.exec(comment.join("\n"))?.[1];
      if (code !== undefined) examples.push({ of, code });
      // What a program matches on is shown where it comes from.
      else if (comment.length === 0 || item.startsWith("pub fn"))
        missing.push(of);
    }
    comment = [];
  }
  return { examples, missing };
}

/** What the manifest of a package calls it, which can differ from its folder. */
const nameOf = (folder: string) =>
  /name: "([^"]+)"/.exec(
    fs.readFileSync(path.join(PACKAGES, folder, "package.blood"), "utf8"),
  )?.[1] ?? folder;

/** Whether an example is a function for a program to use, and not something to run. */
const isFunction = ({ code }: Example) => /^(?:\/\/\/.*\n)*fn /.test(code);

/** What the documentation of one package holds. */
function inPackage(name: string) {
  const source = path.join(PACKAGES, name, "src");
  const found = fs
    .readdirSync(source)
    .filter((f) => f.endsWith(".blood") && !f.endsWith("_tests.blood"))
    .map((f) =>
      examplesOf(`${name}/${f}`, fs.readFileSync(path.join(source, f), "utf8")),
    );
  const readme = fs.readFileSync(
    path.join(PACKAGES, name, "README.md"),
    "utf8",
  );
  return {
    missing: found.flatMap((file) => file.missing),
    examples: [
      ...found.flatMap((file) => file.examples),
      ...[...readme.matchAll(/```blood\n(.*?)```/gs)].map(([, code = ""]) => ({
        of: `${name}/README.md`,
        code,
      })),
    ],
  };
}

const fileOf = (example: Example, i: number) => {
  const { of, code } = example;
  const head = `/// ${of}\nnamespace examples.e${String(i)}\n\n`;
  return isFunction(example)
    ? { name: `e${String(i)}.blood`, text: `${head}${code}` }
    : {
        name: `e${String(i)}_tests.blood`,
        text: `${head}test "${of}" {\n${code}}\n`,
      };
};

const check = Effect.acquireUseRelease(
  Effect.sync(() => fs.mkdtempSync(path.join(tmpdir(), "blood-examples-"))),
  (work) =>
    Effect.gen(function* () {
      const packages = fs.readdirSync(PACKAGES);
      const found = packages.map(inPackage);
      const missing = found.flatMap((one) => one.missing);
      if (missing.length > 0)
        return yield* new ToolchainError({
          message: `These have no example:\n${missing.join("\n")}`,
        });
      const examples = found.flatMap((one) => one.examples);
      fs.cpSync(PACKAGES, path.join(work, "packages"), {
        recursive: true,
        filter: (from) => !from.endsWith("_tests.blood"),
      });
      const folder = path.join(work, "packages/examples/src");
      fs.mkdirSync(folder, { recursive: true });
      for (const { name, text } of examples.map(fileOf))
        fs.writeFileSync(path.join(folder, name), text);
      fs.writeFileSync(
        path.join(work, "packages/examples/package.blood"),
        `Package { name: "examples", deps: [${packages.map((name) => `Dep { name: "${nameOf(name)}" }`).join(", ")}] }\n`,
      );
      fs.writeFileSync(
        path.join(work, "workspace.blood"),
        'Workspace { members: ["packages/*"] }\n',
      );
      const blood = yield* toolchain;
      // Without a place of its own, the store would stay in Blood's cache when this folder goes.
      const store = ["--db", path.join(work, "store")];
      yield* blood(["pkg", "lock"], false, work);
      for (const step of ["check", "test"])
        yield* blood([step, ...store], false, work);
      yield* Console.log(
        `All ${String(examples.length)} examples are right: ${String(examples.filter((example) => !isFunction(example)).length)} ran, and the others compile.`,
      );
    }),
  (work) =>
    Effect.sync(() => {
      fs.rmSync(work, { recursive: true, force: true });
    }),
);

if (import.meta.main) await main(check);

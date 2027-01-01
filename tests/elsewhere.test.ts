/**
 * A program outside of this repository can add the packages in the way that the README shows. Blood has rules for a package that it
 * fetches which it doesn't have for one of its own workspace, such as no hyphen in the name, so no other test notices them.
 */
import { expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { Effect } from "effect";
import { toolchain } from "../scripts/blood.ts";

const ROOT = path.resolve(import.meta.dirname, "..");
const ADDRESS = "https://github.com/MaxFabian25/office-blood.git";

const PROGRAM = `namespace demo

pub fn sheets(move file: Vec<u8>) -> u64 fails { xlsx_blood.FileRefusal } { xlsx_blood.Book.open(move file, xlsx_blood.Limits {})?.sheets().len() }
pub fn slides(move file: Vec<u8>) -> u64 fails { pptx_blood.FileRefusal } { pptx_blood.Deck.open(move file, pptx_blood.Limits {})?.slides().len() }
pub fn parts(move file: Vec<u8>) -> u64 fails { opc.Refused } { opc.Package.open(move file, opc.Limits {})?.parts().len() }
pub fn main() -> u8 { 0 }
`;

test("a program elsewhere can add the packages as the README says", async () => {
  const folder = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
  const before = process.env["BLOOD_PKG_ALLOW_LOCAL"];
  try {
    const repository = path.join(folder, "repository");
    // Blood finds the package that another one needs through the workspace.
    for (const name of [
      "checks",
      "packages",
      "package.lock",
      "workspace.blood",
    ])
      fs.cpSync(path.join(ROOT, name), path.join(repository, name), {
        recursive: true,
      });
    const git = (...args: ReadonlyArray<string>) =>
      Bun.$`git -c user.name=test -c user.email=test@localhost -c commit.gpgsign=false ${args}`
        .cwd(repository)
        .quiet()
        .text();
    await git("init", "--quiet");
    await git("add", "--all");
    await git("commit", "--quiet", "--message", "packages");

    const readme = fs.readFileSync(path.join(ROOT, "README.md"), "utf8");
    expect(readme).toContain(`](${ADDRESS.replace(/\.git$/, "")}/releases)`);
    const deps = /```text\n(deps: \[[^`]*\])\n```/.exec(readme)?.[1] ?? "";
    const tags = new Set(
      [...deps.matchAll(/tag: "(v[^"]+)"/g)].map(([, tag]) => tag ?? ""),
    );
    // The README names the version that the packages have.
    const versions = ["opc", "xlsx", "pptx"].map(
      (name) =>
        /version: "([^"]+)"/.exec(
          fs.readFileSync(
            path.join(ROOT, "packages", name, "package.blood"),
            "utf8",
          ),
        )?.[1],
    );
    // The npm package comes out with them, under the same version.
    versions.push(
      /"version": "([^"]+)"/.exec(
        fs.readFileSync(path.join(ROOT, "npm/package.json"), "utf8"),
      )?.[1],
    );
    expect(new Set(versions.map((version) => `v${version}`))).toEqual(tags);
    for (const tag of tags) await git("tag", tag);
    const names = [...deps.matchAll(/name: "(\w+)"/g)].map(([, name]) => name);
    expect(names).toEqual(["xlsx_blood", "pptx_blood", "opc"]);
    const program = path.join(folder, "program");
    fs.mkdirSync(path.join(program, "src"), { recursive: true });
    fs.writeFileSync(path.join(program, "src/demo.blood"), PROGRAM);
    fs.writeFileSync(
      path.join(program, "package.blood"),
      `Package {\nname: "demo"\n${deps.replaceAll(ADDRESS, repository)}\n}\n`,
    );
    // Without it, Blood fetches from a folder only for the program itself, and not for a package that needs another one.
    process.env["BLOOD_PKG_ALLOW_LOCAL"] = "1";
    await Effect.runPromise(
      toolchain.pipe(
        Effect.flatMap((blood) =>
          blood(["pkg", "lock"], false, program).pipe(
            Effect.andThen(
              blood(
                ["check", "--db", path.join(folder, "store")],
                false,
                program,
              ),
            ),
          ),
        ),
      ),
    );
    expect(fs.readFileSync(path.join(program, "package.lock"), "utf8")).toMatch(
      /name: "xlsx_blood"/,
    );
  } finally {
    if (before === undefined) delete process.env["BLOOD_PKG_ALLOW_LOCAL"];
    else process.env["BLOOD_PKG_ALLOW_LOCAL"] = before;
    fs.rmSync(folder, { recursive: true, force: true });
  }
}, 300_000);

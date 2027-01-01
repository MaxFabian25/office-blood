/** Whole workbooks with a few mistakes, made at random and the same way in every run. Each one ends in an answer or a refusal. */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { ask } from "./checks.ts";
import { dice } from "./dice.ts";
import { mixed } from "./model.ts";

const FILES = Number(process.env["FILES"] ?? 6000);
const SEED = Number(process.env["SEED"] ?? 1);
/** The files of one process. */
const AT_ONCE = 100;

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

test("a workbook with mistakes ends in an answer or a refusal", async () => {
  const codes = new Map<string, number>();
  const slow: Array<string> = [];
  const roll = dice(SEED);
  let next = 0;
  const work = async () => {
    while (next < FILES) {
      const from = next;
      next += AT_ONCE;
      const files = Array.from({ length: AT_ONCE }, (_, i) => {
        const { file, what } = mixed(roll);
        const at = path.join(root, `${String(from + i)}.xlsx`);
        fs.writeFileSync(at, file);
        return { at, what };
      });
      for (const kind of ["read", "edit"] as const) {
        // Fails with the name of the file when the program ends without an answer.
        const answers = await ask.costInWorker(
          files.map(({ at }) => at),
          kind,
        );
        answers.forEach(({ refused, milliseconds, megabytes }, i) => {
          const code = `${kind} ${refused.split(":")[0] ?? ""}`;
          codes.set(code, (codes.get(code) ?? 0) + 1);
          if (milliseconds > 1000 || megabytes > 60)
            slow.push(
              `${kind}: ${files[i]?.what ?? ""}: ${String(milliseconds)} ms, ${String(megabytes)} MB`,
            );
        });
      }
      for (const { at } of files) fs.rmSync(at);
    }
  };
  await Promise.all([work(), work()]);
  if (process.env["SHOW"] !== undefined)
    console.log([...codes].toSorted((a, b) => b[1] - a[1]));
  expect(slow).toEqual([]);
  // Mistakes that are all refused at once would try nothing behind the first check.
  for (const kind of ["read", "edit"]) {
    expect(codes.get(`${kind} `) ?? 0).toBeGreaterThan(FILES / 5);
    expect(
      [...codes.keys()].filter((code) => code.startsWith(kind)).length,
    ).toBeGreaterThan(5);
  }
}, 300_000);

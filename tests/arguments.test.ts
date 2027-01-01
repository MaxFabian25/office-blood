/**
 * Some functions read some of their arguments only as cells. In a file with `COUNTIFS(YEAR(A1:A9),2024)`, Excel repairs the workbook and
 * the formula is gone. So the package has to refuse each formula that Excel lost, and take each one that it kept.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { ask } from "./checks.ts";
import { asked, functions } from "./excel/arguments.ts";
import { writeWorkbook } from "./excel/workbook.ts";

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

test("a formula is refused when Excel would lose it because of an argument that isn't cells, and only then", async () => {
  const all = asked(functions());
  expect(all.length).toBeGreaterThan(10_000);
  const base = path.join(root, "base.xlsx");
  writeWorkbook(base, false);
  const refused = await ask.formulas(path.join(root, "new.xlsx"), {
    file: base,
    sheet: "Calc",
    column: "K",
    first: 20,
    fills: false,
    formulas: all.map(({ text }) => text),
  });
  const wrong = all.flatMap(({ text, isKept }, i) => {
    const why = refused[i] ?? "";
    // Each sentence names the function, its argument and what to do.
    const isRight = isKept
      ? why === ""
      : /, because [A-Z.]+ needs cells as argument \d+, such as A1:A9, and /.test(
          why,
        );
    return isRight ? [] : [`${text}: ${why}`];
  });
  expect(wrong).toEqual([]);
}, 60_000);

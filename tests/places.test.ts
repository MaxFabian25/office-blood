/**
 * Puts every function of Excel into every place of a formula where its name can stand. The package has to refuse each formula that
 * Excel lost from a file, and to write each other one as the file that Excel was asked about had it.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { ask } from "./checks.ts";
import { placed } from "./excel/places.ts";
import { partOf, writeWorkbook } from "./excel/workbook.ts";
import { readZip } from "./zip.ts";

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

const plain = (text: string) =>
  text
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&#10;", "\n")
    .replaceAll("&amp;", "&");

test("no function gets into a file at a place where Excel loses it", async () => {
  const all = placed();
  expect(all.length).toBeGreaterThan(50_000);
  const base = path.join(root, "base.xlsx");
  const file = path.join(root, "new.xlsx");
  const first = 20;
  writeWorkbook(base, false);
  const refused = await ask.formulas(file, {
    file: base,
    sheet: "Calc",
    column: "K",
    first,
    fills: false,
    formulas: all.map(({ typed }) => typed),
  });
  const sheet =
    readZip(fs.readFileSync(file))
      .find(({ name }) => name === partOf("Calc"))
      ?.bytes()
      .toString() ?? "";
  const stored = new Map(
    [...sheet.matchAll(/<c r="K(\d+)"[^>]*><f[^>]*>([^<]*)<\/f>/g)].map(
      ([, row, text = ""]) => [Number(row) - first, plain(text)],
    ),
  );
  const taken = all.flatMap((one, i) =>
    refused[i] === "" ? [{ one, i }] : [],
  );
  // A change that refuses more than before shows here, and one that takes more too.
  expect(taken.length).toBe(57_960);
  expect(
    taken.filter(({ one }) => one.isLost).map(({ one }) => one.typed),
  ).toEqual([]);
  // Excel was asked about the text that the package writes.
  expect(
    taken
      .filter(({ one, i }) => stored.get(i) !== one.stored)
      .map(({ one, i }) => `${one.typed}: ${stored.get(i) ?? "nothing"}`),
  ).toEqual([]);
}, 120_000);

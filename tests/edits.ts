/** One change that has everything in it, for each public workbook. The tests and the comparison with Excel use it. */
import * as fs from "node:fs";
import * as path from "node:path";
import { ask } from "./checks.ts";
import type { Job } from "./checks.ts";
import { plainName, readZip } from "./zip.ts";

export const NEW_SHEET = "Added by a test";

/** Columns that none of the files uses, so that each change is new. No sheet is named, which means the first one. */
const step = (kind: string, place: string, text = "", sheet = "") => ({
  kind,
  sheet,
  place,
  text,
});
const STEPS: Job["steps"] = [
  step("number", "XAA1", "2.5"),
  step("text", "XAA2", "a text, <b> & more"),
  step("moment", "XAA3"),
  step("formula", "XAA4", "SUM(XAA1:XAA2)*2"),
  step("spill", "XAC1", "SEQUENCE(2)"),
  step("number", "XAA5", "7"),
  step("all", "XAA5"),
  // A row for the first table, if there is one without a row of totals.
  step("append", "", "1|2|3"),
  step("sheet", "", "", NEW_SHEET),
  step("formula", "A1", "1+1", NEW_SHEET),
];

export interface Edit {
  readonly file: string;
  /** The new file, which is only there when nothing is refused. */
  readonly edited: string;
  readonly refused: string;
  /** Parts that the change names and didn't touch, and parts that it touched without naming them. */
  readonly wrong: ReadonlyArray<string>;
  /** Whether a table got a row. */
  readonly append: boolean;
}

/** Changes every file. The new ones are called `0.xlsx`, `1.xlsm` and so on. */
export async function editAll(
  files: ReadonlyArray<string>,
  folder: string,
): Promise<ReadonlyArray<Edit>> {
  const done = await ask.edit(
    folder,
    files.map((file) => ({
      file,
      leave: false,
      protected: true,
      steps: STEPS,
    })),
  );
  return done.map(({ file, refused, parts }, i) => {
    const edited = path.join(folder, `${String(i)}${path.extname(file)}`);
    if (refused !== "")
      return { file, edited, refused, wrong: [], append: false };
    fs.renameSync(path.join(folder, String(i)), edited);
    const after = new Map(
      readZip(fs.readFileSync(edited)).map((entry) => [entry.name, entry]),
    );
    const announced = new Set(parts.map((part) => plainName(part)));
    // Every other record has to be the same bytes.
    const wrong = readZip(fs.readFileSync(file)).filter((old) => {
      const now = after.get(old.name);
      const isSame =
        now !== undefined &&
        now.record.equals(old.record) &&
        now.entry.equals(old.entry);
      return isSame === announced.has(plainName(old.name));
    });
    return {
      file,
      edited,
      refused,
      wrong: wrong.map(({ name }) => name),
      append: parts.some((part) => /tables?\//.test(part)),
    };
  });
}

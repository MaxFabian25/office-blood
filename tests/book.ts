/** What a program reads from a workbook, in the lines that `checks book` and `second-reader` write. */
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";

export interface Answer {
  /** Why the program refused the whole file, or nothing. */
  readonly refused: string;
  readonly lines: ReadonlyArray<string>;
}

/** Runs a program that writes the answer for each file into a folder, and gives each answer to `use`. */
export async function answers(
  files: ReadonlyArray<string>,
  ask: (
    files: ReadonlyArray<string>,
    folder: string,
  ) => Promise<ReadonlyArray<{ readonly refused: string }>>,
): Promise<ReadonlyArray<Answer>> {
  const folder = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
  try {
    const refused = await ask(files, folder);
    return refused.map((answer, i) => ({
      refused: answer.refused,
      lines: fs
        .readFileSync(path.join(folder, String(i)), "utf8")
        .split("\n")
        .filter(Boolean),
    }));
  } finally {
    fs.rmSync(folder, { recursive: true, force: true });
  }
}

const ESCAPES = new Map([
  ["\\n", "\n"],
  ["\\r", "\r"],
  ["\\t", "\t"],
  ["\\\\", "\\"],
]);

/** A field without the escapes that keep a text on one line. */
export const plain = (field: string) =>
  field.replaceAll(/\\[\\nrt]/g, (escape) => ESCAPES.get(escape) ?? escape);

/** The two sources have files of the same name. */
export const nameOf = (file: string) =>
  file.includes("calamine-")
    ? `calamine/${path.basename(file)}`
    : `poi/${path.basename(file)}`;

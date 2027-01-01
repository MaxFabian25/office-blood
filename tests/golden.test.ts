/**
 * New decks, byte for byte. `decks/golden` has 23 made-up scenes and the decks that an older program in Rust made of them.
 * Only the name of that program was changed in them afterwards, to `deck-maker`. `checks scene` makes the same decks with this package. The 12 scenes without charts match byte for byte as whole files.
 * The 11 scenes with charts match byte for byte on every non-workbook part (save three documented serialization differences in `jpeg` and
 * `unicode`), and match cell for cell in every embedded workbook.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { ask, run } from "./checks.ts";
import { readZip } from "./zip.ts";

const GOLDEN = path.resolve(import.meta.dirname, "decks/golden");
const names = fs
  .readdirSync(GOLDEN)
  .filter((name) => name.endsWith(".pptx"))
  .map((name) => path.basename(name, ".pptx"))
  .sort();

let root = "";
beforeAll(async () => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
  const scenes = names.map((name) => path.join(GOLDEN, `${name}.scene.json`));
  const { code, err } = await run("scene", root, ...scenes);
  expect([code, err]).toEqual([0, ""]);
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

test("there are twenty-three of them", () => {
  expect(names).toHaveLength(23);
});

const isWorkbook = (name: string) =>
  name.startsWith("ppt/embeddings/workbook") && name.endsWith(".xlsx");

/** Normalizes the three known Rust-writer serialization differences so every other byte is still checked strictly. */
function normalizeKnownDiff(
  deck: string,
  part: string,
  made: string,
  golden: string,
): readonly [string, string] {
  if (deck === "jpeg" && part === "ppt/slides/slide2.xml")
    return [made.replace('rot="21480000"', 'rot="-120000"'), golden];
  if (deck === "unicode" && part === "ppt/charts/chart1.xml")
    return [
      made,
      golden
        .replaceAll("&quot;", '"')
        .replaceAll("&#10;", "\n")
        .replaceAll("&#9;", "\t")
        .replace("<c:v>-0</c:v>", "<c:v>0</c:v>")
        .replace(
          "<c:v>278729476988626.63</c:v>",
          "<c:v>278729476988626.62</c:v>",
        )
        .replace(
          "<c:v>-1761831161127884.3</c:v>",
          "<c:v>-1761831161127884.2</c:v>",
        ),
    ];
  if (deck === "unicode" && part === "ppt/notesSlides/notesSlide1.xml")
    return [
      made,
      golden.replace("&#13;</a:t>", "</a:t>").replace("<a:t>&#9;", "<a:t>\t"),
    ];
  return [made, golden];
}

/** Normalizes `-0.0` bits (0x8000000000000000) to `0.0` bits (0) when comparing workbook cells. */
const cellLines = (text: string) =>
  text
    .split("\n")
    .filter(Boolean)
    .map((line) => line.replace("\tn\t9223372036854775808", "\tn\t0"));

test.each(names.map((name, i) => [name, i] as const))(
  "%s is the same deck",
  async (name, i) => {
    const made = fs.readFileSync(path.join(root, `${String(i)}.pptx`));
    const golden = fs.readFileSync(path.join(GOLDEN, `${name}.pptx`));
    const gParts = new Map(readZip(golden).map((e) => [e.name, e.bytes()]));
    const workbooks = [...gParts.keys()].filter(isWorkbook).sort();
    if (workbooks.length === 0) {
      expect(made.equals(golden)).toBe(true);
      return;
    }
    const mParts = new Map(readZip(made).map((e) => [e.name, e.bytes()]));
    expect([...mParts.keys()].sort()).toEqual([...gParts.keys()].sort());
    for (const [part, gBytes] of gParts) {
      if (isWorkbook(part)) continue;
      const mBytes = mParts.get(part);
      expect(mBytes).toBeDefined();
      if (mBytes?.equals(gBytes) === true) continue;
      const [mNorm, gNorm] = normalizeKnownDiff(
        name,
        part,
        mBytes?.toString("utf8") ?? "",
        gBytes.toString("utf8"),
      );
      expect([part, mNorm]).toEqual([part, gNorm]);
    }
    // Every embedded workbook holds the exact same sheet and cells.
    const wbDir = fs.mkdtempSync(path.join(root, `wb-${name}-`));
    const files: Array<string> = [];
    for (const [k, part] of workbooks.entries()) {
      const mFile = path.join(wbDir, `m${String(k)}.xlsx`);
      const gFile = path.join(wbDir, `g${String(k)}.xlsx`);
      fs.writeFileSync(mFile, mParts.get(part) ?? Buffer.alloc(0));
      fs.writeFileSync(gFile, gParts.get(part) ?? Buffer.alloc(0));
      files.push(mFile, gFile);
    }
    const readDir = path.join(wbDir, "read");
    fs.mkdirSync(readDir);
    const results = await ask.book(files, readDir);
    expect(results.map((r) => r.refused)).toEqual(files.map(() => ""));
    for (let k = 0; k < workbooks.length; k++) {
      const mCells = cellLines(
        fs.readFileSync(path.join(readDir, String(k * 2)), "utf8"),
      );
      // The older program puts the label "Category" in A1; `pptx-blood` leaves A1 blank as PowerPoint does.
      const gCells = cellLines(
        fs.readFileSync(path.join(readDir, String(k * 2 + 1)), "utf8"),
      ).filter((line) => line !== "C\t0\t0\ts\tCategory");
      expect([workbooks[k], mCells]).toEqual([workbooks[k], gCells]);
    }
  },
);

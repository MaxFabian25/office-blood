/**
 * Makes the 27 decks that PowerPoint itself should open before a release, and a list of what each one should show:
 * `bun tests/powerpoint/decks.ts FOLDER`, where FOLDER is new or empty. `bun run build` and `bun run files` have to run first.
 *
 * The decks come from public files, so they never go into this repository.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { deflateSync } from "node:zlib";
import { publicFiles } from "../../scripts/files.ts";
import { run } from "../checks.ts";
import { judge } from "../decks/rules.ts";
import { nameOf, ROWS } from "./list.ts";
import type { Row } from "./list.ts";

/** A chequered board of 320 by 240 pixels. */
function board(): Buffer {
  const [width, height] = [320, 240];
  const pixels = Buffer.alloc((width * 3 + 1) * height);
  for (let y = 0; y < height; y++)
    for (let x = 0; x < width; x++)
      pixels.set(
        (Math.floor(x / 40) + Math.floor(y / 40)) % 2 === 1
          ? [37, 99, 235]
          : [253, 230, 138],
        y * (width * 3 + 1) + 1 + x * 3,
      );
  const head = Buffer.alloc(13);
  head.writeUInt32BE(width);
  head.writeUInt32BE(height, 4);
  head.set([8, 2], 8);
  const chunk = (kind: string, bytes: Buffer) => {
    const body = Buffer.concat([Buffer.from(kind, "latin1"), bytes]);
    const [size, sum] = [Buffer.alloc(4), Buffer.alloc(4)];
    size.writeUInt32BE(bytes.length);
    sum.writeUInt32BE(Bun.hash.crc32(body));
    return Buffer.concat([size, body, sum]);
  };
  return Buffer.concat([
    Buffer.from("\x89PNG\r\n\x1a\n", "latin1"),
    chunk("IHDR", head),
    chunk("IDAT", deflateSync(pixels)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

const folder = process.argv[2] ?? "";
if (folder === "")
  throw new Error("usage: bun tests/powerpoint/decks.ts FOLDER");
fs.mkdirSync(folder, { recursive: true });
// Nothing is overwritten.
if (fs.readdirSync(folder).length > 0)
  throw new Error(`${folder} isn't empty. Name a new folder.`);
const work = fs.mkdtempSync(path.join(folder, "work-"));
const png = path.join(work, "board.png");
fs.writeFileSync(png, board());
const decks = publicFiles("deck");
const sourceOf = ({ from, make }: Row) => {
  if (make === "scene")
    return path.resolve(
      import.meta.dirname,
      `../decks/golden/${from}.scene.json`,
    );
  const file = decks.find((deck) => path.basename(deck) === from);
  if (file === undefined) throw new Error(`No public deck is called ${from}.`);
  return file;
};

async function make(row: Row, i: number): Promise<string> {
  const from = sourceOf(row);
  const name = nameOf(row, i);
  const to = path.join(folder, name);
  const own = path.join(work, String(i));
  fs.mkdirSync(own);
  const made = path.join(own, "0.pptx");
  const { code, out, err } = await (row.make === "scene"
    ? run("scene", own, from)
    : row.make[0] === "deck"
      ? run("deck", row.make[1], own, from)
      : run("gallery", row.make[1], from, made, png));
  if (code !== 0 || !fs.existsSync(made))
    throw new Error(`${name} wasn't made: ${err}${out}`);
  fs.linkSync(made, to);
  // These rules compare a deck with the one before its change, and a new deck has none.
  const faults =
    row.make === "scene"
      ? []
      : judge(fs.readFileSync(from), fs.readFileSync(to), []).faults.filter(
          // `checks gallery` doesn't say which old parts it changed.
          (fault) => !fault.endsWith("nobody said so"),
        );
  for (const fault of faults) {
    console.error(`${name}: ${fault}`);
    process.exitCode = 1;
  }
  return `| \`${name}\` | ${row.from} | ${row.look} |`;
}

const lines: Array<string> = [];
for (let i = 0; i < ROWS.length; i += 4)
  lines.push(
    ...(await Promise.all(
      ROWS.slice(i, i + 4).map((row, k) => make(row, i + k)),
    )),
  );
fs.rmSync(work, { recursive: true });
fs.writeFileSync(
  path.join(folder, "README.md"),
  `# Decks for PowerPoint

Each file was made by \`pptx-blood\`. PowerPoint should open each one without offering a repair.

| File | Made from | What it should show |
| --- | --- | --- |
${lines.join("\n")}
`,
  { flag: "wx" },
);
console.log(
  `${String(lines.length)} decks are in ${folder}, and README.md there says what each should show.`,
);

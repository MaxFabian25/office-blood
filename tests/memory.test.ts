/**
 * The largest workbooks that `Limits.worker` takes, read and changed on a host with 128 MB: in WebAssembly, whose memory never
 * shrinks, and in a process of Linux.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { Effect } from "effect";
import { ask } from "./checks.ts";
import { dice } from "./dice.ts";
import { callKernel } from "./kernel.ts";
import { WORKBOOK } from "./model.ts";
import { changeInWorker } from "./npm/memory.ts";
import { readZip, writeZip } from "./zip.ts";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const MEGABYTE = 1024 * 1024;
const FILE = 20 * MEGABYTE;
/** JavaScript holds the old file and the new one beside the module, so the npm package takes less. */
const NPM_FILE = 16 * MEGABYTE;
const WASM = path.resolve(import.meta.dirname, "../dist/checks.wasm");

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

/** Rows of twenty numbers with up to `digits` digits each, `size` bytes of XML. */
function sheet(size: number, digits: number): string {
  const roll = dice(4);
  const rows: Array<string> = [];
  for (let [row, left] = [1, size - 10_000]; left > 0; row++) {
    const cells = Array.from(
      { length: 20 },
      (_, i) =>
        `<c r="${String.fromCharCode(65 + i)}${String(row)}"><v>${String(roll(10 ** digits))}</v></c>`,
    );
    const text = `<row r="${String(row)}">${cells.join("")}</row>`;
    left -= text.length;
    rows.push(text);
  }
  return `<worksheet xmlns="${MAIN}"><sheetData>${rows.join("")}</sheetData></worksheet>`;
}

/** Texts of 40 letters, which take `size` bytes of the limit on memory. */
const texts = (size: number) =>
  `<sst xmlns="${MAIN}">${Array.from({ length: Math.floor(size / 48) }, (_, i) => `<si><t>${String(i).padStart(40, "a")}</t></si>`).join("")}</sst>`;

/** The model with other parts, and with a picture that makes the file as large as a Worker takes. */
function largest(parts: Readonly<Record<string, string>>, size = FILE): Buffer {
  const all = WORKBOOK.map(({ name, data }) => ({
    name,
    data: parts[name] ?? data,
  }));
  // Nothing makes noise smaller, and the packer adds a few bytes to each piece of it. Leave room for the edited file to stay within 20 MB.
  const picture = Buffer.alloc(size - writeZip(all).length - 512 * 1024);
  for (let at = 0; at < picture.length; at += 65_536)
    crypto.getRandomValues(picture.subarray(at, at + 65_536));
  return writeZip([...all, { name: "xl/media/image1.png", data: picture }]);
}

const SHEET = "xl/worksheets/sheet1.xml";
const TEXTS = "xl/sharedStrings.xml";
const CASES = {
  "many texts": () => ({ [TEXTS]: texts(TEXTS_AT_MOST) }),
  "a long sheet": () => ({ [SHEET]: sheet(SHEET_AT_MOST, 12) }),
  "a long sheet and many texts": () => ({
    [SHEET]: sheet(SHEET_AT_MOST, 6),
    [TEXTS]: texts(TEXTS_AT_MOST),
  }),
};
const TEXTS_AT_MOST = 15 * MEGABYTE;
const SHEET_AT_MOST = 32 * MEGABYTE;

for (const [name, parts] of Object.entries(CASES))
  test(`a file of 20 MB with ${name} fits into 128 MB`, async () => {
    const whole = largest(parts());
    const file = path.join(root, "largest.xlsx");
    fs.writeFileSync(file, whole);
    const module = new WebAssembly.Module(fs.readFileSync(WASM));
    const found: Record<string, ReadonlyArray<number>> = {};
    for (const kind of ["read", "edit"] as const) {
      const [cost] = await ask.costInWorker([file], kind);
      let grown = 0;
      // The host's copy of the file stands in the memory of the module here, and in JavaScript in a Worker.
      const answer = callKernel(
        module,
        `check_${kind}_in_worker`,
        whole,
        65_536,
        (bytes) => {
          grown = bytes;
        },
      );
      expect([
        cost?.refused,
        new TextDecoder().decode(answer).split("\n")[0],
      ]).toEqual(["", ""]);
      found[kind] = [cost?.megabytes ?? Infinity, grown / MEGABYTE];
    }
    const smaller = largest(parts(), NPM_FILE);
    found["npm"] = [
      await changeInWorker(smaller, (office) =>
        Effect.flatMap(office.readWorkbook(smaller), ({ sheets }) =>
          office.changeWorkbook(
            smaller,
            [
              {
                type: "put",
                sheet: sheets[0]?.name ?? "",
                cell: "B2",
                value: "new",
              },
              { type: "addSheet", name: "New" },
            ],
            { evenIfProtected: true },
          ),
        ),
      ),
    ];
    if (process.env["SHOW"] !== undefined) console.log(name, found);
    for (const all of Object.values(found))
      expect(Math.max(...all)).toBeLessThan(116);
  }, 60_000);

test("a deck of 20 MB with charts fits into 128 MB", async () => {
  const base = readZip(
    fs.readFileSync(
      path.resolve(import.meta.dirname, "decks/golden/scaled-stacked.pptx"),
    ),
  ).map((e) => ({ name: e.name, data: e.bytes() }));
  const picture = Buffer.alloc(FILE - writeZip(base).length - 512 * 1024);
  for (let at = 0; at < picture.length; at += 65_536)
    crypto.getRandomValues(picture.subarray(at, at + 65_536));
  const whole = writeZip([
    ...base,
    { name: "ppt/media/big.png", data: picture },
  ]);
  const smaller = writeZip([
    ...base,
    { name: "ppt/media/big.png", data: picture.subarray(FILE - NPM_FILE) },
  ]);
  const file = path.join(root, "largest.pptx");
  fs.writeFileSync(file, whole);
  const module = new WebAssembly.Module(fs.readFileSync(WASM));
  const [cost] = await ask.costInWorker([file], "deck");
  let grown = 0;
  const answer = callKernel(
    module,
    "check_deck_in_worker",
    whole,
    65_536,
    (bytes) => {
      grown = bytes;
    },
  );
  expect([
    cost?.refused,
    new TextDecoder().decode(answer).split("\n")[0],
  ]).toEqual(["", ""]);
  const found = [
    cost?.megabytes ?? Infinity,
    grown / MEGABYTE,
    await changeInWorker(smaller, (office) =>
      office.changeDeck(smaller, [
        { type: "setNotes", slide: { number: 1 }, text: "New" },
      ]),
    ),
  ];
  if (process.env["SHOW"] !== undefined) console.log("deck", found);
  expect(Math.max(...found)).toBeLessThan(116);
}, 60_000);

test("a Worker takes slides with a large picture out of another deck within 128 MB", async () => {
  const base = readZip(
    fs.readFileSync(
      path.resolve(import.meta.dirname, "decks/golden/scaled-stacked.pptx"),
    ),
  ).map((e) => ({ name: e.name, data: e.bytes() }));
  const pictureOf = (size: number) => {
    const picture = Buffer.alloc(size - 256 * 1024);
    for (let at = 0; at < picture.length; at += 65_536)
      crypto.getRandomValues(picture.subarray(at, at + 65_536));
    return { name: "ppt/media/big.png", data: picture };
  };
  const shown = base.map(({ name, data }) =>
    name === "ppt/slides/_rels/slide1.xml.rels"
      ? {
          name,
          data: data
            .toString()
            .replace(
              "</Relationships>",
              `<Relationship Id="big" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/big.png"/></Relationships>`,
            ),
        }
      : { name, data },
  );
  const found: Array<number> = [];
  for (const share of [0.1, 0.5, 0.9]) {
    const file = writeZip([...base, pictureOf(NPM_FILE * (1 - share))]);
    const library = writeZip([...shown, pictureOf(NPM_FILE * share)]);
    let size = 0;
    const most = await changeInWorker(file, (office) =>
      office
        .changeDeck(
          file,
          [
            {
              type: "takeSlides",
              deck: "library",
              slides: [{ number: 1 }],
              look: "destination",
            },
          ],
          { decks: { library } },
        )
        .pipe(
          Effect.tap(({ file }) =>
            Effect.sync(() => {
              size = file.length;
            }),
          ),
        ),
    );
    // The picture came along.
    expect(size).toBeGreaterThan(NPM_FILE - MEGABYTE);
    found.push(most + library.length / MEGABYTE);
  }
  if (process.env["SHOW"] !== undefined) console.log("two decks", found);
  expect(Math.max(...found)).toBeLessThan(116);
}, 60_000);

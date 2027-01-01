/** The same work gives the same bytes in the native program, in Bun and in Cloudflare's Workers runtime. */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { crc32 } from "node:zlib";
import { publicFiles } from "../scripts/files.ts";
import { ask, run } from "./checks.ts";
import { callKernel, sha256 } from "./kernel.ts";
import { readZip, writeZip } from "./zip.ts";

const ROOT = path.resolve(import.meta.dirname, "..");
const WASM = path.join(ROOT, "dist/checks.wasm");
const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";

/** Another number means that a file of this package changed. That can be right, but never by accident. */
const NEW = "8febc1837f883491a6d79b7d2e99b92ff4ac1301392c5756f030cd696e755625";
const CHANGED =
  "e5ba41efadf7e6cda710c264caf7e074cad76b02668e05bbe0e9ebf348a22aa5";

const EDITED =
  "51259e77fcc0ecf79ff9d4e4e9d2e908e664147caf496df9be946534d74c7424";
const DECK_NEW =
  "c1b39e2f36e28d8986197c601f0a420cbfc5e03830b6cc6f16a399c52c505b15";

const WRITTEN =
  "cd8e2fddaf1580e2bef806e08623e15958b9ce405b20cd8c495b378be84ad569";

const relations = (...targets: ReadonlyArray<readonly [string, string]>) =>
  `<Relationships xmlns="${PACKAGE}/relationships">${targets.map(([kind, to], i) => `<Relationship Id="rId${String(i + 1)}" Type="${OFFICE}/${kind}" Target="${to}"/>`).join("")}</Relationships>`;
/** A part that is packed by hand, as one stored block, because Bun packs differently on other computers. */
const still = (name: string, text: string) => {
  const data = Buffer.from(text);
  const head = Buffer.from([1, 0, 0, 0, 0]);
  head.writeUInt16LE(data.length, 1);
  head.writeUInt16LE(0xffff - data.length, 3);
  const raw = Buffer.concat([head, data]);
  return { name, data, packed: { raw, crc: crc32(data) } };
};
const book = writeZip([
  {
    name: "[Content_Types].xml",
    data: `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/docProps/app.xml" ContentType="application/xml"/></Types>`,
  },
  {
    name: "_rels/.rels",
    data: relations(
      ["officeDocument", "xl/workbook.xml"],
      ["extended-properties", "docProps/app.xml"],
    ),
  },
  {
    name: "xl/workbook.xml",
    data: `<workbook>${"<a/>".repeat(5000)}</workbook>`,
  },
  { name: "docProps/app.xml", data: "<Properties/>" },
  still("xl/kept.bin", "kept"),
]);

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const FORMAT = "application/vnd.openxmlformats-officedocument.spreadsheetml";
/** A workbook with texts, styles and a table, whose first sheet is changed. */
const workbook = writeZip([
  still(
    "[Content_Types].xml",
    `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="${FORMAT}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${FORMAT}.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="${FORMAT}.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="${FORMAT}.styles+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="${FORMAT}.table+xml"/></Types>`,
  ),
  still("_rels/.rels", relations(["officeDocument", "xl/workbook.xml"])),
  still(
    "xl/workbook.xml",
    `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets><sheet name="Orders" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  ),
  still(
    "xl/_rels/workbook.xml.rels",
    relations(
      ["worksheet", "worksheets/sheet1.xml"],
      ["sharedStrings", "sharedStrings.xml"],
      ["styles", "styles.xml"],
    ),
  ),
  still(
    "xl/sharedStrings.xml",
    `<sst xmlns="${MAIN}"><si><t>Item</t></si><si><t>Pieces</t></si><si><t>blåbær</t></si></sst>`,
  ),
  still(
    "xl/styles.xml",
    `<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf xfId="0"/></cellXfs></styleSheet>`,
  ),
  still(
    "xl/worksheets/sheet1.xml",
    `<worksheet xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheetData><row r="1"><c r="A1"><v>5</v></c></row><row r="3"><c r="A3" t="s"><v>0</v></c><c r="B3" t="s"><v>1</v></c></row><row r="4"><c r="A4" t="s"><v>2</v></c><c r="B4"><v>12</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`,
  ),
  still(
    "xl/worksheets/_rels/sheet1.xml.rels",
    relations(["table", "../tables/table1.xml"]),
  ),
  still(
    "xl/tables/table1.xml",
    `<table xmlns="${MAIN}" id="1" name="Orders" displayName="Orders" ref="A3:B4" totalsRowShown="0"><autoFilter ref="A3:B4"/><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Pieces"/></tableColumns></table>`,
  ),
]);

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

const module = new WebAssembly.Module(fs.readFileSync(WASM));
const hashOf = (file: string) =>
  sha256(new Uint8Array(fs.readFileSync(path.join(root, file))));

test("the native program", async () => {
  fs.writeFileSync(path.join(root, "book.xlsx"), book);
  expect((await run("new", path.join(root, "new"))).code).toBe(0);
  await ask.change([path.join(root, "book.xlsx")], root);
  expect([await hashOf("new"), await hashOf("0")]).toEqual([NEW, CHANGED]);
  fs.writeFileSync(path.join(root, "workbook.xlsx"), workbook);
  const [edit] = await ask.edited([path.join(root, "workbook.xlsx")], root);
  expect(edit?.refused).toBe("");
  expect(await hashOf("0")).toEqual(EDITED);
  expect((await run("written", path.join(root, "written"))).code).toBe(0);
  expect(await hashOf("written")).toEqual(WRITTEN);
  expect((await run("deck-new", path.join(root, "deck-new.pptx"))).code).toBe(
    0,
  );
  expect(await hashOf("deck-new.pptx")).toEqual(DECK_NEW);
});

test("the module in Bun", async () => {
  const fresh = callKernel(module, "check_new", new Uint8Array());
  const changed = callKernel(module, "check_changed", book);
  expect([await sha256(fresh), await sha256(changed)]).toEqual([NEW, CHANGED]);
  const edited = callKernel(module, "check_edited", workbook);
  expect(await sha256(edited)).toEqual(EDITED);
  const written = callKernel(module, "check_written", new Uint8Array());
  expect(await sha256(written)).toEqual(WRITTEN);
  const deckNew = callKernel(module, "check_deck_new", new Uint8Array());
  expect(await sha256(deckNew)).toEqual(DECK_NEW);
  for (const entry of readZip(Buffer.from(deckNew))) entry.bytes();
  // Another reader unpacks it and finds every checksum right.
  const entries = readZip(Buffer.from(fresh));
  expect(entries.map(({ name }) => name)).toEqual([
    "[Content_Types].xml",
    "_rels/.rels",
    "word/_rels/document.xml.rels",
    "word/document.xml",
    "word/embeddings/object1.bin",
    "word/empty.xml",
    "word/media/blåbær 1.png",
  ]);
  for (const entry of entries) entry.bytes();
});

test("the module in Cloudflare's runtime", async () => {
  const built = await Bun.build({
    entrypoints: [path.join(import.meta.dirname, "worker.ts")],
    external: ["*.wasm", "*.bin"],
    outdir: root,
  });
  expect(built.success).toBe(true);
  fs.copyFileSync(WASM, path.join(root, "checks.wasm"));
  fs.writeFileSync(path.join(root, "input.bin"), book);
  fs.writeFileSync(path.join(root, "workbook.bin"), workbook);
  fs.writeFileSync(
    path.join(root, "config.capnp"),
    `using Workerd = import "/workerd/workerd.capnp";
const config :Workerd.Config = (
  services = [(name = "main", worker = (
    modules = [
      (name = "worker.js", esModule = embed "worker.js"),
      (name = "./checks.wasm", wasm = embed "checks.wasm"),
      (name = "./input.bin", data = embed "input.bin"),
      (name = "./workbook.bin", data = embed "workbook.bin"),
    ],
    compatibilityDate = "2026-12-01",
  ))],
);
`,
  );
  const child = Bun.spawn(
    ["bun", "x", "workerd", "test", path.join(root, "config.capnp")],
    { cwd: ROOT, stdout: "pipe", stderr: "pipe" },
  );
  const [out, err] = await Promise.all([
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
  ]);
  expect([await child.exited, err]).toEqual([0, err]);
  const hash = (name: string) =>
    new RegExp(`\\b${name} ([0-9a-f]{64})`).exec(out + err)?.[1];
  expect(["new", "changed", "edited", "written", "deck_new"].map(hash)).toEqual(
    [NEW, CHANGED, EDITED, WRITTEN, DECK_NEW],
  );
}, 60_000);

test("golden decks are the same from the native program and in Bun: check_deck_edited", async () => {
  const golden = path.resolve(import.meta.dirname, "decks/golden");
  const files = fs
    .readdirSync(golden)
    .filter((f) => f.endsWith(".pptx"))
    .sort()
    .map((f) => path.join(golden, f));
  const folder = fs.mkdtempSync(path.join(root, "check_deck_edited"));
  const answers = await ask.deckEdited(files, folder);
  for (const [i, { file, refused }] of answers.entries()) {
    expect([file, refused]).toEqual([file, ""]);
    const bytes = new Uint8Array(fs.readFileSync(file));
    const changed = callKernel(module, "check_deck_edited", bytes);
    const native = fs.readFileSync(path.join(folder, String(i)));
    expect([file, changed.length, native.equals(changed)]).toEqual([
      file,
      native.length,
      true,
    ]);
  }
}, 60_000);

for (const [name, change, atLeast] of [
  ["check_changed", ask.change, 60],
  ["check_edited", ask.edited, 60],
] as const)
  test(`public files are the same from the native program and in Bun: ${name}`, async () => {
    const files = publicFiles().filter((_, i) => i % 7 === 0);
    const folder = fs.mkdtempSync(path.join(root, name));
    const answers = await change(files, folder);
    let same = 0;
    for (const [i, { file, refused }] of answers.entries()) {
      const bytes = new Uint8Array(fs.readFileSync(file));
      const changed = callKernel(module, name, bytes);
      if (refused !== "") {
        expect([file, changed.length]).toEqual([file, 0]);
        continue;
      }
      const native = fs.readFileSync(path.join(folder, String(i)));
      expect([file, changed.length, native.equals(changed)]).toEqual([
        file,
        native.length,
        true,
      ]);
      same += 1;
    }
    expect(same).toBeGreaterThan(atLeast);
  }, 120_000);

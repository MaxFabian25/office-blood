/** Checks the package on the 471 public files. `bun run files` fetches them, and `bun run build` makes the program. */
import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { publicFiles } from "../scripts/files.ts";
import { ask } from "./checks.ts";
import { plainName, readZip } from "./zip.ts";

const FILES = publicFiles();
const nameOf = (file: string) => path.basename(file);
const LIST = "[content_types].xml";

/** Files that Blood's own ZIP package reads and this one refuses, with the reason. */
const STRICTER: Readonly<Record<string, string>> = {
  // Two parts whose names differ only in case. Office refuses it too.
  "duplicate-filename-case-insensitive.xlsx":
    "Why.DamagedZip: The file is damaged at byte 9786: it has two parts with the name xl/worksheets/Sheet1.xml.",
  "54764-2.xlsx":
    "Why.Doctype: [Content_Types].xml holds a DOCTYPE, which Office refuses too.",
};
const REFUSED = 25;

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

test("every file gives the same parts as pkg/zip, or both refuse it", async () => {
  const [ours, theirs] = await Promise.all([ask.parts(FILES), ask.zip(FILES)]);
  const key = (part: { name: string; size: number; crc: number }) =>
    `${plainName(part.name)} ${String(part.size)} ${String(part.crc)}`;
  const stricter: Record<string, string> = {};
  let refused = 0;
  let parts = 0;
  for (const [i, mine] of ours.entries()) {
    const other = theirs[i];
    if (other === undefined) throw new Error("There is no answer.");
    if (mine.refused !== "") {
      expect(mine.refused).toMatch(/^Why\.\w+: .{20,}\.$/);
      if (other.refused === "") stricter[nameOf(mine.file)] = mine.refused;
      else refused += 1;
      continue;
    }
    expect([mine.file, other.refused]).toEqual([mine.file, ""]);
    expect(mine.parts.map(key)).toEqual(
      other.parts
        .filter(({ name }) => !/[\\/]$/.test(name) && plainName(name) !== LIST)
        .map(key),
    );
    parts += mine.parts.length;
  }
  expect(stricter).toEqual(STRICTER);
  expect({ refused, parts }).toEqual({ refused: REFUSED, parts: 6180 });
}, 120_000);

const text = (bytes: Buffer) => {
  const mark = bytes.subarray(0, 2).toString("hex");
  const encoding = new Map([
    ["fffe", "utf-16le" as const],
    ["feff", "utf-16be" as const],
  ]).get(mark);
  return new TextDecoder(encoding ?? "utf-8").decode(bytes);
};
const plain = (value: string) =>
  value
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&amp;", "&");
const attribute = (tag: string, name: string) =>
  plain(
    new RegExp(`\\s${name}\\s*=\\s*(["'])(.*?)\\1`, "s").exec(tag)?.[2] ?? "",
  );

/** The relations of a file by their source, read without the package. `URL` finds what a target means. */
function relationsOf(file: string) {
  const entries = readZip(fs.readFileSync(file));
  const names = new Set(entries.map(({ name }) => plainName(name)));
  const out = new Map<string, Array<{ id: string; to: string | undefined }>>();
  for (const entry of entries) {
    const found = /^(.*\/)?_rels\/([^/]*)\.rels$/.exec(plainName(entry.name));
    if (found === null) continue;
    const source = `${found[1] ?? ""}${found[2] ?? ""}`;
    if (source !== "" && !names.has(source)) continue;
    const list: Array<{ id: string; to: string | undefined }> = [];
    for (const [tag] of text(entry.bytes()).matchAll(
      /<(\w+:)?Relationship\s[^>]*>/g,
    )) {
      const target = attribute(tag, "Target").trim();
      const isOutside = attribute(tag, "TargetMode") === "External";
      const to =
        target === "" || isOutside
          ? undefined
          : plainName(
              decodeURIComponent(
                new URL(target, `http://file/${source}`).pathname,
              ),
            );
      list.push({
        id: attribute(tag, "Id"),
        to: to !== undefined && names.has(to) ? to : undefined,
      });
    }
    out.set(source, list);
  }
  return out;
}

test("every relation leads to the right part, or to a refusal that names it", async () => {
  const answers = await ask.relations(FILES);
  const counts = { part: 0, outside: 0 };
  const nowhere: Array<string> = [];
  for (const answer of answers) {
    if (answer.refused !== "") continue;
    const expected = relationsOf(answer.file);
    const seen = new Map<string, Array<(typeof answer.relations)[number]>>();
    for (const relation of answer.relations) {
      const source = plainName(relation.source);
      seen.set(source, [...(seen.get(source) ?? []), relation]);
    }
    for (const [source, list] of expected) {
      const mine = seen.get(source) ?? [];
      const where = `${nameOf(answer.file)} ${source}`;
      expect([where, mine.map(({ id }) => id)]).toEqual([
        where,
        list.map(({ id }) => id),
      ]);
      for (const [i, { to }] of list.entries()) {
        const { part = "", refused = "", written = "" } = mine[i] ?? {};
        const isRight = to === undefined ? part === "" : plainName(part) === to;
        expect([where, part, to, isRight]).toEqual([where, part, to, true]);
        if (to !== undefined) counts.part += 1;
        else if (refused.includes("outside of the file")) {
          expect(refused).toContain(written.slice(0, 20));
          counts.outside += 1;
        } else nowhere.push(`${nameOf(answer.file)}: ${refused}`);
      }
    }
    expect(answer.relations.length).toBe(
      [...expected.values()].reduce((n, list) => n + list.length, 0),
    );
  }
  expect(nowhere).toEqual([
    '64450.xlsx: Why.BadTarget: xl/pivotCache/pivotCacheDefinition1.xml points at "", which can\'t be a part.',
    "picture.xlsx: Why.MissingPart: xl/workbook.xml points at xl/connections.xml, which isn't in the file.",
    "pivot_table_part_paths.xlsx: Why.MissingPart: pivotTable1.xml points at pivotCacheDefinition1.xml, which isn't in the file.",
    "pivot_table_part_paths.xlsx: Why.MissingPart: pivotTables/pivotTable2.xml points at pivotCache/pivotCacheDefinition2.xml, which isn't in the file.",
  ]);
  expect(counts).toEqual({ part: 4776, outside: 118 });
}, 120_000);

test("the XML of every part is walked, or refused with its place", async () => {
  const answers = await ask.xml(FILES);
  const refused: Array<string> = [];
  let parts = 0;
  let elements = 0;
  let strict = 0;
  const foreign: Array<string> = [];
  for (const answer of answers) {
    if (answer.refused !== "") continue;
    const entries = new Map(
      readZip(fs.readFileSync(answer.file)).map((entry) => [
        plainName(entry.name),
        entry,
      ]),
    );
    for (const part of answer.parts) {
      parts += 1;
      if (part.refused !== "") {
        refused.push(`${nameOf(answer.file)}: ${part.refused}`);
        continue;
      }
      const xml = text(
        entries.get(plainName(part.name))?.bytes() ?? Buffer.alloc(0),
      )
        .replaceAll(/<!--[\s\S]*?-->/g, "")
        .replaceAll(/<!\[CDATA\[[\s\S]*?\]\]>/g, "");
      const count = xml.match(/<[^!?/]/g)?.length ?? 0;
      expect([answer.file, part.name, part.elements]).toEqual([
        answer.file,
        part.name,
        count,
      ]);
      elements += count;
      if (xml.includes("http://purl.oclc.org/ooxml/spreadsheetml/main"))
        strict += 1;
      // Both forms of the standard have the same namespace here.
      if (/^xl\/(workbook|styles|sharedstrings)\.xml$/i.test(part.name))
        if (part.sheet === 0)
          foreign.push(`${nameOf(answer.file)} ${part.name}`);
    }
  }
  expect(refused.toSorted()).toEqual([
    "54764.xlsx: Why.Doctype: docProps/core.xml holds a DOCTYPE, which Office refuses too.",
    "54764.xlsx: Why.Doctype: xl/sharedStrings.xml holds a DOCTYPE, which Office refuses too.",
    "BrNotClosed.xlsx: Why.DamagedXml: xl/drawings/vmlDrawing1.vml is damaged at byte 1078: </b> closes <br>.",
    "clusterfuzz-testcase-minimized-POIXSSFFuzzer-5937385319563264.xlsx: Why.DamagedZip: The file is damaged: the checksum of xl/worksheets/sheet8.xml is wrong.",
    "invalid_relationship_errors.xlsx: Why.DamagedZip: The file is damaged: the archive gives xl/_rels/workbook.xml.rels a wrong size.",
    "pivot_cache_definition_xml_error.xlsx: Why.DamagedXml: xl/pivotCache/pivotCacheDefinition1.xml is damaged at byte 183: it ends in the middle of a tag.",
    "poc-xmlbomb-empty.xlsx: Why.Doctype: xl/sharedStrings.xml holds a DOCTYPE, which Office refuses too.",
    "poc-xmlbomb.xlsx: Why.Doctype: xl/sharedStrings.xml holds a DOCTYPE, which Office refuses too.",
    "xlsx-corrupted.xlsx: Why.DamagedXml: _rels/.rels is damaged at byte 38: there is text outside of the first element.",
  ]);
  // A beta of Office 2007 wrote this file, with a namespace that no other program has.
  expect(foreign).toEqual(
    ["workbook", "sharedStrings", "styles"].map(
      (name) => `sample-beta.xlsx xl/${name}.xml`,
    ),
  );
  expect(strict).toBe(28);
  expect({ parts, elements }).toEqual({ parts: 5852, elements: 4689482 });
}, 120_000);

describe("a change", () => {
  test("that changes nothing gives back every file byte for byte", async () => {
    const answers = await ask.same(FILES);
    const refused = answers.filter((answer) => answer.refused !== "");
    expect(refused.length).toBe(REFUSED);
    expect(
      answers.filter((answer) => answer.refused === "" && !answer.same),
    ).toEqual([]);
  }, 120_000);

  test("leaves every record that it doesn't name as it was", async () => {
    const answers = await ask.change(FILES, root);
    let kept = 0;
    let changed = 0;
    for (const [i, answer] of answers.entries()) {
      if (answer.refused !== "") continue;
      const before = readZip(fs.readFileSync(answer.file));
      const file = path.join(root, String(i));
      const after = new Map(
        readZip(fs.readFileSync(file)).map((entry) => [entry.name, entry]),
      );
      const touched: Array<string> = [];
      for (const entry of before) {
        const now = after.get(entry.name);
        if (
          now !== undefined &&
          now.record.equals(entry.record) &&
          now.entry.equals(entry.entry)
        )
          kept += 1;
        else touched.push(plainName(entry.name));
      }
      const main = plainName(
        relationsOf(answer.file)
          .get("")
          ?.find(({ to }) => to !== undefined && after.has(to))?.to ?? "",
      );
      // The three that the change names, the list of types, and the relations of the package and the main part.
      const allowed = (name: string) =>
        name === LIST ||
        name === "docprops/app.xml" ||
        name === "_rels/.rels" ||
        /^(xl\/)?(_rels\/)?[^/]*\.(xml|bin)(\.rels)?$/.test(name);
      expect([answer.file, main, touched.filter((n) => !allowed(n))]).toEqual([
        answer.file,
        main,
        [],
      ]);
      expect(touched.length).toBeLessThanOrEqual(5);
      expect(after.get("extra/new part.png")?.bytes().toString()).toBe(
        "not an image",
      );
      expect(after.has("docProps/app.xml")).toBe(false);
      for (const name of touched)
        for (const entry of after.values())
          if (plainName(entry.name) === name) entry.bytes();
      changed += 1;
    }
    expect({ changed, kept }).toEqual({ changed: 444, kept: 4678 });
    // The package reads what it wrote.
    const again = await ask.parts(
      answers.flatMap((answer, i) =>
        answer.refused === "" ? [path.join(root, String(i))] : [],
      ),
    );
    expect(again.map(({ refused }) => refused).filter(Boolean)).toEqual([
      // One part of one file was damaged before.
      "Why.DamagedZip: The file is damaged: the checksum of xl/worksheets/sheet8.xml is wrong.",
    ]);
  }, 120_000);
});

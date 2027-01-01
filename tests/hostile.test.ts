/**
 * Files that are made to do harm, and files that are only unusual. Each one ends in an answer or a refusal, within a
 * limit on time and memory. The limits on time leave room for a slow computer.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { constants, crc32, deflateRawSync } from "node:zlib";
import { run } from "./checks.ts";
import { letters } from "./model.ts";
import { writeZip } from "./zip.ts";
import type { Part } from "./zip.ts";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const SHEET = "xl/worksheets/sheet1.xml";
const MEGABYTE = 1_000_000;

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

const book = (...parts: ReadonlyArray<Part>): ReadonlyArray<Part> => [
  {
    name: "[Content_Types].xml",
    data: `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
  },
  {
    name: "_rels/.rels",
    data: `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  },
  { name: "xl/workbook.xml", data: `<workbook xmlns="${MAIN}"/>` },
  ...parts,
];

/**
 * A part of many megabytes. Only one of them is packed, and its bytes are repeated, because DEFLATE can start again after
 * a full flush.
 */
function long(
  name: string,
  head: string,
  unit: string,
  megabytes: number,
  tail: string,
): Part {
  const flush = { finishFlush: constants.Z_FULL_FLUSH, level: 9 };
  const chunk = Buffer.alloc(MEGABYTE, unit);
  const packed = deflateRawSync(chunk, flush);
  let crc = crc32(head);
  for (let i = 0; i < megabytes; i++) crc = crc32(chunk, crc);
  return {
    name,
    data: "",
    size: head.length + megabytes * MEGABYTE + tail.length,
    packed: {
      crc: crc32(tail, crc),
      raw: Buffer.concat([
        deflateRawSync(Buffer.from(head), flush),
        ...Array.from({ length: megabytes }, () => packed),
        deflateRawSync(Buffer.from(tail)),
      ]),
    },
  };
}

/** A part of `count` times `unit`, packed in pieces of about one megabyte as in `long`. */
function repeated(
  name: string,
  head: string,
  unit: string,
  count: number,
  tail: string,
): Part {
  const flush = { finishFlush: constants.Z_FULL_FLUSH, level: 9 };
  const units = Math.min(
    count,
    Math.max(1, Math.floor(MEGABYTE / unit.length)),
  );
  const chunk = Buffer.from(unit.repeat(units));
  const packed = deflateRawSync(chunk, flush);
  const times = Math.floor(count / units);
  const rest = unit.repeat(count - times * units) + tail;
  let crc = crc32(head);
  for (let i = 0; i < times; i++) crc = crc32(chunk, crc);
  return {
    name,
    data: "",
    size: head.length + times * chunk.length + rest.length,
    packed: {
      crc: crc32(rest, crc),
      raw: Buffer.concat([
        deflateRawSync(Buffer.from(head), flush),
        ...Array.from({ length: times }, () => packed),
        deflateRawSync(Buffer.from(rest)),
      ]),
    },
  };
}

const open = `<worksheet xmlns="${MAIN}"><sheetData>`;
const close = "</sheetData></worksheet>";
const sheet = (inner: string): Part => ({
  name: SHEET,
  data: `${open}${inner}${close}`,
});

const LONG_NAME = `b${"\u00ad".repeat(MEGABYTE)}`;
/** A table whose 4,000 columns all have this formula, another table, and a name that something has there. */
const manyFormulas = (
  formula: string,
  names: {
    readonly table?: string;
    readonly column?: string;
    readonly defined?: string;
  },
): ReadonlyArray<Part> => {
  const { table = "U", column = "b", defined = "n" } = names;
  const tableOf = (
    id: number,
    called: string,
    area: string,
    columns: ReadonlyArray<string>,
  ) =>
    `<table xmlns="${MAIN}" id="${String(id)}" name="${called}" displayName="${called}" ref="${area}"><tableColumns count="${String(columns.length)}">${columns.join("")}</tableColumns></table>`;
  const columns = Array.from(
    { length: 4000 },
    (_, i) =>
      `<tableColumn id="${String(i + 1)}" name="${["a", column][i] ?? `c${String(i)}`}"><calculatedColumnFormula>${formula}</calculatedColumnFormula></tableColumn>`,
  );
  return workbookWith(
    `<definedNames><definedName name="${defined}">1</definedName></definedNames>`,
    {
      name: SHEET,
      data: `<worksheet xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheetData/><tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/></tableParts></worksheet>`,
    },
    {
      name: "xl/worksheets/_rels/sheet1.xml.rels",
      data: `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${OFFICE}/table" Target="../tables/table1.xml"/><Relationship Id="rId2" Type="${OFFICE}/table" Target="../tables/table2.xml"/></Relationships>`,
    },
    {
      name: "xl/tables/table1.xml",
      data: tableOf(1, "T", `B2:${letters(4000)}3`, columns),
    },
    {
      name: "xl/tables/table2.xml",
      data: tableOf(2, table, "B90:B91", ['<tableColumn id="1" name="a"/>']),
    },
  );
};

interface Case {
  readonly name: string;
  readonly file: () => ReadonlyArray<Part>;
  /** What the package says about the sheet or the whole file, or \`read\`. */
  readonly says: string;
  readonly seconds: number;
  readonly megabytes: number;
  readonly command?:
    | "parts"
    | "relations"
    | "relations-worker"
    | "remove"
    | "remove-worker"
    | "cells"
    | "cells-worker"
    | "edited";
}

/** `count` relations of a part that nothing else points at. */
const relations = (
  source: string,
  unit: string,
  count: number,
): ReadonlyArray<Part> => {
  const at = source.lastIndexOf("/") + 1;
  return [
    { name: source, data: "<a/>" },
    { name: "docProps/app.xml", data: "<a/>" },
    repeated(
      `${source.slice(0, at)}_rels/${source.slice(at)}.rels`,
      `<Relationships xmlns="${PACKAGE}/relationships">`,
      unit,
      count,
      "</Relationships>",
    ),
  ];
};
/** A workbook with one sheet, called `S`, and these parts. */
const workbook = (...parts: ReadonlyArray<Part>) => workbookWith("", ...parts);
/** `after` stands behind the list of sheets. */
const workbookWith = (
  after: string,
  ...parts: ReadonlyArray<Part>
): ReadonlyArray<Part> => [
  ...book().filter(({ name }) => name === "_rels/.rels"),
  {
    name: "[Content_Types].xml",
    data: `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${own(
      parts,
    )
      .map(
        ({ name }) =>
          `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${kindOf(name)}+xml"/>`,
      )
      .join("")}</Types>`,
  },
  {
    name: "xl/workbook.xml",
    data: `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>${after}</workbook>`,
  },
  {
    name: "xl/_rels/workbook.xml.rels",
    data: `<Relationships xmlns="${PACKAGE}/relationships">${own(parts)
      .map(
        ({ name }, i) =>
          `<Relationship Id="rId${String(i + 1)}" Type="${OFFICE}/${kindOf(name)}" Target="/${name}"/>`,
      )
      .join("")}</Relationships>`,
  },
  ...parts,
];
/** Without those that hold relations, which nothing points at. */
const own = (parts: ReadonlyArray<Part>) =>
  parts.filter(({ name }) => !name.endsWith(".rels"));
const kindOf = (name: string) => {
  const kind = path.basename(name, ".xml").replace(/\d+$/, "");
  return kind === "sheet" ? "worksheet" : kind;
};
/** One row with as many empty cells as a sheet has columns, 65 kB. */
const ROW = `<row>${"<c/>".repeat(16_384)}</row>`;
const SHARED = `<sst xmlns="${MAIN}">`;

const MANY = "relations, the limit for one part.";
const LONG = `x/${"a".repeat(4500)}`;
const FOLDER = `x/${"a".repeat(60_000)}`;
const STEPS = `<Relationship Id="a" Type="b" Target="${"a/".repeat(2_000_000)}x"/>`;

const CASES: ReadonlyArray<Case> = [
  {
    name: "500 MB of empty cells",
    file: () => book(long(SHEET, open, "<c/>", 500, close)),
    says: "read",
    seconds: 60,
    megabytes: 30,
  },
  {
    name: "500 MB in one text",
    file: () =>
      book(long(SHEET, `${open}<row><c><is><t>`, "a", 500, "</t></is></c>")),
    says: `Why.TooLarge: ${SHEET} has a tag or a text of more than 16,777,216 bytes, the limit for one.`,
    seconds: 10,
    megabytes: 80,
  },
  {
    name: "500 MB in one comment",
    file: () => book(long(SHEET, `${open}<!--`, "a", 500, `-->${close}`)),
    says: `Why.TooLarge: ${SHEET} has a tag or a text of more than 16,777,216 bytes, the limit for one.`,
    seconds: 10,
    megabytes: 80,
  },
  {
    name: "says 1 kB, holds 500 MB",
    file: () =>
      book({ ...long(SHEET, open, "<c/>", 500, close), claims: 1000 }),
    says: `Why.DamagedZip: The file is damaged: the archive gives ${SHEET} a wrong size.`,
    seconds: 5,
    megabytes: 30,
  },
  {
    name: "says 1 MB, holds 500 MB",
    file: () =>
      book({ ...long(SHEET, open, "<c/>", 500, close), claims: MEGABYTE }),
    says: `Why.DamagedZip: The file is damaged: the archive gives ${SHEET} a wrong size.`,
    seconds: 5,
    megabytes: 30,
  },
  {
    name: "1.2 GB in one part",
    file: () => book(long(SHEET, open, "<c/>", 1200, close)),
    says: `Why.TooLarge: ${SHEET} unpacks to 1,200,000,112 bytes. The limit for one part is 1,073,741,824.`,
    seconds: 5,
    megabytes: 30,
  },
  {
    name: "2.7 GB in three parts",
    file: () => {
      const one = long(SHEET, open, "<c/>", 900, close);
      return book(one, { ...one, name: "a.xml" }, { ...one, name: "b.xml" });
    },
    says: "Why.TooLarge: The parts of this file unpack to more than 2,147,483,648 bytes, the limit for all of them.",
    seconds: 5,
    megabytes: 40,
  },
  {
    name: "a list of types of 100 MB",
    file: () => [
      long(
        "[Content_Types].xml",
        `<Types xmlns="${PACKAGE}/content-types">`,
        "<a/>",
        100,
        "</Types>",
      ),
    ],
    says: "Why.TooLarge: [Content_Types].xml unpacks to 100,000,084 bytes. The limit for reading it is 33,554,432.",
    seconds: 5,
    megabytes: 30,
  },
  {
    name: "100,000 elements inside each other",
    file: () => book(sheet("<a>".repeat(100_000) + "</a>".repeat(100_000))),
    says: `Why.TooLarge: ${SHEET} has more than 256 elements inside each other.`,
    seconds: 5,
    megabytes: 30,
  },
  {
    name: "250 elements inside each other with names of 100 kB",
    file: () => {
      const name = "a".repeat(100_000);
      return book(sheet(`<${name}>`.repeat(250) + `</${name}>`.repeat(250)));
    },
    says: `Why.TooLarge: The open elements of ${SHEET} have names of more than 1,048,576 bytes together.`,
    seconds: 10,
    megabytes: 20,
  },
  {
    name: "80 MB of empty tags under 255 prefixes",
    file: () => {
      const names = Array.from(
        { length: 255 },
        (_, i) => ` xmlns:p${String(i)}="u"`,
      );
      return book(long(SHEET, `<a${names.join("")}>`, "<a/>", 80, "</a>"));
    },
    says: "read",
    seconds: 30,
    megabytes: 30,
  },
  {
    name: "a million prefixes on one tag",
    file: () => {
      const names = Array.from(
        { length: 1_000_000 },
        (_, i) => ` xmlns:p${String(i)}="u"`,
      );
      return book(sheet(`<a${names.join("")}/>`));
    },
    says: "Why.TooLarge",
    seconds: 10,
    megabytes: 120,
  },
  {
    name: "a tag with 700,000 attributes",
    file: () => {
      const names = Array.from(
        { length: 700_000 },
        (_, i) => ` a${String(i)}="u"`,
      );
      return book(sheet(`<a${names.join("")}/>`));
    },
    says: "Why.TooLarge",
    seconds: 10,
    megabytes: 120,
  },
  {
    name: "entities that grow",
    file: () =>
      book({
        name: SHEET,
        data: `<!DOCTYPE w [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;">]>${open}&b;${close}`,
      }),
    says: `Why.Doctype: ${SHEET} holds a DOCTYPE, which Office refuses too.`,
    seconds: 5,
    megabytes: 30,
  },
  {
    name: "65,535 parts",
    file: () =>
      book(
        ...Array.from({ length: 65_532 }, (_, i) => ({
          name: `a/${String(i)}.xml`,
          data: "",
        })),
      ),
    says: "Why.TooLarge: The file has 65,535 parts. The limit is 65,534.",
    seconds: 5,
    megabytes: 60,
  },
  {
    name: "65,534 parts with long names that are nearly the same",
    file: () => {
      const start = "a%20b/".repeat(100);
      return book(
        ...Array.from({ length: 65_531 }, (_, i) => ({
          name: `${start}${String(i)}.xml`,
          data: "",
        })),
      );
    },
    says: "read",
    seconds: 20,
    megabytes: 400,
    command: "parts",
  },
  {
    name: "2,000 parts with names of 32 kB",
    file: () => {
      const start = "a".repeat(32_000);
      return book(
        ...Array.from({ length: 2000 }, (_, i) => ({
          name: `${start}${String(i)}.xml`,
          data: "",
        })),
      );
    },
    says: "read",
    seconds: 20,
    megabytes: 400,
    command: "parts",
  },
  {
    name: "300,000 relations",
    file: () => {
      const list = Array.from(
        { length: 300_000 },
        (_, i) =>
          `<Relationship Id="r${String(i)}" Type="${OFFICE}/a" Target="../xl/workbook.xml"/>`,
      );
      return book({
        name: "xl/_rels/workbook.xml.rels",
        data: `<Relationships xmlns="${PACKAGE}/relationships">${list.join("")}</Relationships>`,
      });
    },
    says: "Why.TooLarge: xl/_rels/workbook.xml.rels unpacks to",
    seconds: 5,
    megabytes: 60,
    command: "relations",
  },
  // A list of 30 MB is a file of 80 kB. Each relation used to hold the name of its part, and that took 8 GB.
  ...(["relations", "remove"] as const).map((command) => ({
    name: `2,000,000 relations of a part with a long name, ${command}`,
    file: () => book(...relations(LONG, "<Relationship/>", 2_000_000)),
    says: `has more than 250,000 ${MANY}`,
    seconds: 10,
    megabytes: command === "remove" ? 60 : 120,
    command,
  })),
  ...(["relations-worker", "remove-worker"] as const).map((command) => ({
    name: `500,000 relations within the limits of a Worker, ${command}`,
    file: () => book(...relations(LONG, "<Relationship/>", 500_000)),
    says: `has more than 100,000 ${MANY}`,
    seconds: 10,
    megabytes: 60,
    command,
  })),
  // The names of the targets have the folder of the part in them, and each relation has its own.
  ...(["relations", "remove"] as const).map((command) => ({
    name: `200,000 targets of one letter in a long folder, ${command}`,
    file: () =>
      book(
        ...relations(`${FOLDER}/b.xml`, '<Relationship Target="c"/>', 200_000),
      ),
    says: "The folders in this file have such long names that its relations can stand for more than 8,589,934,592 bytes of names.",
    seconds: 10,
    megabytes: 120,
    command,
  })),
  ...(["relations", "remove"] as const).map((command) => ({
    name: `2,000 targets of one letter in a long folder, ${command}`,
    file: () =>
      book(
        ...relations(`${FOLDER}/b.xml`, '<Relationship Target="c"/>', 2_000),
      ),
    says: "have names of more than 33,554,432 bytes together, the limit for one list.",
    seconds: 10,
    megabytes: 120,
    command,
  })),
  {
    name: "a target with 2,000,000 steps",
    file: () => book(...relations("xl/a.xml", STEPS, 1)),
    says: "xl/a.xml points at",
    seconds: 5,
    megabytes: 60,
    command: "relations-worker",
  },
  // The same for the Excel package.
  ...(["cells", "cells-worker", "edited"] as const).map((command) => ({
    name: `a sheet with 500 MB of empty cells, ${command}`,
    // A part of 500 MB is too much for a Worker already.
    file: () =>
      workbook(
        repeated(
          SHEET,
          open,
          ROW,
          command === "cells-worker" ? 200 : 7600,
          close,
        ),
      ),
    says: `TOO_LARGE: "S" has more than ${command === "cells-worker" ? "2,000,000" : "20,000,000"} cells, the limit for this read.`,
    seconds: 30,
    // A sheet that is changed is held as a whole. A Worker takes 32 MB for one.
    megabytes: command === "edited" ? 550 : 30,
    command,
  })),
  {
    name: "a sheet with 19 million empty cells, edited",
    file: () => workbook(repeated(SHEET, open, ROW, 1160, close)),
    says: "read",
    seconds: 60,
    megabytes: 100,
    command: "edited",
  },
  {
    name: "a sheet with 500 MB of empty rows",
    file: () => workbook(repeated(SHEET, open, "<row/>", 83_000_000, close)),
    says: 'BAD_VALUE: "S" has a row that Excel doesn\'t have. The last one is 1,048,576.',
    seconds: 30,
    megabytes: 30,
    command: "cells",
  },
  {
    name: "500 MB of empty shared texts",
    file: () =>
      workbook(
        sheet(""),
        repeated(
          "xl/sharedStrings.xml",
          SHARED,
          "<si/>",
          100_000_000,
          "</sst>",
        ),
      ),
    says: "TOO_LARGE: With the texts that its cells share, this workbook takes more than 268,435,456 bytes of memory, the limit for that.",
    seconds: 30,
    // Each takes 4 bytes, and as many again while the list grows. That is what it is charged.
    megabytes: 220,
    command: "cells",
  },
  {
    name: "500 MB in shared texts",
    file: () =>
      workbook(
        sheet(""),
        repeated(
          "xl/sharedStrings.xml",
          SHARED,
          `<si><t>${"a".repeat(30_000)}</t></si>`,
          16_600,
          "</sst>",
        ),
      ),
    says: "TOO_LARGE: With the texts that its cells share, this workbook takes more than 268,435,456 bytes of memory, the limit for that.",
    seconds: 30,
    megabytes: 600,
    command: "cells",
  },
  {
    name: "500 MB of styles",
    file: () =>
      workbook(
        sheet(""),
        repeated(
          "xl/styles.xml",
          `<styleSheet xmlns="${MAIN}"><cellXfs>`,
          "<xf/>",
          100_000_000,
          "</cellXfs></styleSheet>",
        ),
      ),
    says: "TOO_LARGE: xl/styles.xml unpacks to",
    seconds: 5,
    megabytes: 30,
    command: "cells",
  },
  // A word of one letter finds a name with a million soft hyphens behind that letter, and each of 4,000 formulas has one.
  ...(
    [
      ["a column", "[b]", { column: LONG_NAME }],
      ["a table", "SUM(b[a])", { table: LONG_NAME }],
      ["a name", "b", { defined: LONG_NAME }],
    ] as const
  ).map(([what, formula, names]) => ({
    name: `4,000 columns with a formula that names ${what} of 2 MB`,
    file: () => manyFormulas(formula, names),
    says: `the ${what.slice(2)} "b${"\u00ad".repeat(20)}`,
    seconds: 5,
    megabytes: 60,
    command: "edited" as const,
  })),
  {
    name: "40 MB of shared formulas",
    file: () => {
      const text = "A1+".repeat(330) + "A1";
      return workbook(
        sheet(
          Array.from(
            { length: 40_000 },
            (_, i) =>
              `<row><c><f t="shared" si="${String(i)}" ref="A${String(i + 1)}">${text}</f></c></row>`,
          ).join(""),
        ),
      );
    },
    says: 'TOO_LARGE: With the shared formulas of "S", this workbook takes more than 16,777,216 bytes of memory, the limit for that.',
    seconds: 10,
    megabytes: 120,
    command: "cells-worker",
  },
];

for (const { name, file, says, seconds, megabytes, command } of CASES)
  test(
    name,
    async () => {
      const at = path.join(root, `${name}.xlsx`);
      fs.writeFileSync(at, writeZip(file()));
      const outcome = await run(
        command ?? "xml",
        ...(command === "edited" ? [root] : []),
        at,
      );
      fs.rmSync(at);
      expect([outcome.code, outcome.err]).toEqual([0, ""]);
      const refusals = [
        ...outcome.out.matchAll(/"refused":("(?:[^"\\]|\\.)+")/g),
      ].map(([, text]) => String(JSON.parse(text ?? "")));
      if (says === "read") expect(refusals).toEqual([]);
      else expect(refusals[0]?.includes(says) ? says : refusals).toEqual(says);
      if (process.env["SHOW"] !== undefined)
        console.log(
          `${name}: ${outcome.seconds.toFixed(2)} s, ${outcome.memory.toFixed(0)} MB, ${refusals[0] ?? "read"}`,
        );
      expect(outcome.seconds).toBeLessThan(seconds);
      expect(outcome.memory).toBeLessThan(megabytes);
    },
    120_000,
  );

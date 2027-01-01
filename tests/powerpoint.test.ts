/** The program that reads the release decks and compares each chart with its workbook. */
import { expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { check } from "./powerpoint/check.ts";
import { DECKS } from "./powerpoint/decks.ts";
import { madeDeck } from "./powerpoint/made.ts";
import type { Change } from "./powerpoint/made.ts";
import { readZip, writeZip } from "./zip.ts";

/** Gives these files to the program in a folder, and looks whether they are still the same after it. */
function read(
  decks: ReadonlyArray<{ readonly file: string; readonly bytes: Buffer }>,
  ...numbers: ReadonlyArray<string>
) {
  const folder = fs.mkdtempSync(path.join(tmpdir(), "office-blood-check-"));
  try {
    for (const { file, bytes } of decks)
      fs.writeFileSync(path.join(folder, file), bytes);
    const result = check([folder, ...numbers]);
    expect(fs.readdirSync(folder).toSorted()).toEqual(
      decks.map(({ file }) => file).toSorted(),
    );
    for (const { file, bytes } of decks)
      expect(fs.readFileSync(path.join(folder, file)).equals(bytes)).toBe(true);
    return result;
  } finally {
    fs.rmSync(folder, { recursive: true });
  }
}
const nameOf = (number: string) => madeDeck(number).file;
const everyDeck = () => DECKS.map(({ file }) => madeDeck(file.slice(0, 2)));

// ---- The folder

test("all decks are good, and charts with a workbook outside are counted apart", () => {
  const { code, text } = read(everyDeck());
  expect(code, text).toBe(0);
  for (const { file } of DECKS) expect(text).toContain(`${file}: good`);
  expect(text).toContain(
    `${nameOf("15")}: good, 2 slides, 4 of 6 charts agree with their workbook, and 2 have it outside of the deck`,
  );
  expect(text).toContain("All 30 decks are good.");
});

test("the program ends with 1 when a deck is missing, and names each one", () => {
  const { code, text } = read([madeDeck("24")]);
  expect(code).toBe(1);
  expect(text).toContain(`${nameOf("24")}: good`);
  // One piece more than faults, and every deck but one is missing.
  expect(text.split("It isn't in the folder").length).toBe(DECKS.length);
});

test("a file that isn't one of the decks is a fault", () => {
  const { code, text } = read([
    ...everyDeck(),
    { file: "24-old.pptx", bytes: madeDeck("24").bytes },
  ]);
  expect(code).toBe(1);
  expect(text).toContain(
    "24-old.pptx: a fault\n  It isn't one of the 30 decks",
  );
});

test("only the decks that were asked for are read", () => {
  const { code, text } = read([madeDeck("24")], "24");
  expect(code, text).toBe(0);
  expect(text).not.toContain(nameOf("23"));
});

test("a question that nobody can answer ends with 2", () => {
  expect(check([]).code).toBe(2);
  expect(check(["/nowhere/at/all"]).code).toBe(2);
  expect(read([madeDeck("24")], "31").code).toBe(2);
  expect(read([madeDeck("24")], "24", "x").code).toBe(2);
});

test("somebody who starts it sees the same, and it gives the number on", () => {
  const folder = fs.mkdtempSync(path.join(tmpdir(), "office-blood-check-"));
  try {
    const { stdout, exitCode } = Bun.spawnSync([
      process.execPath,
      "--no-env-file",
      path.join(import.meta.dirname, "powerpoint/check.ts"),
      folder,
      "24",
    ]);
    expect(stdout.toString()).toContain("It isn't in the folder");
    expect(exitCode).toBe(1);
  } finally {
    fs.rmSync(folder, { recursive: true });
  }
});

test("a folder that can't be listed ends with 2, and the program says why", () => {
  const folder = fs.mkdtempSync(path.join(tmpdir(), "office-blood-check-"));
  try {
    const at = (name: string) => path.join(folder, name);
    fs.writeFileSync(at("file"), "");
    fs.symlinkSync("loop", at("loop"));
    fs.mkdirSync(at("closed"), { mode: 0 });
    // Nothing is closed for root.
    const names = [
      "file",
      "loop",
      ...(process.getuid?.() === 0 ? [] : ["closed"]),
    ];
    for (const name of names) {
      const { code, text } = check([at(name), "24"]);
      expect(code, name).toBe(2);
      expect(text).toContain(`${at(name)} can't be read as a folder`);
    }
  } finally {
    fs.chmodSync(path.join(folder, "closed"), 0o700);
    fs.rmSync(folder, { recursive: true });
  }
});

test("a path through a link leads to one folder for the list and for each deck", () => {
  const folder = fs.mkdtempSync(path.join(tmpdir(), "office-blood-check-"));
  try {
    const at = (name: string) => path.join(folder, name);
    fs.mkdirSync(at("good"));
    fs.mkdirSync(at("other/nested"), { recursive: true });
    fs.symlinkSync("../other/nested", at("good/link"));
    for (const number of ["24", "27"])
      fs.writeFileSync(at(`good/${nameOf(number)}`), madeDeck(number).bytes);
    const wrong = madeDeck("27", inBook("<v>3.5</v>", "<v>55</v>"));
    fs.writeFileSync(at(`other/${wrong.file}`), wrong.bytes);
    // This is `other`, and not `good`. `path.join` would take the link away.
    const { code, text } = check([`${at("good/link")}/..`, "24", "27"]);
    expect(code).toBe(1);
    expect(text).toContain("It isn't in the folder");
    expect(text).toContain("has 55");
    expect(check([at("good"), "24", "27"]).code).toBe(0);
  } finally {
    fs.rmSync(folder, { recursive: true });
  }
});

test("one deck that can't be read doesn't stop the others", () => {
  const { code, text } = read(
    [{ ...madeDeck("23"), bytes: Buffer.from("nothing") }, madeDeck("24")],
    "23",
    "24",
  );
  expect(code).toBe(1);
  expect(text).toContain(`${nameOf("23")}: a fault`);
  expect(text).toContain(`${nameOf("24")}: good`);
});

test("a deck with other charts than the list says is a fault", () => {
  const { code, text } = read(
    [{ file: nameOf("24"), bytes: madeDeck("27").bytes }],
    "24",
  );
  expect(code).toBe(1);
  expect(text).toContain("It has 2 charts, 0 of them");
});

// ---- Files that can't be read in one way

const edit =
  (name: string, from: string | RegExp, to: string): Change =>
  (parts) => {
    const text = String(parts.get(name));
    const changed = text.replace(from, () => to);
    if (changed === text) throw new Error(`Nothing changed in ${name}`);
    parts.set(name, changed);
  };
const inBook =
  (from: string, to: string): Change =>
  (parts) => {
    const name = "ppt/embeddings/book1.xlsx";
    const book = parts.get(name);
    if (!(book instanceof Buffer)) throw new Error("There is no workbook");
    parts.set(
      name,
      writeZip(
        readZip(book).map((entry) => ({
          name: entry.name,
          data: entry
            .bytes()
            .toString()
            .replace(from, () => to),
        })),
      ),
    );
  };
const wide =
  (name: string): Change =>
  (parts) => {
    parts.set(name, Buffer.from(`\uFEFF${String(parts.get(name))}`, "utf16le"));
  };
const all =
  (...changes: ReadonlyArray<Change>): Change =>
  (parts) => {
    for (const change of changes) change(parts);
  };
const TYPES = "[Content_Types].xml";
const MAIN = "ppt/presentation.xml";
const MAIN_RELS = "ppt/_rels/presentation.xml.rels";
const CHART = "ppt/charts/chart1.xml";
const CHART_RELS = "ppt/charts/_rels/chart1.xml.rels";
const VBA =
  '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="charts/chart1.xml"/></Relationships>';
const MC =
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable';
const IGNORED = (space: string) =>
  `<x:sldId xmlns:x="${space}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" id="300"/></p:sldIdLst>`;

for (const [what, change, fault] of [
  [
    "a workbook that isn't in the archive",
    (parts) => parts.delete("ppt/embeddings/book1.xlsx"),
    "isn't in the archive",
  ],
  [
    "a chart without its relation to the workbook",
    edit(CHART_RELS, /<Relationship .*\/>/, ""),
    "has no relation rId1",
  ],
  [
    "a workbook outside of the deck",
    edit(CHART_RELS, /Target="[^"]*"/, 'Target="Book1" TargetMode="External"'),
    "lies outside",
  ],
  [
    "a chart that is linked where the list of decks says that it isn't",
    edit(
      CHART_RELS,
      /Type="[^"]*" Target="[^"]*"/,
      'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="Book1" TargetMode="External"',
    ),
    "It has 2 charts, 1 of them with a workbook outside",
  ],
  [
    "a relation of an unknown type",
    edit(CHART_RELS, /Type="[^"]*"/, 'Type="urn:wrong/package"'),
    "unknown type urn:wrong/package",
  ],
  [
    "two relations with one name",
    edit(MAIN_RELS, 'Id="rId2"', 'Id="rId1"'),
    "the relation rId1 twice",
  ],
  [
    "a slide without its charts",
    edit("ppt/slides/slide2.xml", /<p:graphicFrame>[^]*<\/p:graphicFrame>/, ""),
    "a chart that is on no slide",
  ],
  [
    "a chart without any value",
    edit(
      CHART,
      /<c:val>[^]*?<\/c:val>/,
      '<c:val><c:numRef><c:f>S1!$B$2:$B$4</c:f><c:numCache><c:ptCount val="3"/></c:numCache></c:numRef></c:val>',
    ),
    "has no full values",
  ],
  [
    "two values in one point",
    edit(CHART, "<c:v>3.5</c:v>", "<c:v>3.5</c:v><c:v>4</c:v>"),
    "2 <v>",
  ],
  [
    "a point after the last one",
    edit(CHART, '<c:pt idx="2"><c:v>-2</c:v>', '<c:pt idx="3"><c:v>-2</c:v>'),
    "a point 3",
  ],
  [
    "two values in one cell",
    inBook("<v>3.5</v>", "<v>3.5</v><v>4</v>"),
    "2 <v>",
  ],
  ["another number in a cell", inBook("<v>3.5</v>", "<v>3.6</v>"), "has 3.6"],
  [
    "TRUE in a cell beside 1",
    all(
      edit(CHART, "<c:v>3.5</c:v>", "<c:v>1</c:v>"),
      inBook('"B2"><v>3.5</v>', '"B2" t="b"><v>1</v>'),
    ),
    "has true",
  ],
  [
    "an empty cell beside 0",
    edit(
      CHART,
      '<c:pt idx="2"><c:v>-2',
      '<c:pt idx="1"><c:v>0</c:v></c:pt><c:pt idx="2"><c:v>-2',
    ),
    "has nothing",
  ],
  [
    "1E-10 beside 0",
    all(
      edit(CHART, "<c:v>3.5</c:v>", "<c:v>0</c:v>"),
      inBook("<v>3.5</v>", "<v>1E-10</v>"),
    ),
    "has 1e-10",
  ],
  [
    "two roots in the list of types",
    edit(TYPES, "<Types", "<Types/><Types"),
    "two roots",
  ],
  [
    "two roots in the relations",
    edit(MAIN_RELS, "<Relationships", "<Relationships/><Relationships"),
    "two roots",
  ],
  [
    "a slide that isn't XML",
    edit("ppt/slides/slide1.xml", "</p:sld>", ""),
    "no end",
  ],
  [
    "a slide of the other form that may be ignored",
    edit(
      MAIN,
      "</p:sldIdLst>",
      IGNORED("http://purl.oclc.org/ooxml/presentationml/main"),
    ),
    "to be ignored",
  ],
  [
    "a slide of the other form",
    edit(
      MAIN,
      "</p:sldIdLst>",
      '<x:sldId xmlns:x="http://purl.oclc.org/ooxml/presentationml/main" id="300"/></p:sldIdLst>',
    ),
    "mixes the two forms",
  ],
  [
    "macros that only a relation names",
    edit(MAIN_RELS, "</Relationships>", VBA),
    "has macros",
  ],
  [
    "macros that only a list of relations with another spelling names",
    (parts) =>
      parts.set(
        "ppt/slides/_rels/slide1.xml.RELS",
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${VBA.replace("charts/", "../charts/")}`,
      ),
    "isn't a plain list of relations",
  ],
  [
    "a list of relations with another spelling and another type",
    all(
      (parts) =>
        parts.set(
          "ppt/slides/_rels/slide1.xml.RELS",
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
        ),
      edit(
        TYPES,
        "</Types>",
        '<Override PartName="/ppt/slides/_rels/slide1.xml.RELS" ContentType="application/xml"/></Types>',
      ),
    ),
    "isn't a plain list of relations",
  ],
  [
    "a list of relations that lies elsewhere",
    (parts) =>
      parts.set("ppt/slide1.xml.rels", String(parts.get("_rels/.rels"))),
    "isn't a plain list of relations",
  ],
  [
    "a list of relations that only its type names",
    all(
      (parts) => parts.set("ppt/slide1.xml", String(parts.get("_rels/.rels"))),
      edit(
        TYPES,
        "</Types>",
        '<Override PartName="/ppt/slide1.xml" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
      ),
    ),
    "isn't a plain list of relations",
  ],
  [
    "a relation inside of a relation",
    edit(
      MAIN_RELS,
      "/></Relationships>",
      `>${VBA.replace("</Relationships>", "")}</Relationship></Relationships>`,
    ),
    "has something inside",
  ],
  [
    "a relation with an attribute that nobody knows",
    edit(MAIN_RELS, 'Id="rId2"', 'Id="rId2" xml:base="/ppt/"'),
    "has the unknown attribute",
  ],
  [
    "macros that a relation in UTF-16 names",
    all(edit(MAIN_RELS, "</Relationships>", VBA), wide(MAIN_RELS)),
    "has macros",
  ],
  [
    "macros that the types in UTF-16 name",
    all(
      edit(
        TYPES,
        "</Types>",
        '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
      ),
      wide(TYPES),
    ),
    "has macros",
  ],
  [
    "macros that the types want to be ignored",
    edit(
      TYPES,
      "</Types>",
      `<x:Default xmlns:x="http://schemas.openxmlformats.org/package/2006/content-types" ${MC}="x" Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>`,
    ),
    "to be ignored",
  ],
  [
    "macros that a relation in an unknown form names",
    edit(
      MAIN_RELS,
      "</Relationships>",
      `<x:Relationship xmlns:x="urn:new" ${MC}="x" Id="rId9" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="charts/chart1.xml"/></Relationships>`,
    ),
    "an element that may be ignored",
  ],
  [
    "an attribute to keep that nothing ignores",
    edit(
      MAIN,
      "</p:sldIdLst>",
      IGNORED("urn:new").replace(
        'mc:Ignorable="x"',
        'mc:PreserveAttributes="x:*"',
      ),
    ),
    "wants to keep x:*",
  ],
  [
    "a form that has to be understood",
    edit(
      MAIN,
      "</p:sldIdLst>",
      IGNORED("urn:new").replace("mc:Ignorable", "mc:MustUnderstand"),
    ),
    "MustUnderstand, which this reader doesn't know",
  ],
  [
    "a workbook outside that is inside too",
    edit(
      CHART_RELS,
      /Type="[^"]*" Target="[^"]*"/,
      `Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/./Book1.xlsx" TargetMode="External"`,
    ),
    "and the archive has that part",
  ],
  [
    "1E-400 beside 0",
    all(
      edit(CHART, "<c:v>3.5</c:v>", "<c:v>0</c:v>"),
      inBook("<v>3.5</v>", "<v>1E-400</v>"),
    ),
    "too small to be compared",
  ],
  [
    "macros in a part that hides them",
    (parts) =>
      parts.set(
        "ppt/hidden.xlsx",
        Buffer.concat([
          Buffer.from("d0cf11e0", "hex"),
          Buffer.from("_VBA_PROJECT", "utf16le"),
        ]),
      ),
    "has macros",
  ],
] satisfies ReadonlyArray<readonly [string, Change, string]>)
  test(`${what} is a fault`, () => {
    const { code, text } = read([madeDeck("27", change)], "27");
    expect(code).toBe(1);
    expect(text).toContain(fault);
  });

for (const [what, change] of [
  [
    "an element in the list of slides that may be ignored",
    edit(MAIN, "</p:sldIdLst>", IGNORED("urn:new")),
  ],
  [
    "attributes to keep that may be ignored",
    edit(
      MAIN,
      "</p:sldIdLst>",
      IGNORED("urn:new").replace(' id="', ' mc:PreserveAttributes="x:*" id="'),
    ),
  ],
  [
    "single quotes and other prefixes",
    all(
      edit("ppt/slides/slide2.xml", /r:id="rId1"/, "q:id = 'rId1'"),
      edit(
        "ppt/slides/slide2.xml",
        'xmlns:r="',
        `xmlns:q='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xmlns:r="`,
      ),
    ),
  ],
  ["its relations in UTF-16", wide(MAIN_RELS)],
] satisfies ReadonlyArray<readonly [string, Change]>)
  test(`a deck with ${what} is good`, () => {
    const { code, text } = read([madeDeck("27", change)], "27");
    expect(code, text).toBe(0);
  });

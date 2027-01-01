/** The made-up workbook that every formula goes into, with names, sheets and tables that read like something else. */
import * as fs from "node:fs";
import { writeZip } from "../zip.ts";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

export const SHEETS =
  "Calc¦Data¦My sheet¦N¦T¦DAY¦Jan¦Feb¦It's¦2024¦Own¦S3¦Signs¦Crowd¦R×2¦C²¦2024Q1¦2024Q4¦2×Data¦1E3¦007¦2022¦2023¦2025".split(
    "¦",
  );
/** Columns that people have, and all signs that mean something in a formula. */
export const ODD =
  "Qty¦N¦DAY¦Unit price¦Total %¦It's¦A#¦[x]¦ lead¦a\nb¦Unit, price¦x:y¦1¦2024¦A1¦R¦TRUE¦Amount (DKK)¦Pris/stk.¦År¦@home¦Sum¦tail ¦a  b¦Straße¦O\"k¦x&y¦{b}¦é¦e\u0301x¦Two words¦a_b".split(
    "¦",
  );
export const SIGNS =
  "Qty¦a@b¦@c¦a#d¦#e¦a'f¦a[g]¦a,h¦a:i¦a j¦ k¦l ¦a\"m¦a]n¦a.o¦#Data¦a_p¦q=r¦[s¦t(u)¦v\u00a0w¦2x¦TRUE¦a;y".split(
    "¦",
  );
/** The rows of the table on the sheet `Own`, so that this many formulas can stand in it. */
export const OWN_ROWS = 400;

interface Table {
  readonly name: string;
  readonly columns: ReadonlyArray<string>;
  readonly rows: number;
}
const tables = (crowded: boolean): Readonly<Record<string, Table>> => ({
  Data: { name: "Orders", columns: ODD, rows: 8 },
  Own: {
    name: "Mine",
    columns: "Qty¦N¦DAY¦Unit price¦A#¦It's¦R¦calc".split("¦"),
    rows: OWN_ROWS,
  },
  Feb: { name: "Table1", columns: ["Col1", "Col2"], rows: 3 },
  S3: { name: "Prices", columns: ["Qty"], rows: 8 },
  Signs: { name: "Signs", columns: SIGNS, rows: 2 },
  // Called like a column and a function.
  ...(crowded
    ? {
        Crowd: { name: "N", columns: ["Qty"], rows: 8 },
        Jan: { name: "DAY", columns: ["Qty"], rows: 8 },
      }
    : {}),
});
/** The formula, and the sheet of a name that only one sheet has. */
const NAMES: ReadonlyArray<readonly [string, string, string?]> = [
  ["_x", "Data!$A$2"],
  ["_x.y", "Data!$A$2"],
  ["a?b", "Data!$A$2"],
  ["Field_1", "Data!$A$2"],
  ["FormatOf", '_xlfn.LAMBDA(_xlpm.c,CELL("format",_xlpm.c))'],
  ["Here", "Data!$A$1", "Data"],
  ["Local", "Data!$A$2", "Data"],
  ["MyFn", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)"],
  ["N_1", "Data!$A$2"],
  ["Områder", "Data!$A$2:$A$9"],
  ["Q1.Sales", "1"],
  ["Sales.2024", "Data!$A$2:$A$9"],
  ["Scale", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)"],
  ["TaxRate", "Data!$A$2"],
  ["Today1x", "Data!$A$2"],
  ["x\\y", "Data!$A$2"],
];
const CROWDED: typeof NAMES = [
  // Called like a sheet.
  ["Feb", "Data!$A$1"],
  ["MAX", "Data!$A$1"],
  ["Q", "Data!$A$1"],
];

/** The names that count in the whole workbook. */
export const WIDE_NAMES = [...NAMES, ...CROWDED]
  .filter(([, , sheet]) => sheet === undefined)
  .map(([name]) => name);

const escaped = (text: string) =>
  text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll('"', "&quot;")
    .replaceAll("\n", "&#10;");
const letters = (column: number): string =>
  (column < 26 ? "" : letters(Math.floor(column / 26) - 1)) +
  String.fromCharCode(65 + (column % 26));
const relations = (
  ...all: ReadonlyArray<readonly [id: string, kind: string, target: string]>
) =>
  `<Relationships xmlns="${PACKAGE}/relationships">${all
    .map(
      ([id, kind, target]) =>
        `<Relationship Id="${id}" Type="${RELATIONS}/${kind}" Target="${target}"${target.startsWith("file:") ? ' TargetMode="External"' : ""}/>`,
    )
    .join("")}</Relationships>`;

const sheet = (table: Table | undefined) => {
  const heads = (table?.columns ?? []).map(
    (name, i) =>
      `<c r="${letters(i)}1" t="inlineStr"><is><t xml:space="preserve">${escaped(name)}</t></is></c>`,
  );
  const wide = (table?.name === "Mine" ? "ABCDEFGH" : "ANT").split("");
  const rows = Array.from(
    { length: table?.rows ?? 8 },
    (_, k) =>
      `<row r="${String(k + 2)}">${wide.map((column, i) => `<c r="${column}${String(k + 2)}"><v>${String(k + i + 1)}</v></c>`).join("")}</row>`,
  );
  return `<worksheet xmlns="${MAIN}" xmlns:r="${RELATIONS}"><sheetData><row r="1">${heads.join("")}</row>${rows.join("")}</sheetData>${table ? '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' : ""}</worksheet>`;
};

/** The part of a sheet, in this workbook and in one that Excel saved. */
export const partOf = (name: string) =>
  `xl/worksheets/sheet${String(SHEETS.indexOf(name) + 1)}.xml`;

/** `crowded` gives it tables and names with the letters of functions and columns, and `renamed` other names to some sheets. */
export function writeWorkbook(
  file: string,
  crowded: boolean,
  renamed: Readonly<Record<string, string>> = {},
) {
  const own = Object.entries(tables(crowded));
  const names = [...NAMES, ...(crowded ? CROWDED : [])].toSorted(([a], [b]) =>
    a.toLowerCase() < b.toLowerCase() ? -1 : 1,
  );
  const parts: Readonly<Record<string, string>> = {
    "[Content_Types].xml": `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${TYPE}sheet.main+xml"/><Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="${TYPE}externalLink+xml"/>${SHEETS.map((name) => `<Override PartName="/${partOf(name)}" ContentType="${TYPE}worksheet+xml"/>`).join("")}${own.map((_, i) => `<Override PartName="/xl/tables/table${String(i + 1)}.xml" ContentType="${TYPE}table+xml"/>`).join("")}</Types>`,
    "_rels/.rels": relations(["rId1", "officeDocument", "xl/workbook.xml"]),
    "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${RELATIONS}"><sheets>${SHEETS.map((name, i) => `<sheet name="${renamed[name] ?? name}" sheetId="${String(i + 1)}" r:id="rId${String(i + 1)}"/>`).join("")}</sheets><externalReferences><externalReference r:id="rId50"/></externalReferences><definedNames>${names.map(([name, formula, place]) => `<definedName name="${name}"${place === undefined ? "" : ` localSheetId="${String(SHEETS.indexOf(place))}"`}>${formula}</definedName>`).join("")}</definedNames></workbook>`,
    "xl/_rels/workbook.xml.rels": relations(
      ...SHEETS.map(
        (name, i) =>
          [
            `rId${String(i + 1)}`,
            "worksheet",
            partOf(name).replace("xl/", ""),
          ] as const,
      ),
      ["rId50", "externalLink", "externalLinks/externalLink1.xml"],
    ),
    ...Object.fromEntries(
      SHEETS.map((name) => [partOf(name), sheet(tables(crowded)[name])]),
    ),
    ...Object.fromEntries(
      own.flatMap(([name, { name: called, columns, rows }], i) => {
        const area = `A1:${letters(columns.length - 1)}${String(rows + 1)}`;
        return [
          [
            partOf(name).replace("worksheets/", "worksheets/_rels/") + ".rels",
            relations(["rId1", "table", `../tables/table${String(i + 1)}.xml`]),
          ],
          [
            `xl/tables/table${String(i + 1)}.xml`,
            `<table xmlns="${MAIN}" id="${String(i + 1)}" name="${called}" displayName="${called}" ref="${area}" totalsRowShown="0"><autoFilter ref="${area}"/><tableColumns count="${String(columns.length)}">${columns.map((column, k) => `<tableColumn id="${String(k + 1)}" name="${escaped(column).replaceAll("&#10;", "_x000a_")}"/>`).join("")}</tableColumns></table>`,
          ],
        ];
      }),
    ),
    "xl/externalLinks/externalLink1.xml": `<externalLink xmlns="${MAIN}"><externalBook xmlns:r="${RELATIONS}" r:id="rId1"><sheetNames><sheetName val="Data"/></sheetNames><definedNames><definedName name="Rate" refersTo="=Data!$A$1"/></definedNames></externalBook></externalLink>`,
    "xl/externalLinks/_rels/externalLink1.xml.rels": relations([
      "rId1",
      "externalLinkPath",
      "file:///C:/made-up/Prices.xlsx",
    ]),
  };
  fs.writeFileSync(
    file,
    writeZip(Object.entries(parts).map(([name, data]) => ({ name, data }))),
  );
}

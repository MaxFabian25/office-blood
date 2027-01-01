/** Small decks with the names and the charts of the real ones. */
import { workbook } from "../decks/workbook.ts";
import type { Rows } from "../decks/workbook.ts";
import { readZip, writeZip } from "../zip.ts";
import { DECKS } from "./decks.ts";

const OPEN = "http://schemas.openxmlformats.org";
const OFFICE = `${OPEN}/officeDocument/2006/relationships`;
const PACKAGE = `${OPEN}/package/2006`;
const MAIN = `${OPEN}/presentationml/2006/main`;
const DRAWING = `${OPEN}/drawingml/2006/main`;
const CHART = `${OPEN}/drawingml/2006/chart`;
const TYPE = "application/vnd.openxmlformats-officedocument.";

/** The workbook behind each chart. Its second month has no number for North. */
const ROWS: Rows = [
  ["Month", "North", "South"],
  ["Jan", 3.5, 1.25],
  ["Feb", "", 4],
  ["Mar", -2, 5],
];

const relations = (
  list: ReadonlyArray<readonly [id: string, type: string, target: string]>,
) =>
  `<Relationships xmlns="${PACKAGE}/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join("")}</Relationships>`;

const cache = (
  kind: "str" | "num",
  area: string,
  points: ReadonlyArray<string>,
) =>
  `<c:${kind}Ref><c:f>S1!${area}</c:f><c:${kind}Cache><c:ptCount val="${String(points.length)}"/>${points.map((v, i) => (v === "" ? "" : `<c:pt idx="${String(i)}"><c:v>${v}</c:v></c:pt>`)).join("")}</c:${kind}Cache></c:${kind}Ref>`;
const series = (order: number, letter: string) => {
  const column = ROWS.map((row) => String(row[order + 1] ?? ""));
  return `<c:ser><c:idx val="${String(order)}"/><c:order val="${String(order)}"/><c:tx>${cache("str", `$${letter}$1`, column.slice(0, 1))}</c:tx><c:cat>${cache(
    "str",
    "$A$2:$A$4",
    ROWS.slice(1).map((row) => String(row[0])),
  )}</c:cat><c:val>${cache("num", `$${letter}$2:$${letter}$4`, column.slice(1))}</c:val></c:ser>`;
};
const CHART_XML = `<c:chartSpace xmlns:c="${CHART}" xmlns:r="${OFFICE}"><c:chart><c:plotArea><c:barChart>${series(0, "B")}${series(1, "C")}</c:barChart></c:plotArea></c:chart><c:externalData r:id="rId1"/></c:chartSpace>`;

const BOOK = writeZip(
  readZip(workbook([ROWS], false)).map((entry) => ({
    name: entry.name,
    // The cell without a number isn't there at all.
    data: entry
      .bytes()
      .toString()
      .replace('<c r="B3" t="inlineStr"><is><t></t></is></c>', ""),
  })),
);

type Parts = Map<string, string | Buffer>;
/** The parts of a deck with two slides and all of its charts on the second one. */
function partsOf({ charts, file }: (typeof DECKS)[number]): Parts {
  const count = charts?.count ?? 0;
  const numbers = Array.from({ length: count }, (_, i) => String(i + 1));
  const isOutside = (n: string) => Number(n) <= (charts?.outside ?? 0);
  const hasMacros = file.endsWith(".pptm");
  const slide = (frames: string) =>
    `<p:sld xmlns:p="${MAIN}" xmlns:a="${DRAWING}" xmlns:r="${OFFICE}"><p:cSld><p:spTree>${frames}</p:spTree></p:cSld></p:sld>`;
  const frame = (n: string) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${n}" name="Chart ${n}"/></p:nvGraphicFramePr><a:graphic><a:graphicData uri="${CHART}"><c:chart xmlns:c="${CHART}" r:id="rId${n}"/></a:graphicData></a:graphic></p:graphicFrame>`;
  return new Map<string, string | Buffer>([
    [
      "[Content_Types].xml",
      `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xlsx" ContentType="${TYPE}spreadsheetml.sheet"/><Override PartName="/ppt/presentation.xml" ContentType="${hasMacros ? "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml" : `${TYPE}presentationml.presentation.main+xml`}"/>${hasMacros ? `<Override PartName="/ppt/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>` : ""}${["1", "2"].map((n) => `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="${TYPE}presentationml.slide+xml"/>`).join("")}${numbers.map((n) => `<Override PartName="/ppt/charts/chart${n}.xml" ContentType="${TYPE}drawingml.chart+xml"/>`).join("")}</Types>`,
    ],
    [
      "_rels/.rels",
      relations([["rId1", `${OFFICE}/officeDocument`, "ppt/presentation.xml"]]),
    ],
    [
      "ppt/presentation.xml",
      `<p:presentation xmlns:p="${MAIN}" xmlns:r="${OFFICE}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst></p:presentation>`,
    ],
    [
      "ppt/_rels/presentation.xml.rels",
      relations([
        ["rId1", `${OFFICE}/slide`, "slides/slide1.xml"],
        ["rId2", `${OFFICE}/slide`, "slides/slide2.xml"],
        ...(hasMacros
          ? [
              [
                "rId3",
                "http://schemas.microsoft.com/office/2006/relationships/vbaProject",
                "vbaProject.bin",
              ] as const,
            ]
          : []),
      ]),
    ],
    ...(hasMacros
      ? [["ppt/vbaProject.bin", Buffer.from("macros")] as const]
      : []),
    ["ppt/slides/slide1.xml", slide("")],
    ["ppt/slides/slide2.xml", slide(numbers.map((n) => frame(n)).join(""))],
    [
      "ppt/slides/_rels/slide2.xml.rels",
      relations(
        numbers.map((n) => [
          `rId${n}`,
          `${OFFICE}/chart`,
          `../charts/chart${n}.xml`,
        ]),
      ),
    ],
    ...numbers.flatMap((n) => [
      [`ppt/charts/chart${n}.xml`, CHART_XML] as const,
      [
        `ppt/charts/_rels/chart${n}.xml.rels`,
        isOutside(n)
          ? `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${OFFICE}/oleObject" Target="Book1" TargetMode="External"/></Relationships>`
          : relations([
              ["rId1", `${OFFICE}/package`, `../embeddings/book${n}.xlsx`],
            ]),
      ] as const,
      ...(isOutside(n)
        ? []
        : [[`ppt/embeddings/book${n}.xlsx`, BOOK] as const]),
    ]),
  ]);
}

export type Change = (parts: Parts) => void;
/** The deck with a number, such as `06`. */
export function madeDeck(number: string, change?: Change) {
  const row = DECKS.find(({ file }) => file.startsWith(number));
  if (row === undefined) throw new Error(`There is no deck ${number}`);
  const parts = partsOf(row);
  change?.(parts);
  return {
    file: row.file,
    bytes: writeZip([...parts].map(([name, data]) => ({ name, data }))),
  };
}

const plain = (value: string | number | undefined) =>
  value === undefined || value === ""
    ? "nothing"
    : typeof value === "number"
      ? `number:${String(value)}`
      : `text:${value}`;

/** What the stand-in for PowerPoint shows of each deck. It comes from the numbers above, and not from the program under test. */
export const SHOWN = Object.fromEntries(
  DECKS.map(({ file, charts }) => [
    file,
    {
      slides: 2,
      charts: Array.from({ length: charts?.count ?? 0 }, (_, i) => ({
        slide: 2,
        id: i + 1,
        // As PowerPoint calls a chart in a placeholder, whatever its name in the file is.
        name: `Content Placeholder ${String(i + 1)}`,
        sheet: "S1",
        // 0xB0D7019E as PowerPoint gives it, with a sign.
        fails: charts?.isOld === true ? 0xb0d7019e - 2 ** 32 : 0,
        cells: Object.fromEntries(
          ROWS.flatMap((row, r) =>
            row.map((value, c) => [
              `${"ABC"[c] ?? ""}${String(r + 1)}`,
              plain(value),
            ]),
          ),
        ),
        series: [1, 2].map((c) => ({
          name: plain(ROWS[0]?.[c]),
          categories: ROWS.slice(1).map((row) => plain(row[0])),
          values: ROWS.slice(1).map((row) => plain(row[c])),
        })),
      })),
    },
  ]),
);

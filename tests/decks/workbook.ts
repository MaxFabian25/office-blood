/** The smallest workbooks that can stand behind a chart. */
import { writeZip } from "../zip.ts";

const FORMATS = "http://schemas.openxmlformats.org";
const MAIN = `${FORMATS}/spreadsheetml/2006/main`;
const PACKAGE = `${FORMATS}/package/2006`;
const OFFICE = `${FORMATS}/officeDocument/2006/relationships`;
const TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

/** The letters of a column, which counts from 0. */
export const letters = (column: number): string =>
  (column < 26 ? "" : letters(Math.floor(column / 26) - 1)) +
  String.fromCodePoint(65 + (column % 26));

const relations = (list: ReadonlyArray<readonly [string, string, string]>) =>
  `<Relationships xmlns="${PACKAGE}/relationships">${list.map(([id, kind, target]) => `<Relationship Id="${id}" Type="${OFFICE}/${kind}" Target="${target}"/>`).join("")}</Relationships>`;
const each = <A>(all: ReadonlyArray<A>, write: (one: A, i: number) => string) =>
  all.map((one, i) => write(one, i)).join("");

export type Rows = ReadonlyArray<ReadonlyArray<string | number>>;

/** A workbook with the sheets `S1`, `S2` and so on. Unless it is told otherwise, a table covers each of them, and its first row has the headers. */
export const workbook = (sheets: ReadonlyArray<Rows>, has_tables = true) =>
  writeZip([
    {
      name: "[Content_Types].xml",
      data: `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="${TYPE}sheet.main+xml"/>${each(sheets, (_, i) => `<Override PartName="/xl/worksheets/s${String(i + 1)}.xml" ContentType="${TYPE}worksheet+xml"/>${has_tables ? `<Override PartName="/xl/tables/t${String(i + 1)}.xml" ContentType="${TYPE}table+xml"/>` : ""}`)}</Types>`,
    },
    {
      name: "_rels/.rels",
      data: relations([["r1", "officeDocument", "/xl/workbook.xml"]]),
    },
    {
      name: "xl/workbook.xml",
      data: `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets>${each(sheets, (_, i) => `<sheet name="S${String(i + 1)}" sheetId="${String(i + 1)}" r:id="r${String(i + 1)}"/>`)}</sheets></workbook>`,
    },
    {
      name: "xl/_rels/workbook.xml.rels",
      data: relations(
        sheets.map((_, i) => [
          `r${String(i + 1)}`,
          "worksheet",
          `/xl/worksheets/s${String(i + 1)}.xml`,
        ]),
      ),
    },
    ...sheets.flatMap((rows, i) => {
      const [headers = []] = rows;
      const number = String(i + 1);
      const sheet = {
        name: `xl/worksheets/s${number}.xml`,
        data: `<worksheet xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheetData>${each(rows, (row, r) => `<row r="${String(r + 1)}">${each(row, (value, c) => `<c r="${letters(c)}${String(r + 1)}"${typeof value === "string" ? ` t="inlineStr"><is><t>${value}</t></is>` : `><v>${String(value)}</v>`}</c>`)}</row>`)}</sheetData>${has_tables ? '<tableParts count="1"><tablePart r:id="r1"/></tableParts>' : ""}</worksheet>`,
      };
      if (!has_tables) return [sheet];
      const area = `A1:${letters(headers.length - 1)}${String(rows.length)}`;
      return [
        sheet,
        {
          name: `xl/worksheets/_rels/s${number}.xml.rels`,
          data: relations([["r1", "table", `/xl/tables/t${number}.xml`]]),
        },
        {
          name: `xl/tables/t${number}.xml`,
          data: `<table xmlns="${MAIN}" id="${number}" name="T${number}" displayName="T${number}" ref="${area}"><autoFilter ref="${area}"/><tableColumns count="${String(headers.length)}">${each(headers, (name, c) => `<tableColumn id="${String(c + 1)}" name="${String(name)}"/>`)}</tableColumns></table>`,
        },
      ];
    }),
  ]);

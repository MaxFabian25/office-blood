/**
 * A workbook that has everything the package reads, written so that a test can repeat any element of it and make any value long.
 * `{n}` is the number of the copy, and `{_n}` too, but nothing in the first one. Both stand where a file can't say the same twice, such
 * as in the name of a sheet. What the file says about its own lists is filled in at the end, so it's true however long they get:
 * `{count}` how many elements there are inside, `{here}` and `{row}` the place of a cell and a row, `{spans}` the columns of a row,
 * `{all}` the area of a sheet, and `{table}` the area of the table, with its columns and the rows of the sheet that it stands in.
 */
import { writeZip } from "./zip.ts";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const CHOICES = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const RICH = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";
const SHEETML = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

/** The content type of each part besides the lists that the package keeps itself. */
const TYPES: Record<string, string> = {
  "xl/workbook.xml": `${SHEETML}sheet.main+xml`,
  "xl/worksheets/sheet1.xml": `${SHEETML}worksheet+xml`,
  "xl/worksheets/sheet2.xml": `${SHEETML}worksheet+xml`,
  "xl/styles.xml": `${SHEETML}styles+xml`,
  "xl/sharedStrings.xml": `${SHEETML}sharedStrings+xml`,
  "xl/tables/table1.xml": `${SHEETML}table+xml`,
  "xl/metadata.xml": `${SHEETML}sheetMetadata+xml`,
  "xl/calcChain.xml": `${SHEETML}calcChain+xml`,
  "xl/pivotTables/pivotTable1.xml": `${SHEETML}pivotTable+xml`,
  "xl/pivotCache/pivotCacheDefinition1.xml": `${SHEETML}pivotCacheDefinition+xml`,
  "xl/externalLinks/externalLink1.xml": `${SHEETML}externalLink+xml`,
  "xl/richData/rdrichvalue.xml": "application/vnd.ms-excel.rdrichvalue+xml",
  "xl/richData/rdrichvaluestructure.xml":
    "application/vnd.ms-excel.rdrichvaluestructure+xml",
};

const relations = (
  ...list: ReadonlyArray<
    readonly [id: string, type: string, target: string, more?: string]
  >
) =>
  `<Relationships xmlns="${PACKAGE}/relationships">${list.map(([id, type, target, more]) => `<Relationship Id="${id}{_n}" Type="${type.includes(":") ? type : `${OFFICE}/${type}`}" Target="${target}"${more ?? ""}/>`).join("")}</Relationships>`;

export const MODEL: Readonly<Record<string, string>> = {
  "[Content_Types].xml": `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels{_n}" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml{_n}" ContentType="application/xml"/>${Object.entries(
    TYPES,
  )
    .map(
      ([name, type]) =>
        `<Override PartName="/${name}{_n}" ContentType="${type}"/>`,
    )
    .join(
      "",
    )}<Override PartName="/gone.xml{_n}" ContentType="application/xml"/></Types>`,
  "_rels/.rels": relations(
    ["rId1", "officeDocument", "xl/workbook.xml"],
    ["rId0", "extra", "docProps/app.xml"],
  ),
  "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><workbookPr date1904="0"/><mc:AlternateContent xmlns:mc="${CHOICES}"><mc:Choice Requires="x15"><a/></mc:Choice><mc:Fallback><b/></mc:Fallback></mc:AlternateContent><workbookProtection lockStructure="0"/><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Data{_n}" sheetId="1{n}" state="visible" r:id="rId1"/><sheet name="Second{_n}" sheetId="2{n}" r:id="rId2"/></sheets><functionGroups><functionGroup name="a"/></functionGroups><externalReferences><externalReference r:id="rId8"/></externalReferences><definedNames><definedName name="Rate{_n}" localSheetId="0" hidden="0">Data!$A$1+[1]Prices!A1</definedName></definedNames><calcPr calcId="1"/><extLst><ext uri="a"><a/></ext></extLst></workbook>`,
  "xl/_rels/workbook.xml.rels": relations(
    ["rId1", "worksheet", "worksheets/sheet1.xml"],
    ["rId2", "worksheet", "worksheets/sheet2.xml"],
    ["rId3", "styles", "styles.xml"],
    ["rId4", "sharedStrings", "sharedStrings.xml"],
    ["rId5", "sheetMetadata", "metadata.xml"],
    [
      "rId6",
      "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue",
      "richData/rdrichvalue.xml",
    ],
    [
      "rId7",
      "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure",
      "richData/rdrichvaluestructure.xml",
    ],
    ["rId8", "externalLink", "externalLinks/externalLink1.xml"],
    ["rId9", "calcChain", "calcChain.xml"],
    ["rId10", "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml"],
    ["rId0", "extra", "extra.xml"],
  ),
  "xl/externalLinks/externalLink1.xml": `<externalLink xmlns="${MAIN}" xmlns:r="${OFFICE}"><externalBook r:id="rId1"><sheetNames><sheetName val="Prices"/></sheetNames></externalBook></externalLink>`,
  "xl/externalLinks/_rels/externalLink1.xml.rels": relations([
    "rId1",
    "externalLinkPath",
    "file:///C:/x/Prices.xlsx",
    ` TargetMode="External"`,
  ]),
  "xl/styles.xml": `<styleSheet xmlns="${MAIN}"><numFmts count="{count}"><numFmt numFmtId="{200+n}" formatCode="yyyy\\-mm\\-dd"/></numFmts><fonts count="{count}"><font><b/><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font></fonts><fills count="{count}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"><fgColor rgb="FF000000"/></patternFill></fill></fills><borders count="{count}"><border><left style="thin"/><right/></border></borders><cellStyleXfs count="{count}"><xf numFmtId="0"/></cellStyleXfs><cellXfs count="{count}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="200" fontId="0" applyNumberFormat="1"><alignment wrapText="1"/><protection locked="0"/></xf></cellXfs><cellStyles count="{count}"><cellStyle name="Normal{_n}" xfId="0" builtinId="0"/></cellStyles><dxfs count="{count}"><dxf><font><b/></font></dxf></dxfs></styleSheet>`,
  "xl/sharedStrings.xml": `<sst xmlns="${MAIN}" count="3" uniqueCount="{count}"><si><t xml:space="preserve">one</t></si><si><r><rPr><b/><sz val="11"/></rPr><t>two</t></r><rPh sb="0" eb="1"><t>three</t></rPh><phoneticPr fontId="1"/></si></sst>`,
  "xl/worksheets/sheet1.xml": `<worksheet xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheetPr codeName="a"><tabColor rgb="FF000000"/></sheetPr><dimension ref="{all}"/><sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews><cols><col min="{1+n}" max="{1+n}" width="9" style="1"/></cols><sheetData><row spans="{spans}" ht="15" s="1" customFormat="1"><c s="1"><v>45000</v></c><c t="s"><v>0</v></c></row><row><c t="s"><v>1</v></c></row><row><c t="inlineStr"><is><t>inside</t></is></c></row><row><c t="inlineStr"><is><r><rPr><b/></rPr><t>pieces</t></r></is></c></row><row><c t="str"><f>"a"&amp;Rate</f><v>a result</v></c></row><row><c t="b"><v>1</v></c><c t="e"><v>#N/A</v></c><c t="e" vm="1"><v>#VALUE!</v></c><c t="d"><v>2026-12-24</v></c></row><row><c><f>SUM(Orders[[#This Row],[Qty]])+[1]Prices!A1+Second!B2</f><v>1</v></c></row><row><c><f t="shared" si="{n}" ref="A1:XFD1048576">Orders[Qty]*A1+[1]Prices!B1</f><v>1</v></c></row><row><c><f t="shared" si="0"/><v>1</v></c></row><row><c cm="1"><f t="array" ref="{here}">_xlfn.UNIQUE(A1:A2)</f><v>1</v></c></row><row><c><f t="dataTable" ref="{here}" dt2D="0" dtr="0" r1="B1"/><v>1</v></c></row><row><c/></row></sheetData><sheetProtection sheet="0"/><autoFilter ref="A1:B9"><filterColumn colId="0"/></autoFilter><mergeCells count="{count}"><mergeCell ref="{merged}"/></mergeCells><conditionalFormatting sqref="A1:A9"><cfRule type="expression" priority="1"><formula>A1&gt;1</formula></cfRule></conditionalFormatting><dataValidations count="{count}"><dataValidation type="list" sqref="C1"><formula1>"a,b"</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A1" r:id="rId0"/></hyperlinks><extLst><ext uri="a"><a/></ext></extLst></worksheet>`,
  "xl/worksheets/_rels/sheet1.xml.rels": relations(
    ["rId1", "pivotTable", "../pivotTables/pivotTable1.xml"],
    ["rId0", "hyperlink", "https://example.com/", ` TargetMode="External"`],
  ),
  "xl/worksheets/sheet2.xml": `<worksheet xmlns="${MAIN}" xmlns:r="${OFFICE}"><dimension ref="{all}"/><sheetData><row r="{row}" spans="{spans}"><c r="{here}" t="inlineStr"><is><t>Qty</t></is></c><c r="{here}" t="inlineStr"><is><t>Price{_n}</t></is></c></row><row r="{row}"><c r="{here}"><v>1</v></c><c r="{here}"><f>Orders[[#This Row],[Qty]]*2</f><v>2</v></c></row></sheetData><tableParts count="{count}"><tablePart r:id="rId1"/></tableParts></worksheet>`,
  "xl/worksheets/_rels/sheet2.xml.rels": relations(
    ["rId1", "table", "../tables/table1.xml"],
    ["rId0", "comments", "../comments1.xml"],
  ),
  "xl/tables/table1.xml": `<table xmlns="${MAIN}" id="1" name="Orders" displayName="Orders" ref="{table}" totalsRowShown="0"><autoFilter ref="{table}"><filterColumn colId="{n}"/></autoFilter><tableColumns count="{count}"><tableColumn id="1{n}" name="Qty{_n}"/><tableColumn id="2{n}" name="Price{_n}"><calculatedColumnFormula>Orders[[#This Row],[Qty]]*2</calculatedColumnFormula></tableColumn></tableColumns><tableStyleInfo name="TableStyleMedium2"/></table>`,
  "xl/pivotTables/pivotTable1.xml": `<pivotTableDefinition xmlns="${MAIN}" name="P" cacheId="1"><location ref="H1:I9" firstHeaderRow="1"/><pivotFields count="{count}"><pivotField><items><item x="0"/></items></pivotField></pivotFields></pivotTableDefinition>`,
  "xl/pivotCache/pivotCacheDefinition1.xml": `<pivotCacheDefinition xmlns="${MAIN}" xmlns:r="${OFFICE}"><cacheSource type="worksheet"><worksheetSource ref="A1:B9" sheet="Data"/></cacheSource><cacheFields count="{count}"><cacheField name="a{_n}"/></cacheFields></pivotCacheDefinition>`,
  "xl/calcChain.xml": `<calcChain xmlns="${MAIN}"><c r="A5" i="1"/></calcChain>`,
  "xl/metadata.xml": `<metadata xmlns="${MAIN}" xmlns:x="${RICH}"><metadataTypes count="{count}"><metadataType name="XLDAPR" minSupportedVersion="120000"/><metadataType name="XLRICHVALUE"/></metadataTypes><metadataStrings count="{count}"><s v="a"/></metadataStrings><mdxMetadata count="{count}"><mdx n="0" f="v"><t c="1"/></mdx></mdxMetadata><futureMetadata name="XLRICHVALUE" count="{count}"><bk><extLst><ext uri="a"><x:rvb i="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="{count}"><bk><rc t="1" v="0"/></bk></cellMetadata><valueMetadata count="{count}"><bk><rc t="2" v="0"/></bk></valueMetadata></metadata>`,
  "xl/richData/rdrichvalue.xml": `<rvData xmlns="${RICH}"><rv s="0"><v>9</v><v>13</v></rv></rvData>`,
  "xl/richData/rdrichvaluestructure.xml": `<rvStructures xmlns="${RICH}"><s t="_error"><k n="colOffset" t="i"/><k n="errorType" t="i"/></s></rvStructures>`,
};

/** An element or a value: its part, and where it stands there. */
export interface Spot {
  readonly part: string;
  readonly from: number;
  readonly to: number;
  readonly name: string;
}

/** Every element that isn't the root of its part, from its tag to the end of it. */
export const elementsOf = (
  model: Readonly<Record<string, string>>,
): ReadonlyArray<Spot> =>
  Object.entries(model).flatMap(([part, xml]) => {
    const out: Array<Spot> = [];
    const open: Array<Spot> = [];
    for (const found of xml.matchAll(/<(\/?)([\w:]+)[^>]*?(\/?)>/g)) {
      const [tag, closes, name = ""] = found;
      const spot = {
        part,
        from: found.index,
        to: found.index + tag.length,
        name,
      };
      if (closes !== "") {
        const start = open.pop();
        if (start !== undefined && open.length > 0)
          out.push({ ...start, to: spot.to });
      } else if (found[3] !== "") out.push(spot);
      else open.push(spot);
    }
    return out.sort((a, b) => a.from - b.from);
  });
export const ELEMENTS = elementsOf(MODEL);

/** Every value of an attribute, and every text. */
export const valuesOf = (
  model: Readonly<Record<string, string>>,
): ReadonlyArray<Spot> =>
  Object.entries(model).flatMap(([part, xml]) => [
    ...[...xml.matchAll(/ ([\w:]+)="([^"]+)"/g)]
      .filter(([, name = ""]) => !name.startsWith("xmlns"))
      .map((found) => ({
        part,
        from: found.index + (found[1]?.length ?? 0) + 3,
        to: found.index + found[0].length - 1,
        name: found[1] ?? "",
      })),
    ...[...xml.matchAll(/<([\w:]+)[^>]*>([^<]+)</g)].map((found) => ({
      part,
      from: found.index + found[0].length - 1 - (found[2]?.length ?? 0),
      to: found.index + found[0].length - 1,
      name: found[1] ?? "",
    })),
  ]);
export const VALUES = valuesOf(MODEL);

export interface Change {
  readonly repeat: ReadonlyArray<Spot>;
  readonly times: number;
  /** Values that get longer, with letters behind them or by saying the same again and again. */
  readonly long: ReadonlyArray<Spot>;
  readonly length: number;
  readonly again: boolean;
}

/** Values that a file can have anywhere, and that are at the edge of what a reader expects there. */
const ODD = [
  "",
  " ",
  "0",
  "-1",
  "1",
  "255",
  "256",
  "65535",
  "4294967295",
  "4294967296",
  "99999999999999999999",
  "1E999",
  "1e-320",
  "NaN",
  "true",
  "A1",
  "A0",
  "XFD1048576",
  "XFE1",
  "$A$1",
  "A1:A1",
  "B2:A1",
  "A1:XFD1048576",
  "A:A",
  "1:1",
  "s",
  "str",
  "e",
  "d",
  "shared",
  "array",
  "dataTable",
  "[1]",
  "[1]Data!A1",
  "[0]!x",
  "[999999999]",
  "Orders[",
  "Orders[[#This Row],[Qty]]",
  "#REF!",
  "#SPILL!",
  "'",
  "''!A1",
  "&quot;",
  "&#0;",
  "&#x1F600;",
  "&amp;",
  "é",
  "_x0000_",
  "_x005F_",
  "/",
  "..",
  "../..",
  "../tables/table1.xml",
  "/xl/workbook.xml",
  "worksheets/sheet1.xml",
  "rId1",
  "rId2",
  "[h]:mm",
  "[$-409]",
  "[",
  "0;0;0;0;0",
  "\\",
  "2026-12-24",
  "2026-12-24T23:59:59Z",
  "24:00",
];

const textOf = ({ part, from, to }: Spot) =>
  (MODEL[part] ?? "").slice(from, to);
const NOWHERE: Spot = { part: "", from: 0, to: 0, name: "" };

/**
 * The workbook with a few mistakes, which `below` picks: it gives a number from 0 up to the one that is asked for. An element comes
 * twice, is gone or stands in another place, a value stands where another one belongs, or a part ends early.
 */
export function mixed(below: (n: number) => number): {
  readonly file: Buffer;
  readonly what: string;
} {
  const one = (spots: ReadonlyArray<Spot>) =>
    spots[below(spots.length)] ?? NOWHERE;
  const edits: Array<Spot & { readonly text: string }> = [];
  for (let left = 1 + below(3); left > 0; left--) {
    const way = below(30);
    const value = one(VALUES);
    const element = one(ELEMENTS);
    const inPart = (spot: Spot) => spot.part === element.part;
    if (way === 0)
      edits.push({
        ...element,
        to: (MODEL[element.part] ?? "").length,
        name: `end ${element.name}`,
        text: "",
      });
    else if (way < 7)
      edits.push({
        ...element,
        name: `twice ${element.name}`,
        text: textOf(element).repeat(2),
      });
    else if (way < 10)
      edits.push({ ...element, name: `no ${element.name}`, text: "" });
    else if (way < 13)
      edits.push({
        ...element,
        to: element.from,
        name: `one more before ${element.name}`,
        text: textOf(one(ELEMENTS.filter(inPart))),
      });
    else if (way < 20)
      edits.push({
        ...value,
        name: `another ${value.name}`,
        text: textOf(one(VALUES)),
      });
    else
      edits.push({
        ...value,
        name: `odd ${value.name}`,
        text: ODD[below(ODD.length)] ?? "",
      });
  }
  const parts = Object.entries(MODEL).map(([part, xml]) => {
    let [out, at] = ["", 0];
    for (const edit of edits
      .filter((one) => one.part === part)
      .toSorted((a, b) => a.from - b.from)) {
      if (edit.from < at) continue;
      out += xml.slice(at, edit.from) + edit.text;
      at = edit.to;
    }
    return { name: part, xml: numbered(out + xml.slice(at), 0) };
  });
  return {
    file: writeZip(filled(parts)),
    what: edits
      .map(
        ({ part, name, from, text }) =>
          `${part} ${name} at ${String(from)}: ${text.slice(0, 60)}`,
      )
      .join(", "),
  };
}

/** The text of a copy, with its number. */
export const numbered = (xml: string, n: number) =>
  xml.includes("{")
    ? xml
        .replaceAll("{n}", String(n))
        .replaceAll("{_n}", n === 0 ? "" : `_${String(n)}`)
        .replaceAll("{merged}", `C${String(2000 + n)}:D${String(2000 + n)}`)
        .replace(/\{(\d+)\+n\}/g, (_, start) => String(Number(start) + n))
    : xml;

/** The letters of a column. The first one is 0. */
export const letters = (column: number): string =>
  column < 0
    ? ""
    : letters(Math.floor(column / 26) - 1) +
      String.fromCharCode(65 + (column % 26));

/** A part of a workbook that doesn't say yet what its lists hold. */
export interface Part {
  readonly name: string;
  readonly xml: string;
}

/** Counts what is inside of each element that says how much it is. */
const counted = (xml: string) => {
  if (!xml.includes("{count}")) return xml;
  const all: Array<{ inside: number }> = [];
  const open: Array<{ inside: number }> = [];
  for (const [tag, closes] of xml.matchAll(/<(\/?)\w[^>]*>/g)) {
    if (closes !== "") {
      open.pop();
      continue;
    }
    const above = open.at(-1);
    if (above) above.inside += 1;
    const own = { inside: 0 };
    if (tag.includes("{count}")) all.push(own);
    if (!tag.endsWith("/>")) open.push(own);
  }
  let next = 0;
  return xml.replaceAll("{count}", () => String(all[next++]?.inside ?? 0));
};

/** Says where each row and each cell stands, and how far they go. */
const placed = (xml: string) => {
  if (!/\{(?:here|row|all|spans)\}/.test(xml)) return xml;
  let [row, column, widest] = [0, -1, 0];
  const wide: Array<number> = [];
  const out = xml.replace(
    /<row(?=[ >/])|<c(?=[ >/])|\{here\}|\{row\}/g,
    (found) => {
      if (found === "{here}") return `${letters(column)}${String(row)}`;
      if (found === "{row}") return String(row);
      if (found === "<row") {
        [row, column] = [row + 1, -1];
        return `<row{${String(row)}}`;
      }
      column += 1;
      wide[row] = column + 1;
      widest = Math.max(widest, column);
      return found;
    },
  );
  return out
    .replace(
      /<row\{(\d+)\}([^>]*)/g,
      (_, which: string, rest: string) =>
        `<row${rest.replace("{spans}", `1:${String(wide[Number(which)] ?? 1)}`)}`,
    )
    .replaceAll("{all}", `A1:${letters(widest)}${String(Math.max(row, 1))}`);
};

const TABLE = "xl/tables/table1.xml";
const TABLE_SHEET = "xl/worksheets/sheet2.xml";
const many = (xml: string, name: string) =>
  xml.split(new RegExp(`<${name}(?=[ >/])`)).length - 1;

/** The parts with what the file says about its own lists. */
export function filled(
  parts: ReadonlyArray<Part>,
): ReadonlyArray<{ readonly name: string; readonly data: string }> {
  const xmlOf = (wanted: string) =>
    parts.find(({ name }) => name === wanted)?.xml ?? "";
  const columns = Math.max(many(xmlOf(TABLE), "tableColumn"), 1);
  const table = `A1:${letters(columns - 1)}${String(Math.max(many(xmlOf(TABLE_SHEET), "row"), 2))}`;
  return parts.map(({ name, xml }) => ({
    name,
    data: placed(counted(xml)).replaceAll("{table}", table),
  }));
}

/** The parts of the workbook as it is. */
export const WORKBOOK = filled(
  Object.entries(MODEL).map(([name, xml]) => ({ name, xml: numbered(xml, 0) })),
);

const longer = (value: string, { length, again }: Change, spot: Spot) => {
  if (!again) return value + "x".repeat(length);
  const unit = `${/^(f|formula1?|definedName|calculatedColumnFormula)$/.test(spot.name) ? "+" : " "}${value}`;
  return value + unit.repeat(Math.ceil(length / unit.length));
};

/** The workbook with these changes. */
export function changed(change: Change): Buffer {
  const parts = Object.entries(MODEL).map(([part, xml]) => {
    const long = change.long
      .filter((spot) => spot.part === part)
      .sort((a, b) => a.from - b.from);
    // From one place in the model to another, with the long values.
    const between = (from: number, to: number) => {
      let [out, at] = ["", from];
      for (const spot of long) {
        if (spot.from < from || spot.to > to) continue;
        out +=
          xml.slice(at, spot.from) +
          longer(xml.slice(spot.from, spot.to), change, spot);
        at = spot.to;
      }
      return out + xml.slice(at, to);
    };
    /** How many of these elements stand inside one another. */
    const depth = (spots: ReadonlyArray<Spot>): number =>
      Math.max(
        0,
        ...spots.map(
          (spot) =>
            1 +
            depth(
              spots.filter(
                (other) =>
                  other !== spot &&
                  other.from >= spot.from &&
                  other.to <= spot.to,
              ),
            ),
        ),
      );
    // The same with the copies. Of an element inside another one, only the first of the outer ones has many.
    const repeated = (
      from: number,
      to: number,
      spots: ReadonlyArray<Spot>,
    ): string => {
      let [out, at] = ["", from];
      for (const spot of spots) {
        if (spot.from < at) continue;
        const inside = spots.filter(
          (other) =>
            other !== spot && other.from >= spot.from && other.to <= spot.to,
        );
        out += numbered(between(at, spot.from), 0);
        out += repeated(spot.from, spot.to, inside);
        const copy = xml.slice(spot.from, spot.to);
        // Those inside have the first numbers, and no number is there twice.
        const first = change.times * depth(inside);
        for (let n = 1; n < change.times; n++) out += numbered(copy, first + n);
        at = spot.to;
      }
      return out + numbered(between(at, to), 0);
    };
    const spots = change.repeat
      .filter((spot) => spot.part === part)
      .sort((a, b) => a.from - b.from);
    return { name: part, xml: repeated(0, xml.length, spots) };
  });
  return writeZip(filled(parts));
}

/**
 * Shows random new workbooks to real Excel, and to the Open XML SDK when `SDK` names the program in `tests/excel/sdk`:
 * `bun tests/excel/written.ts FOLDER [FIRST [COUNT]]`. They are the workbooks of `tests/written.test.ts`. A line that starts with
 * `BAD` is something that Excel repairs, shows in another way or doesn't show, or that breaks the standard.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";
import { areaOf, made, writeAll } from "../written.ts";
import type { Cell, Expected, Sheet, Style, Table } from "../written.ts";
import { excel } from "./excel.ts";

const [folder, first = "1", count = "40"] = process.argv.slice(2);
if (folder === undefined) throw new Error("Name a folder for the files.");
fs.mkdirSync(folder, { recursive: true });

const all = Array.from({ length: Number(count) }, (_, i) =>
  made(Number(first) + i),
);
const done = await writeAll(
  folder,
  all.map(({ job }) => job),
);
const books = all.flatMap((one, i) => {
  if (done[i]?.refused !== "") return [];
  const file = path.join(folder, `${String(Number(first) + i)}.xlsx`);
  fs.renameSync(path.join(folder, String(i)), file);
  return [{ one, file }];
});
let bad = 0;
const say = (file: string, what: string) => {
  bad++;
  console.log(`BAD ${path.basename(file)}: ${what.slice(0, 600)}`);
};

// ---- The standard

const Said = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Struct({
      file: Schema.String,
      refused: Schema.NullOr(Schema.String),
      errors: Schema.Array(Schema.String),
    }),
  ),
  { onExcessProperty: "error" },
);
const sdk = process.env["SDK"];
if (sdk !== undefined) {
  const list = path.join(folder, "sdk.list");
  fs.writeFileSync(list, books.map(({ file }) => file).join("\n"));
  const lines = (await Bun.$`${sdk} ${list}`.text())
    .split("\n")
    .filter(Boolean);
  if (lines.length !== books.length) throw new Error("The SDK stopped early.");
  for (const line of lines) {
    const { file, refused, errors } = Said(line);
    if (refused !== null) say(file, `the SDK refuses it: ${refused}`);
    for (const error of errors)
      // Excel itself writes 255.7 and more for its widest column.
      if (
        !error.includes("The attribute 'width' has invalid value '255.7109375'")
      )
        say(file, `the SDK says ${error}`);
  }
  console.log(`The SDK looked at ${String(lines.length)} workbooks.`);
}
if (process.env["EXCEL"] === "0") process.exit(bad === 0 ? 0 : 1);

// ---- Excel

const Shown = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Array(
      Schema.Struct({
        cells: Schema.Array(Schema.Array(Schema.String)),
        widths: Schema.Array(Schema.String),
        freeze: Schema.String,
        merges: Schema.Array(Schema.String),
        links: Schema.Array(Schema.String),
      }),
    ),
  ),
  { onExcessProperty: "error" },
);
const quoted = (text: string) => `'${text.replaceAll("'", "''")}'`;
/** How many rows and columns stay in view when the cell `first` is the first one that moves. */
const frozen = (first: string) => {
  const [, letter = "", row = ""] = /^([A-Z]*)(\d*)$/.exec(first) ?? [];
  return {
    rows: Math.max(0, Number(row) - 1),
    columns: Math.max(0, " ABC".indexOf(letter || "A") - 1),
  };
};
/**
 * PowerShell that looks at the cells, columns, areas and links that a workbook has to have. Of frozen rows and columns that are larger
 * than the window, Excel names only as many as it shows.
 */
const look = ({ sheets }: Expected) =>
  `$text = { param($x) if ($x -is [double]) { $x.ToString('R', [Globalization.CultureInfo]::InvariantCulture) } else { [string]$x } }
$out = @(); foreach ($ask in @(${sheets
    .map(
      ({ name, cells, widths, freeze, merges }) =>
        `,@(${quoted(name)}, @(${cells.map(({ row, column }) => quoted(`${String(row + 1)} ${String(column + 1)}`)).join(",")}), ${String(widths.length)}, @(${merges.map(quoted).join(",")}), ${String(frozen(freeze).columns)}, ${String(frozen(freeze).rows)})`,
    )
    .join("\n")})) {
$ws = $wb.Worksheets.Item([string]$ask[0]); [void]$ws.Activate(); $w = $wb.Windows.Item(1)
$cells = @(foreach ($at in $ask[1]) { $p = $at.Split(' '); $c = $ws.Cells.Item([int]$p[0], [int]$p[1]); $v = $c.Value2; $f = $c.Font; $line = @(foreach ($side in 8, 10, 9, 7) { $b = $c.Borders.Item($side); "$($b.LineStyle)/$($b.Weight)" }) -join ' '
,@($(if ($c.HasFormula) { [string]$c.Formula2 } else { '' }), $(if ($v -is [int]) { [string]$c.Text } else { & $text $v }), $(if ($null -eq $v) { 'none' } else { $v.GetType().Name }), [string]$c.NumberFormat, [string]$f.Name, (& $text $f.Size), [string]$f.Bold, [string]$f.Italic, [string]$f.Color, [string]$c.Interior.Color, $line, [string]$c.HorizontalAlignment, [string]$c.VerticalAlignment, [string]$c.WrapText) })
$out += [ordered]@{ cells = $cells; widths = @(for ($i = 1; $i -le $ask[2]; $i++) { & $text $ws.Columns.Item($i).ColumnWidth }); freeze = "$($w.FreezePanes) $(if ($w.SplitRow -gt 0 -and $ask[5] -gt 0 -and $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($ask[5], 1)).Height -gt $w.UsableHeight) { $ask[5] } else { $w.SplitRow }) $(if ($w.SplitColumn -gt 0 -and $ask[4] -gt 0 -and $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item(1, $ask[4])).Width -gt $w.UsableWidth) { $ask[4] } else { $w.SplitColumn })"
merges = @(foreach ($a in $ask[3]) { [string]$ws.Range($a).Cells.Item(1, 1).MergeArea.Address($false, $false) }); links = @(foreach ($h in $ws.Hyperlinks) { "$($h.Range.Address($false, $false))|$($h.Address)|$($h.SubAddress)|$($h.ScreenTip)" }) } }
ConvertTo-Json -Compress -Depth 6 -InputObject $out`;

const color = (hex: string) =>
  String(Number.parseInt((hex.match(/../g) ?? []).toReversed().join(""), 16));
const LINES: Readonly<Record<string, string>> = {
  thin: "1/2",
  medium: "1/-4138",
  thick: "1/4",
  double: "-4119/4",
};
const WAYS: Readonly<Record<string, string>> = {
  left: "-4131",
  center: "-4108",
  right: "-4152",
  top: "-4160",
  bottom: "-4107",
};
const yes = (word: string) => (word === "yes" ? "True" : "False");
/** What Excel has to say about each thing that the style names. */
const looks = (style: Style) =>
  [
    [3, style.format, style.format],
    [4, style.font, style.font],
    [5, style.half_points || "", String(style.half_points / 2)],
    [6, style.bold, yes(style.bold)],
    [7, style.italic, yes(style.italic)],
    [8, style.color, color(style.color)],
    [9, style.fill, color(style.fill)],
    [11, style.horizontal, WAYS[style.horizontal]],
    [12, style.vertical, WAYS[style.vertical]],
    [13, style.wrap, yes(style.wrap)],
  ] as const;
const FIRST_DAY = Date.UTC(1899, 11, 30);
const serial = (text: string) => {
  const [y = 0, m = 0, d = 0, h = 0, min = 0, s = 0, ms = 0] = text
    .split(" ")
    .map(Number);
  const days = (Date.UTC(y, m - 1, d, h, min, s, ms) - FIRST_DAY) / 86_400_000;
  // Excel counts a day in 1900 that never was.
  return days < 61 ? days - 1 : days;
};
/** In a table, Excel shows `[@c]` for `T[[#This Row],[c]]`, and it puts more brackets around some names. */
const plain = (formula: string) =>
  formula
    .replace(/^=/, "")
    .replaceAll(
      /[^=(,&[\]]*\[(?:\[#This Row\],|@)\[((?:'[^]|[^'\]])*)\]\]/g,
      "[@$1]",
    )
    .replaceAll(/\[\[((?:'[^]|[^'\]])*)\]\]/g, "[$1]")
    .replaceAll("'", "");
/** The lines above, on the right, below and on the left of a cell. Two cells share each of them, and Excel shows one line there. */
function hasLines({ cells, styles }: Sheet, cell: Cell, seen: string) {
  const line = LINES[cell.style.line];
  const other = (down: number, right: number) => {
    const [row, column] = [cell.row + down, cell.column + right];
    const at = cells.find((one) => one.row === row && one.column === column);
    return LINES[(at?.style ?? styles[column])?.line ?? ""];
  };
  const others = [other(-1, 0), other(0, 1), other(1, 0), other(0, -1)];
  return (
    line === undefined ||
    seen.split(" ").every((side, i) => side === line || side === others[i])
  );
}
/** What is wrong with a cell, or nothing. In its `own` table, Excel can leave out the name of that. */
function faults(
  sheet: Sheet,
  cell: Cell,
  seen: ReadonlyArray<string>,
  own: Table | undefined,
) {
  const [formula = "", value = "", type = ""] = seen;
  const text = cell.content.slice(1);
  const content = () => {
    switch (cell.content.charAt(0)) {
      case "":
        return type === "none";
      case "'":
        return type === "String" && value === text;
      case "#":
        return type === "Double" && Number(value) === Number(text);
      case "?":
        return (
          type === "Boolean" && value === (text === "1" ? "True" : "False")
        );
      case "!":
        // A narrow column shows it as ###, or as nothing.
        return type === "Int32" && (value === text || /^#*$/.test(value));
      case "@":
        return (
          type === "Double" && Math.abs(Number(value) - serial(text)) < 1e-8
        );
      default:
        return (
          plain(formula) === plain(text) ||
          (own !== undefined &&
            plain(formula) === plain(text.replaceAll(`${own.name}[`, "[")))
        );
    }
  };
  const wrong = content() ? [] : [`${formula} ${value} (${type})`];
  for (const [i, named, want] of looks(cell.style))
    if (named !== "" && seen[i] !== want)
      wrong.push(`${String(seen[i])} instead of ${String(want)}`);
  if (!hasLines(sheet, cell, seen[10] ?? ""))
    wrong.push(`the lines ${String(seen[10])} for ${cell.style.line}`);
  return wrong;
}

const seen = await excel(
  books.map(({ one, file }) => ({ open: file, do: look(one) })),
  { limit: Number(process.env["LIMIT"] ?? 900) },
);
let cells = 0;
for (const [i, { one, file }] of books.entries()) {
  const answer = seen[i];
  if (answer?.load !== "normal" || answer.did === undefined) {
    say(file, `${String(answer?.load)} ${String(answer?.why)}`);
    continue;
  }
  const shown = Shown(answer.did[0]);
  if (
    !Bun.deepEquals(
      answer.sheets?.map(({ name }) => name),
      one.sheets.map(({ name }) => name),
    )
  )
    say(file, "its sheets have other names");
  const tables = (answer.sheets ?? []).flatMap(({ name: sheet, tables }) =>
    tables.map(({ name, area, columns }) => [name, sheet, area, ...columns]),
  );
  const wanted = one.tables.map(({ name, sheet, area, columns }) => [
    name,
    sheet,
    areaOf(area),
    ...columns,
  ]);
  const sorted = (rows: Array<Array<string>>) =>
    rows.map((row) => JSON.stringify(row)).sort();
  if (!Bun.deepEquals(sorted(tables), sorted(wanted)))
    say(
      file,
      `tables ${JSON.stringify(tables)}, not ${JSON.stringify(wanted)}`,
    );
  for (const [k, sheet] of one.sheets.entries()) {
    const now = shown[k];
    if (now === undefined) throw new Error("No answer.");
    const where = `${path.basename(file)} ${sheet.name}`;
    for (const [c, cell] of sheet.cells.entries()) {
      cells++;
      const own = one.tables.find(
        ({ sheet: name, area }) =>
          name === sheet.name &&
          cell.row >= area.top &&
          cell.row <= area.bottom &&
          cell.column >= area.left &&
          cell.column <= area.right,
      );
      const wrong = faults(sheet, cell, now.cells[c] ?? [], own);
      if (wrong.length > 0)
        say(
          file,
          `${where} row ${String(cell.row + 1)} column ${String(cell.column + 1)} ${JSON.stringify(cell.content.slice(0, 60))}: ${wrong.join(", ")}`,
        );
    }
    for (const [c, width] of sheet.widths.entries())
      // The edges of a column take another part of a digit on each screen.
      if (width !== "" && Math.abs(Number(now.widths[c]) - Number(width)) > 0.2)
        say(
          file,
          `${where} column ${String(c + 1)}: ${String(now.widths[c])} wide, not ${width}`,
        );
    const { rows, columns } = frozen(sheet.freeze);
    const freeze = `${rows + columns > 0 ? "True" : "False"} ${String(rows)} ${String(columns)}`;
    if (now.freeze !== freeze)
      say(file, `${where}: ${now.freeze}, not ${freeze}`);
    if (!Bun.deepEquals(now.merges, sheet.merges))
      say(
        file,
        `${where}: ${now.merges.join(" ")}, not ${sheet.merges.join(" ")}`,
      );
    if (now.links.length !== sheet.links.length)
      say(file, `${where}: ${now.links.join(" ")}`);
    for (const { place, address, inside, tip } of sheet.links) {
      const link = now.links.find((text) => text.startsWith(`${place}|`));
      const [, to = "", sub = "", hint = ""] = (link ?? "").split("|");
      // Excel writes some signs of an address in another way, and what stands behind # is a place in it.
      const same =
        address === ""
          ? sub.replaceAll("'", "") === inside.replaceAll("'", "")
          : decodeURIComponent(to + (sub === "" ? "" : `#${sub}`)) === address;
      if (!same || hint !== tip)
        say(
          file,
          `${where} ${place}: ${String(link)}, not ${address}${inside} ${tip}`,
        );
    }
  }
}
console.log(
  `${String(books.length)} workbooks with ${String(cells)} cells, ${String(bad)} bad`,
);
process.exitCode = bad === 0 ? 0 : 1;

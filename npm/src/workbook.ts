/** Workbooks as a program sees them. A sheet goes by its name, and a cell or an area as in Excel, such as `B7` or `A1:C9`. */
import { Schema } from "effect";

const { Array: List, Boolean: Truth, Finite, Literals, String: Words } = Schema;
const { NullOr, Struct, Union, optionalKey: may } = Schema;
const type = Schema.Literal;

// ---- Reading

/** What a cell shows. An error is written as in Excel, such as `#N/A`. */
export const CellValue = Union([
  Finite,
  Words,
  Truth,
  Struct({ type: type("error"), error: Words }),
]);
export type CellValue = typeof CellValue.Type;

export const Cell = Struct({
  /** Such as `B7`. */
  cell: Words,
  /** It isn't there when the cell has only a style. */
  value: may(CellValue),
  /** What the number means when its format shows a date or a time. */
  dated: may(
    Union([
      /** Such as `2026-12-24` or `2026-12-24T18:30:00`. Excel knows no time zones. */
      Struct({ type: type("date"), date: Words }),
      Struct({ type: type("timeOfDay"), milliseconds: Finite }),
      Struct({ type: type("elapsed"), milliseconds: Finite }),
      /** Excel's 29 February 1900, a day that never was. */
      Struct({ type: type("leapDay1900") }),
    ]),
  ),
  /** As Excel shows it, without the `=`. */
  formula: may(Words),
  /** The cells that the formula fills, when they are more than its own. */
  fills: may(
    Union([
      Struct({ type: type("spill"), area: Words }),
      Struct({ type: type("fixed"), area: Words }),
      Struct({ type: type("whatIf"), area: Words }),
    ]),
  ),
  /** The number format in Excel's code. It isn't there for `General`. */
  format: may(Words),
});
export type Cell = typeof Cell.Type;

export const Table = Struct({
  name: Words,
  sheet: Words,
  area: Words,
  /** The rows between the headers and the totals, unless it has none. */
  data: may(Words),
  hasHeader: Truth,
  hasTotals: Truth,
  columns: List(Words),
});
export type Table = typeof Table.Type;

export const Workbook = Struct({
  /** The day from which Excel counts the dates of the file. */
  dateSystem: Literals(["from1900", "from1904"]),
  sheets: List(
    Struct({
      name: Words,
      visible: Literals(["shown", "hidden", "veryHidden"]),
    }),
  ),
  /** The sheets that hold only a chart, a dialog or old macros. */
  otherSheets: List(Words),
  names: List(
    Struct({
      name: Words,
      /** The sheet that it belongs to. Without one, it holds everywhere. */
      sheet: may(Words),
      formula: Words,
      isHidden: Truth,
    }),
  ),
  tables: List(Table),
  /** Why the tables can't be read. The cells can be read all the same. */
  tablesRefused: may(
    Struct({ code: Words, part: Words, at: Finite, message: Words }),
  ),
});
export type Workbook = typeof Workbook.Type;

// ---- Changing

/** What a cell gets. A string is always a text, also `"12"` or `"=A1"`. */
export const CellInput = Union([
  CellValue,
  /** Such as `2026-12-24` or `2026-12-24T18:30:00.125`, without a time zone. */
  Struct({ type: type("date"), date: Words }),
  Struct({
    type: type("formula"),
    /** In English and with commas, such as `SUM(A1:A3)`. */
    formula: Words,
    /** What programs show that don't calculate. Excel calculates it again. */
    result: may(CellValue),
    /** Whether it may fill the cells beside and below it, as `SORT(A2:A9)` does. */
    fills: may(Truth),
  }),
]);
export type CellInput = typeof CellInput.Type;

/** The cells of a row from the left. `null` leaves one blank. */
export const Row = List(NullOr(CellInput));
export type Row = typeof Row.Type;

const Line = Literals(["none", "thin", "medium", "thick", "double"]);

/** How a cell looks. What isn't named stays as it is, or is as Excel has it in a new workbook. A colour is written as `#0f716d`. */
export const Style = Struct({
  /** The number format in Excel's code, such as `#,##0.00`. */
  format: may(Words),
  bold: may(Truth),
  italic: may(Truth),
  /** In points, also half ones. */
  size: may(Finite),
  font: may(Words),
  color: may(Words),
  fill: may(Words),
  top: may(Line),
  right: may(Line),
  bottom: may(Line),
  left: may(Line),
  horizontal: may(Literals(["left", "center", "right"])),
  vertical: may(Literals(["top", "center", "bottom"])),
  wrap: may(Truth),
});
export type Style = typeof Style.Type;

/** One change of a workbook. */
export const WorkbookChange = Union([
  /** The cell keeps its style, and a date gets a format that shows it. */
  Struct({ type: type("put"), sheet: Words, cell: Words, value: CellInput }),
  Struct({ type: type("clear"), sheet: Words, cell: Words }),
  Struct({ type: type("restyle"), sheet: Words, cell: Words, style: Style }),
  /** New rows below a table, which makes it longer. */
  Struct({ type: type("append"), table: Words, rows: List(Row) }),
  Struct({ type: type("addSheet"), name: Words }),
]);
export type WorkbookChange = typeof WorkbookChange.Type;

/** Another name for a column of a table, in its header and in every formula. */
export const ColumnRename = Struct({
  table: Words,
  column: Words,
  name: Words,
});
export type ColumnRename = typeof ColumnRename.Type;

// ---- Writing

/** Styles for the cells of rows by their names in `styles`: one name for all, or one for each cell and `null` for none. */
const styled = {
  style: may(Words),
  styles: may(List(NullOr(Words))),
};

/** One step of writing a new workbook. The rows of a sheet come from the top to the bottom. */
export const WorkbookStep = Union([
  Struct({
    type: type("addSheet"),
    name: Words,
    /** From the left. A width counts digits, as in Excel. */
    columns: may(List(Struct({ width: may(Finite), style: may(Words) }))),
    /** The first cell that moves when somebody scrolls, so `A2` keeps the first row in sight. */
    freeze: may(Words),
  }),
  /** Rows below what the sheet has so far. */
  Struct({
    type: type("addRows"),
    sheet: Words,
    rows: List(Row),
    ...styled,
  }),
  Struct({
    type: type("put"),
    sheet: Words,
    cell: Words,
    value: may(CellInput),
    style: may(Words),
  }),
  /** A table whose headers start at `cell`. `append` gives it rows. */
  Struct({
    type: type("addTable"),
    sheet: Words,
    cell: Words,
    name: Words,
    columns: List(Words),
  }),
  Struct({
    type: type("append"),
    table: Words,
    rows: List(Row),
    ...styled,
  }),
  Struct({ type: type("merge"), sheet: Words, area: Words }),
  Struct({
    type: type("link"),
    sheet: Words,
    cell: Words,
    to: Union([
      Struct({ type: type("address"), address: Words }),
      Struct({ type: type("cell"), sheet: Words, cell: Words }),
    ]),
    /** What Excel shows when the pointer rests on it. */
    tip: may(Words),
  }),
]);
export type WorkbookStep = typeof WorkbookStep.Type;

export const ChangedWorkbook = Struct({
  file: Schema.instanceOf(Uint8Array<ArrayBuffer>),
  /** The parts that aren't as they were, such as `xl/worksheets/sheet1.xml`. */
  changedParts: List(Words),
});
export type ChangedWorkbook = typeof ChangedWorkbook.Type;

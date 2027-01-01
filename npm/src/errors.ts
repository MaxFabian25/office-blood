/** Every way in which a call can fail, as errors that `Effect.catchTag` tells apart. */
import { Schema } from "effect";

/** Why a PowerPoint file can't be read. */
export const DeckFileCode = Schema.Literals([
  "NOT_A_DECK",
  "ENCRYPTED",
  "OLD_FORMAT",
  "DAMAGED_ZIP",
  "DAMAGED_XML",
  "DOCTYPE",
  "ENCODING",
  "MISSING_PART",
  "BAD_TARGET",
  "SLIDE_TWICE",
  "TOO_LARGE",
]);
export type DeckFileCode = typeof DeckFileCode.Type;

/** Why a change can't be made to a deck that is fine. */
export const DeckChangeCode = Schema.Literals([
  "OTHER_DECK",
  "GONE",
  "NOT_TEXT",
  "NOT_A_PICTURE",
  "NOT_A_TABLE",
  "UNKNOWN_PICTURE",
  "BAD_TEXT",
  "ONLY_READ",
  "OUT_OF_RANGE",
  "INSIDE_MERGE",
  "WRONG_PLACE",
  "USED_ELSEWHERE",
  "SIGNED",
  "NOT_A_CHART",
  "SERIES_LENGTH",
  "CHART_WORKBOOK",
  "ROW_LENGTH",
  "OTHER_FORM",
]);
export type DeckChangeCode = typeof DeckChangeCode.Type;

/** Why an Excel file can't be read, or doesn't have what a call asks for. */
export const WorkbookFileCode = Schema.Literals([
  "NOT_A_WORKBOOK",
  "ENCRYPTED",
  "OLD_FORMAT",
  "DAMAGED_ZIP",
  "DAMAGED_XML",
  "DOCTYPE",
  "ENCODING",
  "MISSING_PART",
  "BAD_VALUE",
  "CELL_ORDER",
  "TOO_LARGE",
  "ZIP64",
  "NO_SHEET",
  "NO_TABLE",
  "OTHER_WORKBOOK",
]);
export type WorkbookFileCode = typeof WorkbookFileCode.Type;

/** Why a change can't be made to a workbook that is fine. */
export const WorkbookChangeCode = Schema.Literals([
  "SHEET_EXISTS",
  "BAD_NAME",
  "TABLE_EXISTS",
  "NO_TABLE",
  "TEXT_TOO_LONG",
  "DATE_OUT_OF_RANGE",
  "FORMULA_TOO_LONG",
  "BAD_FORMULA",
  "BAD_STYLE",
  "TOO_MANY_STYLES",
  "BAD_LAYOUT",
  "BAD_LINK",
  "TWICE",
  "OUT_OF_ORDER",
  "OVERLAPS",
  "FILLED_BY_FORMULA",
  "INSIDE_MERGE",
  "IN_PIVOT_TABLE",
  "TABLE_HEADER",
  "TABLE_TOTALS",
  "NO_COLUMN",
  "BAD_HEADER",
  "TOO_MANY_VALUES",
  "NO_ROOM",
  "PROTECTED",
  "SIGNED",
  "SHARED_SHEET",
  "OTHER_WORKBOOK",
]);
export type WorkbookChangeCode = typeof WorkbookChangeCode.Type;

const inFile = {
  /** The part that it is about, such as `xl/worksheets/sheet1.xml`, or `""` for the file as a whole. */
  part: Schema.String,
  /** The byte in the unpacked part or, without a part, in the file. */
  at: Schema.Finite,
  /** The sentence for a person: what is wrong, where, and what to do about it where something can be done. */
  message: Schema.String,
};
/** The place of the change in the list of the call, counted from 0. It isn't there when the refusal came before the first change or behind the last one, where some rules are checked for all of them. */
const change = Schema.optionalKey(Schema.Finite);

/** The deck can't be read. */
export class DeckFileRefusal extends Schema.TaggedError<
  DeckFileRefusal,
  { readonly brand: unique symbol }
>()("DeckFileRefusal", { code: DeckFileCode, ...inFile, change }) {}

/** The deck is fine, but this can't be done to it, and the call changed nothing. */
export class DeckChangeRefusal extends Schema.TaggedError<
  DeckChangeRefusal,
  { readonly brand: unique symbol }
>()("DeckChangeRefusal", {
  code: DeckChangeCode,
  /** The number of the slide as PowerPoint shows it. */
  slide: Schema.optionalKey(Schema.Finite),
  /** The name of the shape, or `""`. */
  shape: Schema.String,
  message: Schema.String,
  change,
}) {}

/** The workbook can't be read, or doesn't have the sheet or table that a call asks for. */
export class WorkbookFileRefusal extends Schema.TaggedError<
  WorkbookFileRefusal,
  { readonly brand: unique symbol }
>()("WorkbookFileRefusal", { code: WorkbookFileCode, ...inFile, change }) {}

/** The workbook is fine, but this can't be done to it, and the call changed nothing. */
export class WorkbookChangeRefusal extends Schema.TaggedError<
  WorkbookChangeRefusal,
  { readonly brand: unique symbol }
>()("WorkbookChangeRefusal", {
  code: WorkbookChangeCode,
  /** The name of the sheet, or `""` when it is about the workbook. */
  sheet: Schema.String,
  /** Such as `B7`. */
  cell: Schema.optionalKey(Schema.String),
  message: Schema.String,
  change,
}) {}

/** The call asks for something that can't be, such as a cell `7B` or a length of `NaN` points. It changed nothing. */
export class RequestRefusal extends Schema.TaggedError<
  RequestRefusal,
  { readonly brand: unique symbol }
>()("RequestRefusal", { message: Schema.String, change }) {}

/** The module couldn't be loaded, or it stopped in the middle of a call, for example because the host gave it no more memory. */
export class KernelFailure extends Schema.TaggedError<
  KernelFailure,
  { readonly brand: unique symbol }
>()("KernelFailure", {
  message: Schema.String,
  cause: Schema.optionalKey(Schema.Defect()),
}) {}

/** What a call for a deck fails with. */
export type DeckError =
  DeckFileRefusal | DeckChangeRefusal | RequestRefusal | KernelFailure;
/** What a call for a workbook fails with. */
export type WorkbookError =
  WorkbookFileRefusal | WorkbookChangeRefusal | RequestRefusal | KernelFailure;

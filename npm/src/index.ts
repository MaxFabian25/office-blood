/** Reads, changes and writes PowerPoint and Excel files, in every host of WebAssembly. */
export * from "./deck.ts";
export * from "./errors.ts";
export { Office } from "./office.ts";
export type {
  ChangeDeckOptions,
  ChangeWorkbookOptions,
  Decks,
  DeckOptions,
  Limits,
  OfficeOptions,
  Pictures,
  WriteWorkbookOptions,
} from "./office.ts";
export {
  Cell,
  CellInput,
  CellValue,
  ChangedWorkbook,
  ColumnRename,
  Row,
  Style,
  Table,
  Workbook,
  WorkbookChange,
  WorkbookStep,
} from "./workbook.ts";

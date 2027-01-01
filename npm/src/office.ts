/** The service that reads, changes and writes PowerPoint and Excel files. */
import { Context, Effect, Layer, Schema } from "effect";
import { Deck, LeftBehind } from "./deck.ts";
import type { ChangedDeck, DeckChange, DeckLook } from "./deck.ts";
import {
  DeckChangeRefusal,
  DeckFileRefusal,
  RequestRefusal,
  WorkbookChangeRefusal,
  WorkbookFileRefusal,
} from "./errors.ts";
import type { DeckError, KernelFailure, WorkbookError } from "./errors.ts";
import * as Kernel from "./kernel.ts";
import { Cell, Workbook } from "./workbook.ts";
import type {
  ChangedWorkbook,
  ColumnRename,
  Style,
  WorkbookChange,
  WorkbookStep,
} from "./workbook.ts";

/** Pictures by the names that the changes of a call give them, as PNG, JPEG, GIF or SVG. */
export type Pictures = Readonly<Record<string, Uint8Array>>;

/** Other decks that `takeSlides` takes slides from, by the names that it uses. */
export type Decks = Readonly<Record<string, Uint8Array>>;

export interface DeckOptions {
  readonly pictures?: Pictures;
  /** Together with the file that changes, they may have as many bytes as one file. */
  readonly decks?: Decks;
}

export interface ChangeDeckOptions extends DeckOptions {
  /** Whether a template stays one. Without this, it becomes a presentation. */
  readonly keepsTemplate?: boolean;
}

export interface ChangeWorkbookOptions {
  /** Whether Excel calculates every formula again when it opens the file. It does unless this is `false`. */
  readonly recalculates?: boolean;
  /** Whether protected cells are changed too. */
  readonly evenIfProtected?: boolean;
}

export interface WriteWorkbookOptions {
  /** The styles that the steps name. */
  readonly styles?: Readonly<Record<string, Style>>;
  /** `stored` packs nothing, for a small workbook that goes into another packed file. */
  readonly packing?: "deflated" | "stored";
}

/** What a file may cost at most. Whatever isn't named is as in `base`. */
export interface Limits {
  /**
   * `worker` is for a host with 128 MB such as a Cloudflare Worker, and takes files up to 16 MB. The module, the old file and
   * the new one then stay below 116 MB together.
   */
  readonly base?: "usual" | "worker";
  /** The limits for the archive and its parts. */
  readonly package?: {
    readonly fileBytes?: number;
    readonly partBytes?: number;
    readonly wholeBytes?: number;
    readonly allBytes?: number;
    readonly xmlBytes?: number;
    readonly relationBytes?: number;
    readonly listBytes?: number;
    readonly relations?: number;
    readonly tokenBytes?: number;
    readonly parts?: number;
    readonly depth?: number;
    readonly elements?: number;
    readonly copiedBytes?: number;
  };
  /** Workbooks: the cells of one sheet. */
  readonly cells?: number;
  /** Workbooks: the bytes that are kept beside the file. */
  readonly memory?: number;
  /** Workbooks: the steps that are done again and again. */
  readonly work?: number;
  /** Decks: the XML of all parts, and the lists of relations among it. */
  readonly xmlBytes?: number;
  readonly relationBytes?: number;
  /** Decks: the elements that one call reads. */
  readonly elements?: number;
  /** Decks: the names, categories and values of one chart. */
  readonly chartCells?: number;
  /** Decks: the bytes that one call writes or repeats. */
  readonly repeated?: number;
  /** The bytes of one answer, its JSON and its pictures together: 256 MB, or 8 MB with `worker`. A file that the call made doesn't count. */
  readonly answerBytes?: number;
}

export interface OfficeOptions {
  /**
   * The `office.wasm` of this package, compiled or as its bytes. A Cloudflare Worker can't compile bytes and imports the
   * file as a module.
   */
  readonly module: WebAssembly.Module | BufferSource;
  readonly limits?: Limits;
}

export class Office extends Context.Service<
  Office,
  {
    /** Every slide with its shapes, texts, charts and notes, and the layouts. */
    readonly readDeck: (file: Uint8Array) => Effect.Effect<Deck, DeckError>;
    /** The bytes of pictures, by the IDs that `readDeck` gives. */
    readonly readPictures: (
      file: Uint8Array,
      ids: ReadonlyArray<string>,
    ) => Effect.Effect<ReadonlyArray<Uint8Array<ArrayBuffer>>, DeckError>;
    /** Makes all changes, or none when one is refused. What they don't touch stays byte for byte. */
    readonly changeDeck: (
      file: Uint8Array,
      changes: ReadonlyArray<DeckChange>,
      options?: ChangeDeckOptions,
    ) => Effect.Effect<ChangedDeck, DeckError>;
    /** Starts a deck without a template, and makes the changes in it. */
    readonly makeDeck: (
      look: DeckLook,
      changes: ReadonlyArray<DeckChange>,
      options?: DeckOptions,
    ) => Effect.Effect<ChangedDeck, DeckError>;
    /** The sheets, names and tables. `readCells` gives what is in a sheet. */
    readonly readWorkbook: (
      file: Uint8Array,
    ) => Effect.Effect<Workbook, WorkbookError>;
    /** The cells of a sheet that hold something or have a style, or those of them in an area such as `A1:C9`. */
    readonly readCells: (
      file: Uint8Array,
      sheet: string,
      area?: string,
    ) => Effect.Effect<ReadonlyArray<Cell>, WorkbookError>;
    /** Makes all changes, or none when one is refused. What they don't touch stays byte for byte. */
    readonly changeWorkbook: (
      file: Uint8Array,
      changes: ReadonlyArray<WorkbookChange>,
      options?: ChangeWorkbookOptions,
    ) => Effect.Effect<ChangedWorkbook, WorkbookError>;
    /** Gives columns of tables other names, in their headers and in every formula. */
    readonly renameColumns: (
      file: Uint8Array,
      names: ReadonlyArray<ColumnRename>,
      options?: ChangeWorkbookOptions,
    ) => Effect.Effect<ChangedWorkbook, WorkbookError>;
    /** Writes a new workbook. */
    readonly writeWorkbook: (
      steps: ReadonlyArray<WorkbookStep>,
      options?: WriteWorkbookOptions,
    ) => Effect.Effect<Uint8Array<ArrayBuffer>, WorkbookError>;
  }
>()("office-blood/office") {
  /** The service with a module that the host has. `office-blood/node` finds the file by itself. */
  static readonly layer = (
    options: OfficeOptions,
  ): Layer.Layer<Office, KernelFailure> =>
    Layer.effect(
      Office,
      Effect.map(Kernel.load(options.module), (module) =>
        make(module, options.limits ?? {}),
      ),
    );
}

// ---- Replies

const deckRefusal = Schema.Union([
  DeckFileRefusal,
  DeckChangeRefusal,
  RequestRefusal,
]);
const workbookRefusal = Schema.Union([
  WorkbookFileRefusal,
  WorkbookChangeRefusal,
  RequestRefusal,
]);

/** Reads the reply to one kind of call, which is an answer or a refusal. */
const replyOf = <A, E>(
  answer: Schema.Decoder<A>,
  refusal: Schema.Decoder<E>,
) => {
  const decode = Schema.decodeUnknownEffect(
    Schema.fromJsonString(Schema.Union([answer, refusal])),
    { onExcessProperty: "error" },
  );
  const isRefusal = Schema.is(refusal);
  return Effect.fnUntraced(function* (text: string) {
    const reply = yield* decode(text).pipe(
      Effect.mapError(Kernel.stopped("The module's reply can't be read")),
    );
    return isRefusal(reply) ? yield* Effect.fail(reply) : reply;
  });
};

const file = Schema.Struct({
  type: Schema.Literal("file"),
  changedParts: Schema.Array(Schema.String),
  filled: Schema.Array(Schema.Finite),
  left: Schema.Array(LeftBehind),
});
const REPLY = {
  deck: replyOf(
    Schema.Struct({ type: Schema.Literal("deck"), ...Deck.fields }),
    deckRefusal,
  ),
  pictures: replyOf(
    Schema.Struct({
      type: Schema.Literal("pictures"),
      sizes: Schema.Array(Schema.Finite),
    }),
    deckRefusal,
  ),
  deckFile: replyOf(file, deckRefusal),
  workbook: replyOf(
    Schema.Struct({ type: Schema.Literal("workbook"), workbook: Workbook }),
    workbookRefusal,
  ),
  cells: replyOf(
    Schema.Struct({
      type: Schema.Literal("cells"),
      cells: Schema.Array(Cell),
    }),
    workbookRefusal,
  ),
  workbookFile: replyOf(file, workbookRefusal),
};

// ---- Calls

/** The JSON of a request. Refuses what `JSON.stringify` would write as something else without a word, such as `NaN` as `null`. */
const written = (request: object) =>
  Effect.try({
    try: () =>
      JSON.stringify(request, function (this: unknown, key, value: unknown) {
        const before: unknown = Reflect.get(Object(this), key);
        if (
          (typeof value === "number" && !Number.isFinite(value)) ||
          // Half of a sign such as 😀.
          (typeof value === "string" && !value.isWellFormed()) ||
          (value === undefined && Array.isArray(this)) ||
          before instanceof Date
        )
          throw new TypeError(
            `"${key}" is ${String(before)}, and a call can't hold that.`,
          );
        return value;
      }),
    catch: (cause) =>
      new RequestRefusal({
        message: cause instanceof Error ? cause.message : String(cause),
      }),
  });

type Call = { readonly type: string } & Readonly<Record<string, unknown>>;

function make(
  module: WebAssembly.Module,
  limits: Limits,
): Context.Service.Shape<typeof Office> {
  const ask = Effect.fnUntraced(function* <A, E>(
    call: Call,
    files: ReadonlyArray<Uint8Array>,
    read: (text: string) => Effect.Effect<A, E>,
  ) {
    const request = yield* written({ version: 1, limits, call });
    const { text, bytes } = yield* Kernel.call(module, request, files);
    return { answer: yield* read(text), bytes };
  });
  const deckChanged = Effect.fnUntraced(function* (
    call: Call,
    files: ReadonlyArray<Uint8Array>,
    pictures: Pictures = {},
    decks: Decks = {},
  ) {
    const { answer, bytes } = yield* ask(
      {
        ...call,
        pictures: Object.keys(pictures),
        decks: Object.keys(decks),
      },
      [...files, ...Object.values(pictures), ...Object.values(decks)],
      REPLY.deckFile,
    );
    const { changedParts, filled, left } = answer;
    return { file: bytes, changedParts, filled, left };
  });
  const workbookChanged = Effect.fnUntraced(function* (
    call: Call,
    files: ReadonlyArray<Uint8Array>,
  ) {
    const { answer, bytes } = yield* ask(call, files, REPLY.workbookFile);
    return { file: bytes, changedParts: answer.changedParts };
  });
  return {
    readDeck: Effect.fn("Office.readDeck")(function* (file) {
      const { answer } = yield* ask({ type: "readDeck" }, [file], REPLY.deck);
      return { slides: answer.slides, layouts: answer.layouts };
    }),
    readPictures: Effect.fn("Office.readPictures")(function* (file, ids) {
      const { answer, bytes } = yield* ask(
        { type: "readPictures", ids },
        [file],
        REPLY.pictures,
      );
      let from = 0;
      return answer.sizes.map((size) => bytes.slice(from, (from += size)));
    }),
    changeDeck: Effect.fn("Office.changeDeck")(
      (file, changes, { pictures, decks, ...options } = {}) =>
        deckChanged(
          { type: "changeDeck", changes, ...options },
          [file],
          pictures,
          decks,
        ),
    ),
    makeDeck: Effect.fn("Office.makeDeck")(
      (look, changes, { pictures, decks } = {}) =>
        deckChanged({ type: "makeDeck", look, changes }, [], pictures, decks),
    ),
    readWorkbook: Effect.fn("Office.readWorkbook")(function* (file) {
      const { answer } = yield* ask(
        { type: "readWorkbook" },
        [file],
        REPLY.workbook,
      );
      return answer.workbook;
    }),
    readCells: Effect.fn("Office.readCells")(function* (file, sheet, area) {
      const { answer } = yield* ask(
        { type: "readCells", sheet, area },
        [file],
        REPLY.cells,
      );
      return answer.cells;
    }),
    changeWorkbook: Effect.fn("Office.changeWorkbook")(
      (file, changes, options = {}) =>
        workbookChanged({ type: "changeWorkbook", changes, ...options }, [
          file,
        ]),
    ),
    renameColumns: Effect.fn("Office.renameColumns")(
      (file, names, options = {}) =>
        workbookChanged({ type: "renameColumns", names, ...options }, [file]),
    ),
    writeWorkbook: Effect.fn("Office.writeWorkbook")(function* (
      steps,
      { styles = {}, ...options } = {},
    ) {
      const named = Object.entries(styles).map(([name, style]) => ({
        name,
        style,
      }));
      const { file } = yield* workbookChanged(
        { type: "writeWorkbook", styles: named, steps, ...options },
        [],
      );
      return file;
    }),
  };
}

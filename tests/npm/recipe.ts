/** The same calls of the npm package for every host. The bytes and answers that come out have to be the same everywhere. */
import { Effect } from "effect";
import type { Layer } from "effect";
import { Office } from "office-blood";
import type {
  DeckChange,
  DeckError,
  DeckLook,
  NewText,
  WorkbookChange,
  WorkbookError,
  WorkbookStep,
} from "office-blood";

/** One pixel, the picture of `checks/src/pptx.blood`. */
export const PIXEL = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==",
  ),
  (letter) => letter.charCodeAt(0),
);

export const LOOK: DeckLook = {
  name: "Checks",
  width: 960,
  height: 540,
  titleFont: "Georgia",
  bodyFont: "Arial",
  layouts: [
    {
      name: "Report",
      places: [
        { kind: "title", area: { x: 36, y: 24, width: 888, height: 48 } },
        { kind: "body", area: { x: 36, y: 96, width: 400, height: 200 } },
      ],
    },
  ],
  colors: {
    text1: "#182833",
    background1: "#ffffff",
    text2: "#33434e",
    background2: "#e1ebeb",
    link: "#24549a",
    followedLink: "#733f87",
    accents: ["#0f716d", "#da8241", "#336b92", "#7d487d", "#748427", "#a23f45"],
  },
  about: {
    title: "Checks & <more>",
    creator: "office-blood",
    program: "office-blood",
    time: "2026-12-24T12:00:00Z",
  },
};

/** What `new_deck` in `checks/src/recipe.blood` does, so its bytes have the same SHA-256. */
export const NEW_DECK: ReadonlyArray<DeckChange> = [
  {
    type: "addSlide",
    as: "slide",
    slide: {
      layout: { name: "Report" },
      fills: [
        { place: { kind: "title" }, text: "Q1 & Q2" },
        { place: { kind: "body" }, text: "blåbær" },
      ],
      shapes: [
        {
          name: "Chart",
          description: "Sales by quarter",
          area: { x: 460, y: 96, width: 440, height: 320 },
          holds: {
            type: "chart",
            chart: {
              kind: "columns",
              data: {
                categories: ["Q1", "Q2"],
                series: [
                  { name: "North", values: [12, 18], fill: "accent1" },
                  { name: "South", values: [9, 14], fill: "accent2" },
                ],
              },
              format: "0",
              hasLabels: true,
              legend: "below",
              size: 11,
              scale: { min: 0 },
              color: "#182833",
              font: "Arial",
              gridlines: "#d6dee2",
            },
          },
        },
        {
          name: "Mark",
          description: { type: "decorative" },
          area: { x: 36, y: 320, width: 48, height: 48 },
          holds: { type: "picture", picture: { named: "mark" } },
        },
      ],
      notes: "Speaker notes",
    },
  },
  {
    type: "startSection",
    slide: { named: "slide" },
    name: "Summary",
    id: "00000000-0000-4000-8000-000000000000",
  },
  { type: "copySlide", slide: { named: "slide" }, as: "copy" },
  {
    type: "setChart",
    shape: { slide: { named: "copy" }, name: "Chart" },
    data: {
      categories: ["Q1", "Q2", "Q3"],
      series: [
        { name: "North", values: [15, 21, 24] },
        { name: "South", values: [10, 16, 19] },
      ],
    },
  },
];

/** What `written` in `checks/src/recipe.blood` does. */
export const NEW_WORKBOOK: ReadonlyArray<WorkbookStep> = [
  {
    type: "addSheet",
    name: "Orders",
    columns: [{ width: 20 }, {}, { width: 9, style: "number" }],
    freeze: "A2",
  },
  { type: "addSheet", name: "It's blåbær" },
  {
    type: "addRows",
    sheet: "Orders",
    rows: [["City", "Day", "Price"]],
    style: "head",
  },
  { type: "merge", sheet: "Orders", area: "A3:B4" },
  {
    type: "addRows",
    sheet: "Orders",
    rows: [["Oslo", { type: "date", date: "2026-12-24T18:30" }, 0.1]],
  },
  {
    type: "addRows",
    sheet: "Orders",
    rows: [["Oslo", null, { type: "formula", formula: "SUM(C2:C3)" }]],
    styles: [null, "number"],
  },
  {
    type: "put",
    sheet: "Orders",
    cell: "E3",
    value: { type: "formula", formula: "SORT(A2:A3)", fills: true },
  },
  {
    type: "addTable",
    sheet: "It's blåbær",
    cell: "B2",
    name: "Prices",
    columns: ["'Item", "Price"],
  },
  { type: "append", table: "Prices", rows: [[" a <b> & _x0041_", 1e300]] },
  {
    type: "append",
    table: "Prices",
    rows: [[true, { type: "error", error: "#N/A" }]],
    style: "number",
  },
  {
    type: "link",
    sheet: "Orders",
    cell: "A2",
    to: { type: "address", address: "https://example.com/?a=1&b=2" },
    tip: "A tip",
  },
  {
    type: "link",
    sheet: "Orders",
    cell: "A3",
    to: { type: "cell", sheet: "It's blåbær", cell: "C3" },
  },
  {
    type: "put",
    sheet: "It's blåbær",
    cell: "A7",
    value: { type: "formula", formula: "SUM(Prices[Price])" },
    style: "head",
  },
];
export const STYLES = {
  head: { bold: true, fill: "#ddebf7", horizontal: "center" },
  number: {
    format: '#,##0.00 "kr"',
    font: "Georgia",
    size: 13.5,
    italic: true,
    color: "#1f4e79",
    top: "thin",
    right: "thin",
    bottom: "thin",
    left: "thin",
    vertical: "top",
    wrap: true,
  },
} as const;

const LONG: NewText = {
  paragraphs: [
    {
      pieces: [
        "plain ",
        {
          type: "run",
          text: "bold 😀",
          look: {
            bold: true,
            italic: false,
            size: 10.5,
            color: "#ff0000",
            kerning: 0,
            language: "da-DK",
            link: { type: "slide", slide: { number: 1 } },
          },
        },
        { type: "break" },
        { type: "slideNumber" },
      ],
      align: "center",
      level: 2,
      bullet: { sign: "–" },
      left: 20,
      firstLine: -10,
      lineSpacing: { type: "lines", percent: 90 },
      before: { type: "exact", points: 4 },
    },
    { pieces: [], bullet: "numbers" },
  ],
  frame: { anchor: "middle", left: 1, wraps: false, fit: { type: "grow" } },
};

const EDITS: ReadonlyArray<DeckChange> = [
  { type: "fill", word: "blåbær", text: "lingon & co" },
  { type: "fill", slide: { number: 1 }, word: "nowhere", text: "" },
  {
    type: "addShape",
    slide: { number: 1 },
    as: "box",
    shape: {
      name: "Box",
      description: "A box",
      area: { x: 10, y: 20, width: 300, height: 40 },
      holds: {
        type: "preset",
        preset: "roundedRectangle",
        fill: "accent2",
        line: { color: "#102030", width: 1.5, dash: "dot" },
        text: LONG,
      },
      angle: 30,
      tags: [{ name: "SOURCE", value: "a & b" }],
    },
  },
  { type: "setText", shape: { named: "box" }, text: "first\nsecond" },
  { type: "setParagraphs", shape: { named: "box" }, text: LONG },
  {
    type: "addShape",
    slide: { number: 1 },
    as: "grid",
    shape: {
      name: "Grid",
      description: { type: "itself" },
      area: { x: 10, y: 400, width: 300, height: 60 },
      holds: {
        type: "table",
        columns: [{ width: 100 }, { width: 200 }],
        rows: [
          { height: 30, cells: ["a", { text: LONG, fill: "#eeeeee" }] },
          { height: 30, cells: ["c", "d"] },
        ],
        hasHeader: true,
      },
    },
  },
  {
    type: "setCell",
    table: { named: "grid" },
    row: 1,
    column: 1,
    text: "changed",
  },
  {
    type: "setPicture",
    shape: { slide: { number: 1 }, name: "Mark" },
    picture: { named: "drawing" },
  },
  {
    type: "addShape",
    slide: { number: 1 },
    shape: {
      name: "Together",
      description: "Two forms",
      area: { x: 700, y: 430, width: 100, height: 50 },
      holds: {
        type: "group",
        shapes: [
          {
            name: "Line",
            description: { type: "decorative" },
            area: { x: 700, y: 430, width: 100, height: 0 },
            holds: { type: "line", line: { color: "accent1", width: 2 } },
          },
          {
            name: "Words",
            description: { type: "itself" },
            area: { x: 700, y: 440, width: 100, height: 40 },
            holds: { type: "text", text: "in a group" },
          },
        ],
      },
    },
  },
  {
    type: "removeShape",
    shape: { slide: { number: 2 }, name: "Mark" },
  },
  { type: "setNotes", slide: { number: 2 }, text: "Other notes" },
  { type: "setTransition", slide: { number: 2 }, transition: "morph" },
  { type: "copySlide", slide: { number: 2 }, as: "third" },
  { type: "deleteSlide", slide: { number: 2 } },
  { type: "moveSlide", slide: { named: "third" }, to: 1 },
];
const DRAWING = new TextEncoder().encode(
  '<svg xmlns="http://www.w3.org/2000/svg" width="4" height="2"/>',
);

const PUTS: ReadonlyArray<WorkbookChange> = [
  { type: "put", sheet: "Orders", cell: "C2", value: 1 / 3 },
  {
    type: "put",
    sheet: "Orders",
    cell: "D9",
    value: {
      type: "formula",
      formula: "1/0",
      result: { type: "error", error: "#DIV/0!" },
    },
  },
  {
    type: "put",
    sheet: "Orders",
    cell: "D10",
    value: { type: "date", date: "1999-12-31T23:59:59.999" },
  },
  { type: "clear", sheet: "Orders", cell: "A1" },
  { type: "restyle", sheet: "Orders", cell: "B1", style: { bold: false } },
  { type: "append", table: "Prices", rows: [["Fig", 4.5], [null]] },
  { type: "addSheet", name: "More" },
  { type: "put", sheet: "More", cell: "XFD1048576", value: "the last cell" },
];

const sha256 = async (bytes: Uint8Array<ArrayBuffer>) =>
  Array.from(
    new Uint8Array(await crypto.subtle.digest("SHA-256", bytes)),
    (byte) => byte.toString(16).padStart(2, "0"),
  ).join("");

/** What each call gave, as the SHA-256 of a file or as JSON. A refusal is there with its fields. */
export const recipe = Effect.gen(function* () {
  const office = yield* Office;
  const out: Record<string, string> = {};
  const file = (name: string, bytes: Uint8Array<ArrayBuffer>) =>
    Effect.promise(async () => {
      out[name] = await sha256(bytes);
    });
  const said = (name: string, answer: unknown) => {
    out[name] = JSON.stringify(answer);
  };
  const deck = yield* office.makeDeck(LOOK, NEW_DECK, {
    pictures: { mark: PIXEL },
  });
  yield* file("new deck", deck.file);
  const read = yield* office.readDeck(deck.file);
  said("read deck", read);
  const edited = yield* office.changeDeck(deck.file, EDITS, {
    pictures: { drawing: DRAWING },
  });
  yield* file("changed deck", edited.file);
  said("changed parts of the deck", [edited.changedParts, edited.filled]);
  const after = yield* office.readDeck(edited.file);
  said("read changed deck", after);
  const ids = after.slides.flatMap(({ shapes }) =>
    shapes.flatMap(({ holds }) =>
      holds.type === "picture" ? [holds.picture] : [],
    ),
  );
  const pictures = yield* office.readPictures(edited.file, ids);
  said(
    "pictures",
    pictures.map((bytes) => Array.from(bytes)),
  );
  const joined = yield* office.changeDeck(
    deck.file,
    [
      {
        type: "takeSlides",
        deck: "edited",
        slides: [{ number: 2 }, { number: 1 }],
        look: "source",
        as: ["second", "first"],
      },
      { type: "takeSlides", deck: "edited", look: "destination" },
      { type: "setNotes", slide: { named: "first" }, text: "From elsewhere" },
    ],
    { decks: { edited: edited.file } },
  );
  yield* file("deck with slides of another one", joined.file);
  said("what stayed behind", [joined.changedParts, joined.leftOut]);
  said("read joined deck", yield* office.readDeck(joined.file));
  const book = yield* office.writeWorkbook(NEW_WORKBOOK, { styles: STYLES });
  yield* file("new workbook", book);
  said("read workbook", yield* office.readWorkbook(book));
  const changed = yield* office.changeWorkbook(book, PUTS);
  yield* file("changed workbook", changed.file);
  said("changed parts of the workbook", changed.changedParts);
  const renamed = yield* office.renameColumns(
    changed.file,
    [{ table: "Prices", column: "Price", name: "Cost & co" }],
    { recalculates: false },
  );
  yield* file("renamed workbook", renamed.file);
  for (const sheet of ["Orders", "It's blåbær", "More"])
    said(`cells of ${sheet}`, yield* office.readCells(renamed.file, sheet));
  said("an area", yield* office.readCells(renamed.file, "Orders", "B2:C3"));
  const refusals: ReadonlyArray<
    Effect.Effect<unknown, DeckError | WorkbookError>
  > = [
    office.readDeck(book),
    office.changeDeck(deck.file, [
      { type: "fill", word: "a", text: "b" },
      {
        type: "setText",
        shape: { slide: { number: 1 }, name: "Mark" },
        text: "",
      },
    ]),
    office.readCells(book, "None"),
    office.changeWorkbook(book, [{ type: "addSheet", name: "orders" }]),
    office.readCells(book, "Orders", "7B"),
  ];
  said(
    "refusals",
    yield* Effect.forEach(
      refusals,
      (call) =>
        Effect.match(call, {
          onFailure: (error) => error,
          onSuccess: () => "none",
        }),
      {
        concurrency: 1,
      },
    ),
  );
  return out;
});

export const runRecipe = <E>(layer: Layer.Layer<Office, E>) =>
  Effect.runPromise(Effect.provide(recipe, layer));

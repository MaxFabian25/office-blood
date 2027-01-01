# office-blood

Reads, changes and writes Excel and PowerPoint files in [Bun](https://bun.sh), [Node](https://nodejs.org), a browser and a [Cloudflare Worker](https://developers.cloudflare.com/workers/). It fills in templates, puts numbers into charts and rows into tables, and makes new decks and workbooks. Whatever a change doesn't touch stays byte for byte.

Neither Office nor a server is needed. The work happens in one WebAssembly module that imports nothing, so a file from a stranger can't reach anything outside of the module's own memory. The same call gives the same bytes in every place.

```bash
npm install office-blood effect
```

The package is a service for [Effect](https://effect.website) 4. This program fills in a template:

```ts
import { readFile, writeFile } from "node:fs/promises";
import { Effect } from "effect";
import { Office } from "office-blood";
import { layer } from "office-blood/node";

const template = await readFile("offer.pptx");
const offer = Effect.gen(function* () {
  const office = yield* Office;
  return yield* office.changeDeck(template, [
    { type: "fill", word: "{{customer}}", text: "Blåbær & Co" },
  ]);
});

const { file } = await Effect.runPromise(Effect.provide(offer, layer()));
await writeFile("offer for Blåbær.pptx", file);
```

## PowerPoint

| Task                                                           | Call                           |
| -------------------------------------------------------------- | ------------------------------ |
| See the slides with their texts, tables, charts and notes      | `readDeck`                     |
| Get the pictures                                               | `readPictures`                 |
| Change words, pictures, charts, notes, shapes and whole slides | `changeDeck`                   |
| Start a deck without a template                                | `makeDeck`                     |
| Take slides from another deck                                  | `changeDeck` with `takeSlides` |

`readDeck` gives every slide and shape an ID, and a change names what it is about by that ID. The IDs hold for this file, so read the new file again before the next call. A change can also name a slide by its number, a shape by its name, or something that an earlier change of the same call made:

```ts
import { readFile, writeFile } from "node:fs/promises";
import { Effect } from "effect";
import { Office, wordsOf } from "office-blood";
import { layer } from "office-blood/node";

const deck = await readFile("report.pptx");
const program = Effect.gen(function* () {
  const office = yield* Office;
  const { slides } = yield* office.readDeck(deck);
  const title = slides[0]?.shapes.find(({ kind }) => kind === "title");
  if (title?.holds.type !== "text") return deck;
  const { file } = yield* office.changeDeck(
    deck,
    [
      {
        type: "setText",
        shape: title.id,
        text: `${wordsOf(title.holds.text)}, in short`,
      },
      { type: "copySlide", slide: { number: 1 }, as: "numbers" },
      {
        type: "setNotes",
        slide: { named: "numbers" },
        text: "Start with the north.",
      },
      {
        type: "addShape",
        slide: { named: "numbers" },
        shape: {
          name: "Sales",
          description: "Sales by quarter. The north grew by half.",
          area: { x: 60, y: 160, width: 400, height: 260 },
          holds: {
            type: "chart",
            chart: {
              kind: "columns",
              data: {
                categories: ["Q1", "Q2"],
                series: [{ name: "North", values: [12, 18], fill: "accent1" }],
              },
            },
          },
        },
      },
      {
        type: "addShape",
        slide: { named: "numbers" },
        shape: {
          name: "Logo",
          description: { type: "decorative" },
          area: { x: 600, y: 160, width: 80, height: 80 },
          holds: { type: "picture", picture: { named: "logo" } },
        },
      },
    ],
    { pictures: { logo: yield* Effect.promise(() => readFile("logo.png")) } },
  );
  return file;
});

await writeFile(
  "report 2.pptx",
  await Effect.runPromise(Effect.provide(program, layer())),
);
```

- **Lengths are in points,** of which an inch has 72. A colour is written as `#0f716d`, or as one of the theme such as `accent1`.
- **What isn't there comes from the layout.** That goes for the size, colour and place of nearly everything on a slide.
- **`other` is what the package doesn't know,** such as SmartArt or a video. It never stands for nothing.
- **A string is a text without a look of its own.** `setText` keeps the look of the old words, and `setParagraphs` takes bold words, bullets and links.
- **A picture comes as its bytes,** under the name that the changes use. It can be a PNG, JPEG, GIF or SVG.
- **A chart and the workbook inside it get the same numbers,** so somebody can go on with it in PowerPoint.

### Slides from another deck

A call gets other decks as `decks`, and `takeSlides` puts their slides behind the last one. `formatting` is `keepSource` or `useDestination`, which PowerPoint calls "Keep Source Formatting" and "Use Destination Theme".

```ts
import { readFile, writeFile } from "node:fs/promises";
import { Effect } from "effect";
import { Office } from "office-blood";
import { layer } from "office-blood/node";

const report = await readFile("report.pptx");
const offer = await readFile("offer.pptx");
const program = Effect.gen(function* () {
  const office = yield* Office;
  const { file, left } = yield* office.changeDeck(
    report,
    [
      {
        type: "takeSlides",
        from: "offer",
        slides: [{ number: 1 }],
        formatting: "useDestination",
        as: ["offer"],
      },
      { type: "moveSlide", slide: { named: "offer" }, to: 1 },
    ],
    { decks: { offer } },
  );
  for (const { slide, shape, what } of left)
    yield* Effect.log(slide, shape, what);
  return file;
});

await writeFile(
  "report with offer.pptx",
  await Effect.runPromise(Effect.provide(program, layer())),
);
```

- **Without `slides`, all of them come.** A slide is named by its number or by the ID that `readDeck` gives for the other deck.
- **`left` names what didn't come along:** comments, sections, custom shows, fonts inside the file, macros behind a click, and links to slides that stayed behind. It also names pictures that the other deck lacks already, and says when notes take the notes master of this deck. Notes, charts with their workbooks, pictures and videos come.
- **An error can be about either deck.** The `change` says which call of `takeSlides` it was. When another deck can't be opened at all, the `message` has its name.
- **All decks of a call count together** for the limit of one file, so with `base: "worker"` they have 16 MB in all.

## Excel

| Task                                                     | Call             |
| -------------------------------------------------------- | ---------------- |
| See the sheets, names and tables                         | `readWorkbook`   |
| Get the cells of a sheet, or of an area                  | `readCells`      |
| Put values and formulas into cells, and rows into tables | `changeWorkbook` |
| Rename a column of a table, in every formula too         | `renameColumns`  |
| Write a new workbook                                     | `writeWorkbook`  |

```ts
import { writeFile } from "node:fs/promises";
import { Effect } from "effect";
import { Office } from "office-blood";
import { layer } from "office-blood/node";

const program = Effect.gen(function* () {
  const office = yield* Office;
  const orders = yield* office.writeWorkbook(
    [
      {
        type: "addSheet",
        name: "Orders",
        columns: [{ width: 14 }, { width: 10, style: "money" }],
        freeze: "A2",
      },
      {
        type: "addTable",
        sheet: "Orders",
        cell: "A1",
        name: "Orders",
        columns: ["Day", "Price"],
      },
      {
        type: "append",
        table: "Orders",
        rows: [[{ type: "date", date: "2026-12-24" }, 99.5]],
      },
    ],
    { styles: { money: { format: "#,##0.00" } } },
  );
  const { file } = yield* office.changeWorkbook(orders, [
    {
      type: "append",
      table: "Orders",
      rows: [[{ type: "date", date: "2026-12-28" }, 20]],
    },
    { type: "addSheet", name: "Sum" },
    {
      type: "put",
      sheet: "Sum",
      cell: "A1",
      value: { type: "formula", formula: "SUM(Orders[Price])", result: 119.5 },
    },
  ]);
  for (const { cell, value, dated } of yield* office.readCells(file, "Orders"))
    yield* Effect.log(cell, dated ?? value);
  return file;
});

await writeFile(
  "orders.xlsx",
  await Effect.runPromise(Effect.provide(program, layer())),
);
```

- **A string is always a text,** also `"12"`, `"=A1"` or `"2026-12-24"`. Numbers, dates and formulas say what they are.
- **The package doesn't calculate.** Excel does when it opens the file. Give a formula its `result` if a program reads the file before Excel does.
- **A formula is written in English and with commas,** such as `SUM(A1:A3)`. One that fills several cells, such as `SORT(A2:A9)`, needs `fills: true`.
- **A new sheet is written from the top to the bottom,** and a row from the left to the right.

## When something can't be done

A call makes all of its changes or none. It fails with one of these errors, and each has a `message` that says what is wrong and, where something can be done, what to do:

| Error                                    | What happened                                                    | Where                                       |
| ---------------------------------------- | ---------------------------------------------------------------- | ------------------------------------------- |
| `DeckFileRefusal`, `WorkbookFileRefusal` | The file is damaged, encrypted, too large or something else      | `code`, `part` of the file, `at` which byte |
| `DeckChangeRefusal`                      | The deck is fine, but this would lose or break something         | `code`, `slide`, `shape`, `change`          |
| `WorkbookChangeRefusal`                  | The workbook is fine, but Excel would have to repair the new one | `code`, `sheet`, `cell`, `change`           |
| `RequestRefusal`                         | The call asks for something that can't be, such as a cell `7B`   | `change`                                    |
| `KernelFailure`                          | The module couldn't be loaded, or the host has no memory left    |                                             |

`change` is the place of the change in your list, counted from 0. A few rules are checked for all changes together at the end, and then it isn't there.

```ts
import { readFile } from "node:fs/promises";
import { Effect } from "effect";
import { Office } from "office-blood";
import { layer } from "office-blood/node";

const file = await readFile("orders.xlsx");
const program = Office.use((office) =>
  office.changeWorkbook(file, [
    { type: "put", sheet: "Orders", cell: "B2", value: 100 },
    {
      type: "put",
      sheet: "Orders",
      cell: "C2",
      value: { type: "formula", formula: "SUM(" },
    },
  ]),
).pipe(
  Effect.map(({ changedParts }) => `Changed ${changedParts.join(", ")}`),
  Effect.catchTag(
    "WorkbookChangeRefusal",
    ({ code, sheet, cell, change, message }) =>
      Effect.succeed(
        `${code} at ${sheet}!${cell ?? ""}, change ${String(change)}: ${message}`,
      ),
  ),
);

console.log(await Effect.runPromise(Effect.provide(program, layer())));
```

## In a browser

Serve `office.wasm` from the package beside your page, and give the layer the compiled module. The file never leaves the computer of the person who opens it.

```ts
import { Effect } from "effect";
import { Office } from "office-blood";

const layer = Office.layer({
  module: await WebAssembly.compileStreaming(fetch("/office.wasm")),
});

export const read = async (file: File) =>
  Effect.runPromise(
    Effect.provide(
      Office.use((office) =>
        Effect.flatMap(
          Effect.promise(() => file.bytes()),
          (bytes) => office.readDeck(bytes),
        ),
      ),
      layer,
    ),
  );
```

A call holds up its thread until it is done, which takes a few milliseconds for most files and seconds for a sheet with a million cells. Make the call in a Web Worker when the page has to stay quick meanwhile.

## In a Cloudflare Worker

A Worker can't compile bytes, so it imports the module. `base: "worker"` keeps the module small enough for the 128 MB that a Worker has.

```ts
import { Effect } from "effect";
import { Office } from "office-blood";
import module from "office-blood/office.wasm";

const layer = Office.layer({ module, limits: { base: "worker" } });

export default {
  fetch: async (request: Request): Promise<Response> => {
    const file = await request.bytes();
    const reply = Office.use((office) => office.readWorkbook(file)).pipe(
      Effect.map((workbook) => Response.json(workbook)),
      Effect.catchTag("WorkbookFileRefusal", ({ code, message }) =>
        Effect.succeed(Response.json({ code, message }, { status: 422 })),
      ),
    );
    return Effect.runPromise(Effect.provide(reply, layer));
  },
};
```

## Limits

A small hostile file can't use up the memory or the time of its reader. The usual limits let every honest file through that Office opens in practice, such as 512 MB for a file and 20 million cells for a sheet. `Office.layer` takes other ones as `limits`, and a refusal with the code `TOO_LARGE` says which one it was.

A file that is too large is refused before anything of it is copied. One answer has at most 256 MB, its JSON and its pictures together, or 8 MB with `base: "worker"`. A file that a call made doesn't count. Ask for fewer pictures or a smaller area at a time, or allow more with `answerBytes`.

## Licence

[MIT](https://github.com/MaxFabian25/office-blood/blob/main/LICENSE). The two packages behind it, [`xlsx-blood`](https://github.com/MaxFabian25/office-blood/tree/main/packages/xlsx) and [`pptx-blood`](https://github.com/MaxFabian25/office-blood/tree/main/packages/pptx), are written in [Blood](https://github.com/anomalyco/blood), and their READMEs say in more detail what each change does and refuses.

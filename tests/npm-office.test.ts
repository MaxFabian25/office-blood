/** What the TypeScript service of the npm package gives and refuses, with `dist/office.wasm`. */
import { expect, test } from "bun:test";
import * as fs from "node:fs";
import * as path from "node:path";
import { Effect, Schema } from "effect";
import {
  DeckChangeCode,
  DeckFileCode,
  NewText,
  Office,
  Text,
  WorkbookChangeCode,
  WorkbookFileCode,
  wordsOf,
} from "office-blood";
import type {
  DeckChange,
  DeckError,
  Limits,
  WorkbookChange,
  WorkbookError,
} from "office-blood";
import { publicFiles } from "../scripts/files.ts";
import * as Kernel from "../npm/src/kernel.ts";
import { LOOK, NEW_DECK, NEW_WORKBOOK, PIXEL, STYLES } from "./npm/recipe.ts";
import { readZip, writeZip } from "./zip.ts";

const ROOT = path.resolve(import.meta.dirname, "..");
const module = await Effect.runPromise(
  Kernel.load(fs.readFileSync(path.join(ROOT, "dist/office.wasm"))),
);

const run = <A, E>(
  use: (office: Office["Service"]) => Effect.Effect<A, E>,
  limits: Limits = {},
) =>
  Effect.runPromise(
    Effect.provide(Office.use(use), Office.layer({ module, limits })),
  );
/** The error of a call, which a call that works doesn't have. */
const refused = <A, E>(
  use: (office: Office["Service"]) => Effect.Effect<A, E>,
  limits: Limits = {},
) => run((office) => Effect.flip(use(office)), limits);

const { file: deck } = await run((office) =>
  office.makeDeck(LOOK, NEW_DECK, { pictures: { mark: PIXEL } }),
);
const book = await run((office) =>
  office.writeWorkbook(NEW_WORKBOOK, { styles: STYLES }),
);
/** The fields of that error, with its tag as `tag`. */
const refusal = async <
  A,
  E extends { readonly _tag: string; readonly message: string },
>(
  use: (office: Office["Service"]) => Effect.Effect<A, E>,
  limits: Limits = {},
) => {
  const error = await refused(use, limits);
  return Object.assign({ tag: error._tag, message: error.message }, error);
};

/** A file with one part that says something else. */
const broken = (file: Uint8Array, part: string, xml: string) =>
  writeZip(
    readZip(Buffer.from(file)).map((entry) => ({
      name: entry.name,
      data: entry.name === part ? xml : entry.bytes(),
    })),
  );

test("the codes are the ones of the two packages", () => {
  const codes = (folder: string, name: string) => {
    const source = fs.readFileSync(
      path.join(ROOT, `packages/${folder}/src/refusal.blood`),
      "utf8",
    );
    const body = source.split(`pub fn ${name}.name(`)[1]?.split("\n}")[0] ?? "";
    return [...body.matchAll(/=> "([A-Z0-9_]+)"/g)].map(([, code]) => code);
  };
  for (const [schema, folder, name] of [
    [DeckFileCode, "pptx", "FileCode"],
    [DeckChangeCode, "pptx", "ChangeCode"],
    [WorkbookFileCode, "xlsx", "FileCode"],
    [WorkbookChangeCode, "xlsx", "ChangeCode"],
  ] as const) {
    const theirs = codes(folder, name);
    expect(theirs.length).toBeGreaterThan(10);
    expect(new Set<string | undefined>(schema.literals)).toEqual(
      new Set(theirs),
    );
  }
});

test("no sentence names something of Blood that has another name here", () => {
  const known = fs.readFileSync(
    path.join(ROOT, "npm/kernel/src/call.blood"),
    "utf8",
  );
  /** Only a program in Blood can get these, because JSON knows no sheets or styles of another workbook. */
  const never = new Set(["Edit.book", "Writer.add_sheet", "Writer.style"]);
  const found = ["opc", "xlsx", "pptx"].flatMap((name) => {
    const folder = path.join(ROOT, "packages", name, "src");
    return fs
      .readdirSync(folder)
      .filter((file) => !file.endsWith("_tests.blood"))
      .flatMap((file) =>
        fs.readFileSync(path.join(folder, file), "utf8").split("\n"),
      )
      .filter((line) => !line.trimStart().startsWith("//"))
      .flatMap((line) => [...line.matchAll(/`([A-Z]\w+(?:\.\w+)+)`/g)])
      .map(([, word = ""]) => word);
  });
  expect(found.length).toBeGreaterThan(10);
  expect(
    found.filter(
      (word) =>
        !never.has(word) && !known.includes(['("', word, '"'].join("`")),
    ),
  ).toEqual([]);
});

const SHEET =
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';

test("each kind of refusal has its code and its place", async () => {
  expect(
    await refusal((office) =>
      office.readDeck(
        broken(
          deck,
          "ppt/slides/slide1.xml",
          `<p:sld xmlns:p="slides">${" ".repeat(7)}</p>`,
        ),
      ),
    ),
  ).toMatchObject({
    tag: "DeckFileRefusal",
    code: "DAMAGED_XML",
    part: "ppt/slides/slide1.xml",
    at: 31,
  });
  expect(
    await refusal((office) =>
      office.changeDeck(deck, [
        { type: "fill", word: "a", text: "b" },
        {
          type: "setText",
          shape: { slide: { number: 2 }, name: "Mark" },
          text: "",
        },
      ]),
    ),
  ).toMatchObject({
    tag: "DeckChangeRefusal",
    code: "NOT_TEXT",
    slide: 2,
    shape: "Mark",
    change: 1,
  });
  expect(
    await refusal((office) =>
      office.readCells(
        broken(book, "xl/worksheets/sheet1.xml", `${SHEET}</b>`),
        "Orders",
      ),
    ),
  ).toMatchObject({
    tag: "WorkbookFileRefusal",
    code: "DAMAGED_XML",
    part: "xl/worksheets/sheet1.xml",
    at: SHEET.length,
  });
  expect(
    await refusal((office) =>
      office.changeWorkbook(book, [
        {
          type: "put",
          sheet: "Orders",
          cell: "C9",
          value: { type: "formula", formula: "SUM(" },
        },
      ]),
    ),
  ).toMatchObject({
    tag: "WorkbookChangeRefusal",
    code: "BAD_FORMULA",
    sheet: "Orders",
    cell: "C9",
    change: 0,
  });
  expect(
    await refusal((office) => office.readCells(book, "Orders", "7B")),
  ).toMatchObject({ tag: "RequestRefusal" });
});

test("pictures and sheets come back as they were given", async () => {
  const svg = Buffer.from(
    '<svg xmlns="http://www.w3.org/2000/svg" width="4" height="2"/>',
  );
  const picture = (named: string): DeckChange => ({
    type: "addShape",
    slide: { number: 1 },
    shape: {
      name: named,
      description: "A picture",
      area: { x: 0, y: 0, width: 9, height: 9 },
      holds: { type: "picture", picture: { named } },
    },
  });
  const { file } = await run((office) =>
    office.changeDeck(deck, [picture("dot"), picture("form")], {
      pictures: { dot: PIXEL, form: svg },
    }),
  );
  const { slides } = await run((office) => office.readDeck(file));
  const ids = slides[0]?.shapes
    .slice(-2)
    .flatMap(({ holds }) => (holds.type === "picture" ? [holds.picture] : []));
  const [dot, form] = await run((office) =>
    office.readPictures(file, ids ?? []),
  );
  expect(Buffer.from(dot ?? [])).toEqual(Buffer.from(PIXEL));
  expect(Buffer.from(form ?? [])).toEqual(svg);
  const { sheets } = await run((office) => office.readWorkbook(book));
  expect(sheets.map(({ name }) => name)).toContain("Orders");
});

test("nothing of a file that is too large goes into the module", async () => {
  /** A file that fails the test when somebody copies a piece of it. */
  const guarded = (size: number) =>
    Object.assign(new Uint8Array(size), {
      subarray: () => {
        throw new Error("The host copied a file that is too large.");
      },
    });
  const large = guarded(16_777_217);
  const worker: Limits = { base: "worker" };
  const says = "The file has 16,777,217 bytes. The limit is 16,777,216.";
  expect(
    await refusal((office) => office.readDeck(large), worker),
  ).toMatchObject({ tag: "DeckFileRefusal", code: "TOO_LARGE", message: says });
  expect(
    await refusal((office) => office.changeWorkbook(large, []), worker),
  ).toMatchObject({
    tag: "WorkbookFileRefusal",
    code: "TOO_LARGE",
    message: says,
  });
  expect(
    await refusal(
      (office) => office.makeDeck(LOOK, [], { pictures: { large } }),
      { package: { wholeBytes: 1000 } },
    ),
  ).toMatchObject({
    tag: "DeckFileRefusal",
    code: "TOO_LARGE",
    message:
      "This picture has 16,777,217 bytes. `limits.package.wholeBytes` allows 1,000 for one part.",
  });
});

test("a call that can't be is refused before anything happens", async () => {
  /** Sends what a program without types can send. */
  const send = (change: WorkbookChange, untyped: object) =>
    refused((office) =>
      office.changeWorkbook(book, [Object.assign({}, change, untyped)]),
    );
  for (const [value, says] of [
    [Number.NaN, '"value" is NaN'],
    [Number.POSITIVE_INFINITY, '"value" is Infinity'],
    [new Date(0), '"value" is '],
    [1n, "BigInt"],
    [undefined, "value"],
    [{ type: "text" }, "is no request"],
    [{ type: "date", date: "2026-12-24", zone: "Z" }, "zone"],
    [[1], "is no request"],
    ["half \ud83d", '"value" is half'],
  ] as const) {
    const error = await send(
      { type: "put", sheet: "Orders", cell: "A1", value: "" },
      { value },
    );
    expect([value, error._tag]).toEqual([value, "RequestRefusal"]);
    expect(error.message).toContain(says);
  }
  const error = await send(
    { type: "append", table: "Prices", rows: [] },
    { rows: [[undefined]] },
  );
  expect(error._tag).toBe("RequestRefusal");
});

test("a deck of another file gives no shape for an ID", async () => {
  const { slides } = await run((office) => office.readDeck(deck));
  const change: DeckChange = {
    type: "removeShape",
    shape: slides[0]?.shapes[0]?.id ?? "",
  };
  const once = await run((office) => office.changeDeck(deck, [change]));
  expect(once.changedParts).toEqual(["ppt/slides/slide1.xml"]);
  expect(
    await refusal((office) => office.changeDeck(once.file, [change])),
  ).toMatchObject({ tag: "DeckChangeRefusal", code: "OTHER_DECK", change: 0 });
});

test("a call without changes gives the same bytes", async () => {
  const same = await run((office) => office.changeWorkbook(book, []));
  expect(same).toEqual({ file: book, changedParts: [] });
  expect(await run((office) => office.changeDeck(deck, []))).toEqual({
    file: deck,
    changedParts: [],
    filled: [],
    left: [],
  });
});

test("slides come from another deck, and what stays behind is named", async () => {
  const linked = await run((office) =>
    office.changeDeck(deck, [
      {
        type: "addShape",
        slide: { number: 2 },
        shape: {
          name: "Way",
          description: "A way back",
          area: { x: 0, y: 0, width: 90, height: 20 },
          holds: {
            type: "text",
            text: {
              paragraphs: [
                {
                  pieces: [
                    {
                      type: "run",
                      text: "back",
                      look: { link: { type: "slide", slide: { number: 1 } } },
                    },
                  ],
                },
              ],
            },
          },
        },
      },
    ]),
  );
  const { slides } = await run((office) => office.readDeck(linked.file));
  const second = slides[1]?.id ?? "";
  for (const formatting of ["keepSource", "useDestination"] as const) {
    const made = await run((office) =>
      office.changeDeck(
        deck,
        [
          {
            type: "takeSlides",
            from: "linked",
            slides: [second, { number: 1 }, second],
            formatting,
            as: ["a", "b", "c"],
          },
          { type: "takeSlides", from: "linked", slides: [second], formatting },
          { type: "deleteSlide", slide: { named: "b" } },
        ],
        { decks: { linked: linked.file } },
      ),
    );
    // The first two links had their slide until it was deleted.
    expect(
      made.left.filter(
        ({ what }) => what.type !== "section" && what.type !== "notesMaster",
      ),
    ).toEqual([
      {
        change: 1,
        slide: 2,
        shape: "Way",
        what: { type: "link", to: 1 },
      },
    ]);
    // Both slides are in a section, and each new one goes into the last section that is there.
    expect(
      made.left.flatMap(({ change, slide, what }) =>
        what.type === "section" ? [[change, slide, what.name]] : [],
      ),
    ).toEqual([
      [0, 2, "Summary"],
      [0, 1, "Summary"],
      [0, 2, "Summary"],
      [1, 2, "Summary"],
    ]);
    const after = await run((office) => office.readDeck(made.file));
    expect(after.slides.length).toBe(slides.length + 3);
    const words = (shapes: (typeof slides)[number]["shapes"] = []) =>
      shapes.map(({ name, holds }) => [
        name,
        holds.type === "text" ? wordsOf(holds.text) : holds.type,
      ]);
    for (const slide of after.slides.slice(-3))
      expect(words(slide.shapes)).toEqual(words(slides[1]?.shapes));
  }
  const empty = await run((office) =>
    office.makeDeck(
      LOOK,
      [{ type: "takeSlides", from: "linked", formatting: "keepSource" }],
      { decks: { linked: linked.file } },
    ),
  );
  const after = await run((office) => office.readDeck(empty.file));
  expect(after.slides.length).toBe(slides.length);
  // The same deck with other pages for notes, and without its pictures.
  const notes = "ppt/notesMasters/notesMaster1.xml";
  const changed = readZip(Buffer.from(deck)).filter(
    ({ name }) => !name.startsWith("ppt/media/"),
  );
  const poorer = writeZip(
    changed.map((entry) => ({
      name: entry.name,
      data:
        entry.name === notes
          ? entry.bytes().toString().replace('hdr="0"', 'hdr="1"')
          : entry.bytes(),
    })),
  );
  const { left } = await run((office) =>
    office.changeDeck(
      deck,
      [{ type: "takeSlides", from: "poorer", formatting: "keepSource" }],
      { decks: { poorer } },
    ),
  );
  expect(new Set(left.map(({ what }) => what.type))).toEqual(
    new Set(["notesMaster", "missingPart", "section"]),
  );
  const unread = await refusal((office) =>
    office.changeDeck(deck, [], { decks: { "last year": book } }),
  );
  expect(unread).toMatchObject({ tag: "DeckFileRefusal", code: "NOT_A_DECK" });
  expect(unread.message).toStartWith('The deck "last year" can\'t be read. ');
});

test("a text that was read can be written again, and gives its words", async () => {
  const text: NewText = {
    paragraphs: [
      { pieces: ["a", { type: "break" }, { type: "slideNumber" }, "b"] },
      { pieces: [] },
      { pieces: [{ type: "run", text: "c", look: { bold: true } }] },
    ],
  };
  const shape = { slide: { number: 1 }, name: "Title" };
  const once = await run((office) =>
    office.changeDeck(deck, [{ type: "setParagraphs", shape, text }]),
  );
  const holds = async (file: Uint8Array) => {
    const { slides } = await run((office) => office.readDeck(file));
    const found = slides[0]?.shapes[0]?.holds;
    if (found?.type !== "text") throw new Error("The title has no text.");
    return found.text;
  };
  const read = await holds(once.file);
  expect(wordsOf(read)).toBe("a\nb\n\nc");
  const again = await run((office) =>
    office.changeDeck(once.file, [
      { type: "setParagraphs", shape, text: read },
    ]),
  );
  expect(await holds(again.file)).toEqual(read);
  expect(
    Schema.is(NewText)(
      Schema.decodeSync(Text, { onExcessProperty: "error" })(read),
    ),
  ).toBe(true);
});

const name = (text: string) => [text.length, ...Buffer.from(text)];
/** One section of a module, as WebAssembly writes it. Its length has to fit into two bytes. */
const section = (id: number, ...body: ReadonlyArray<number>) => [
  id,
  (body.length & 127) | 128,
  body.length >> 7,
  ...body,
];

test("a module that isn't the one of this package is refused", async () => {
  const load = (source: BufferSource) =>
    Effect.runPromise(
      Effect.flip(
        Effect.provide(
          Office.use((office) => office.readDeck(deck)),
          Office.layer({ module: source }),
        ),
      ),
    );
  const EMPTY = Uint8Array.from([0, 97, 115, 109, 1, 0, 0, 0]);
  /** It has only an `office_call`, as an older one or another package might. */
  const PART = Uint8Array.from([
    ...EMPTY,
    ...section(1, 1, 96, 0, 0),
    ...section(3, 1, 0),
    ...section(7, 1, ...name("office_call"), 0, 0),
    ...section(10, 1, 2, 0, 11),
  ]);
  /** It imports a function `a` from `a`. */
  const IMPORTS = Uint8Array.from([
    ...EMPTY,
    1,
    4,
    1,
    96,
    0,
    0,
    2,
    7,
    1,
    1,
    97,
    1,
    97,
    0,
    0,
  ]);
  for (const [source, says] of [
    [new Uint8Array(), "can't be loaded"],
    [EMPTY, "isn't the office.wasm"],
    [PART, "isn't the office.wasm"],
    [IMPORTS, "must import nothing"],
  ] as const) {
    const error = await load(source);
    expect(error._tag).toBe("KernelFailure");
    expect(error.message).toContain(says);
  }
});

test("a module that stops says why", async () => {
  const rest = [
    "blood_alloc",
    "office_start",
    "office_file",
    "office_give",
    "office_call",
    "office_length",
    "office_take",
  ];
  /** Its first function stops, and the others say that the kind of the last trap is at the address 8, where a 4 stands. */
  const STOPS = Uint8Array.from([
    0,
    97,
    115,
    109,
    1,
    0,
    0,
    0,
    ...section(1, 2, 96, 0, 0, 96, 0, 1, 127),
    ...section(3, 2, 0, 1),
    ...section(5, 1, 0, 1),
    ...section(
      7,
      3 + rest.length,
      ...name("memory"),
      2,
      0,
      ...name("__wasm_call_ctors"),
      0,
      0,
      ...name("__blood_last_trap_ptr"),
      0,
      1,
      ...rest.flatMap((other) => [...name(other), 0, 1]),
    ),
    ...section(10, 2, 3, 0, 0, 11, 4, 0, 65, 8, 11),
    ...section(11, 1, 0, 65, 8, 11, 1, 4),
  ]);
  const error = await Effect.runPromise(
    Effect.flip(
      Effect.provide(
        Office.use((office) => office.readDeck(deck)),
        Office.layer({ module: STOPS }),
      ),
    ),
  );
  expect(error._tag).toBe("KernelFailure");
  expect(error.message).toBe(
    "The call failed: The module stopped: index out of bounds.",
  );
});

test("many calls at once don't meet each other", async () => {
  const decks = await run((office) =>
    Effect.forEach(
      Array.from({ length: 12 }, (_, i) => `Copy ${String(i)}`),
      (text) =>
        office.changeDeck(deck, [{ type: "fill", word: "blåbær", text }]),
      { concurrency: "unbounded" },
    ),
  );
  for (const [i, { file }] of decks.entries())
    expect(
      JSON.stringify(await run((office) => office.readDeck(file))),
    ).toContain(`"Copy ${String(i)}"`);
});

test("public files read as the schemas say", async () => {
  const files = publicFiles().filter((_, i) => i % 9 === 0);
  let read = 0;
  await run((office) =>
    Effect.forEach(
      files,
      (file) => {
        const bytes = fs.readFileSync(file);
        const all: Effect.Effect<unknown, DeckError | WorkbookError> =
          /\.xls[xm]$/i.test(file)
            ? office
                .readWorkbook(bytes)
                .pipe(
                  Effect.flatMap(({ sheets }) =>
                    Effect.forEach(
                      sheets,
                      ({ name }) => office.readCells(bytes, name),
                      { concurrency: 1 },
                    ),
                  ),
                )
            : office.readDeck(bytes);
        return all.pipe(
          Effect.map(() => {
            read += 1;
          }),
          // A damaged file is refused, and everything else fails the test with the name of the file.
          Effect.catch((error) =>
            error._tag === "WorkbookFileRefusal" ||
            error._tag === "DeckFileRefusal"
              ? Effect.void
              : Effect.die(new Error(`${file}: ${error.message}`)),
          ),
        );
      },
      { concurrency: 1 },
    ),
  );
  if (process.env["SHOW"] !== undefined) console.log(read, files.length);
  expect(read).toBeGreaterThan(files.length * 0.85);
}, 120_000);

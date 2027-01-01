/**
 * Makes the 30 decks that PowerPoint itself should open before a release, and a list of what each one should show:
 * `bun tests/powerpoint/decks.ts FOLDER`, where FOLDER is new or empty. `bun run build` and `bun run files` have to run first.
 *
 * The decks come from public files, so they never go into this repository.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { deflateSync } from "node:zlib";
import { publicFiles } from "../../scripts/files.ts";
import { run } from "../checks.ts";
import { judge } from "../decks/rules.ts";

interface Row {
  readonly name: string;
  /** A public deck, or a scene in `tests/decks/golden`. */
  readonly from: string;
  /** The public deck that the slides at the end come from. */
  readonly other?: string;
  /** The command of `checks` and its word. */
  readonly make: readonly ["gallery" | "deck", string] | "scene";
  readonly look: string;
  /** How many charts it has. Most decks have none. */
  readonly charts?: {
    readonly count: number;
    /** Those whose workbook lies outside of the deck, so that "Edit Data" can't open it. */
    readonly outside?: number;
    /** Those whose "Edit Data" fails in PowerPoint, as it does in the public deck that they come from. */
    readonly closed?: number;
  };
}

const STRICT = "[HC]bg-Background-bwmode-white.pptx";

const ROWS: ReadonlyArray<Row> = [
  {
    name: "template-with-new-slides",
    from: "FinanPerf_TP10167117.potx",
    make: ["gallery", "template"],
    look: "A template became a presentation. Slide 2 and the last slide are new, with notes, a slide number and a fade.",
    charts: { count: 3, closed: 3 },
  },
  {
    name: "one-slide-for-each-layout",
    from: "CompanyMtg_TP10167121.potx",
    make: ["gallery", "layouts"],
    look: "All old slides were deleted, and one was added for each layout. Places for pictures and tables are empty.",
  },
  {
    name: "deleted-from-a-section",
    from: "slide-sections.pptx",
    make: ["gallery", "delete"],
    look: "The third slide is gone from its section. The other sections are as before.",
  },
  {
    name: "copied-with-notes",
    from: "slide-sections.pptx",
    make: ["gallery", "copy"],
    look: 'One slide has a copy behind it, in the same section, with the title "This is the copy" and notes of its own.',
  },
  {
    name: "moved-to-another-section",
    from: "slide-sections.pptx",
    make: ["gallery", "move"],
    look: "The last slide is second now, in the section of the first.",
  },
  {
    name: "charts-copied-and-first-ones-deleted",
    from: "cht-datalabels.pptx",
    make: ["gallery", "copy-delete"],
    look: 'Each slide is a copy, and the first ones are gone. "Edit Data" opens the workbook of each chart.',
    charts: { count: 5 },
  },
  {
    name: "smartart-copied",
    from: "tdf84205.pptx",
    make: ["gallery", "copy-all"],
    look: "Each slide comes twice. The SmartArt of a copy can be changed alone.",
  },
  {
    name: "comments-stay-with-the-first",
    from: "sections-replies-saved-by-powerpoint.pptx",
    make: ["gallery", "copy-all"],
    look: "Each slide comes twice, and only the first one has the comments.",
  },
  {
    name: "svg-in-every-frame",
    from: "shp-picture.pptx",
    make: ["gallery", "svg"],
    look: "Every picture is a blue circle with a white tick, sharp at any zoom.",
  },
  {
    name: "png-in-every-frame",
    from: "o09_Performance_typical.pptx",
    make: ["gallery", "png"],
    look: "Every picture is a chequered board, with the crop and the frame of the old one. A picture that fills a shape, or that shows an embedded object, is the old one.",
  },
  {
    name: "first-notes",
    from: "table-with-theme.pptx",
    make: ["gallery", "notes"],
    look: "The deck had no notes. The page for notes has the picture of the slide and two paragraphs.",
  },
  {
    name: "transitions",
    from: "typical.pptx",
    make: ["gallery", "next"],
    look: "Slides 2 to 6 come with Morph, Fade, Push, Wipe and Cut, and then again from the start.",
  },
  {
    name: "strict-form",
    from: STRICT,
    make: ["gallery", "add"],
    look: "The file is in the strict form of the standard. The last slide is new, with notes.",
  },
  {
    name: "text-with-looks",
    from: "CompanyMtg_TP10167121.potx",
    make: ["gallery", "looks"],
    look: "The first text has bold red words, Georgia, a bullet with a link to a web page, a numbered line with a link to the last slide, and a slide number.",
  },
  {
    name: "every-cell-rewritten",
    from: "009_table.pptx",
    make: ["gallery", "cells"],
    look: "Each cell of the tables says its row and column in two lines, in the look that it had.",
    charts: { count: 6, outside: 2 },
  },
  {
    name: "formula-replaced",
    from: "tdf129372.pptx",
    make: ["gallery", "words"],
    look: 'The formula became the text "New words & <signs>" in two lines.',
  },
  {
    name: "linked-slide-deleted",
    from: "tdf150770.pptx",
    make: ["gallery", "first"],
    look: "The first slide is gone, and the links to it are gone from the others.",
  },
  {
    name: "macros-kept",
    from: "SimpleMacro.pptm",
    make: ["gallery", "add"],
    look: "The last slide is new, and the macros are the old ones. Leave them switched off.",
  },
  {
    name: "show-became-presentation",
    from: "testPPT.ppsx",
    make: ["gallery", "words"],
    look: "Opens for editing and not as a show. The first text of each slide is new.",
  },
  {
    name: "new-shapes",
    from: "typical.pptx",
    make: ["deck", "shapes"],
    look: "One slide has a new text, a rounded rectangle, a line, a picture, a table and a mirrored group, side by side.",
  },
  {
    name: "new-shapes-strict",
    from: STRICT,
    make: ["deck", "shapes"],
    look: "The same in a file in the strict form of the standard.",
  },
  {
    name: "new-section",
    from: "slide-sections.pptx",
    make: ["deck", "section"],
    look: 'A section "Part & 2" starts in the middle of the deck.',
  },
  {
    name: "many-changes",
    from: "typical.pptx",
    make: ["deck", "mix"],
    look: "Many changes after each other: new, copied, moved and deleted slides, texts, notes and shapes.",
  },
  {
    name: "deck-from-nothing",
    from: "parts-golden",
    make: "scene",
    look: "A deck that was made without a template, with two slides.",
  },
  {
    name: "new-charts",
    from: "typical.pptx",
    make: ["deck", "charts"],
    look: 'One slide has eight new charts (clustered, stacked and 100% columns and bars, line, pie), each with its own workbook under "Edit Data".',
    charts: { count: 8 },
  },
  {
    name: "charts-edited",
    from: "cht-datalabels.pptx",
    make: ["deck", "grow"],
    look: "Each chart has one more category and one more series, and so has its workbook.",
    charts: { count: 5 },
  },
  {
    name: "golden-charts",
    from: "scaled-stacked",
    make: "scene",
    look: "A deck made without a template, with a stacked bar chart on slide 1 and a column chart on slide 2.",
    charts: { count: 2 },
  },
  {
    name: "slides-in-their-old-look",
    from: "2411-Performance_Up.pptx",
    other: "45541_Footer.pptx",
    make: ["deck", "take"],
    look: "The slides at the end look as in the other deck. The slide master shows two masters, and the first of them had no number in its file.",
  },
  {
    name: "charts-in-the-new-look",
    from: "typical.pptx",
    other: "cht-datalabels.pptx",
    make: ["deck", "adopt"],
    look: 'The slides at the end have the colours and fonts of this deck. "Edit Data" opens the workbook of each chart.',
    charts: { count: 5 },
  },
  {
    name: "smartart-in-its-old-look",
    from: "table-with-theme.pptx",
    other: "tdf84205.pptx",
    make: ["deck", "take"],
    look: "The SmartArt at the end looks as in the other deck and can be changed.",
  },
];

/** The 30 decks with the names of their files. */
export const DECKS: ReadonlyArray<Row & { readonly file: string }> = ROWS.map(
  (row, i) => ({
    ...row,
    file: `${String(i + 1).padStart(2, "0")}-${row.name}${row.from.endsWith("m") ? ".pptm" : ".pptx"}`,
  }),
);

/** A chequered board of 320 by 240 pixels. */
function board(): Buffer {
  const [width, height] = [320, 240];
  const pixels = Buffer.alloc((width * 3 + 1) * height);
  for (let y = 0; y < height; y++)
    for (let x = 0; x < width; x++)
      pixels.set(
        (Math.floor(x / 40) + Math.floor(y / 40)) % 2 === 1
          ? [37, 99, 235]
          : [253, 230, 138],
        y * (width * 3 + 1) + 1 + x * 3,
      );
  const head = Buffer.alloc(13);
  head.writeUInt32BE(width);
  head.writeUInt32BE(height, 4);
  head.set([8, 2], 8);
  const chunk = (kind: string, bytes: Buffer) => {
    const body = Buffer.concat([Buffer.from(kind, "latin1"), bytes]);
    const [size, sum] = [Buffer.alloc(4), Buffer.alloc(4)];
    size.writeUInt32BE(bytes.length);
    sum.writeUInt32BE(Bun.hash.crc32(body));
    return Buffer.concat([size, body, sum]);
  };
  return Buffer.concat([
    Buffer.from("\x89PNG\r\n\x1a\n", "latin1"),
    chunk("IHDR", head),
    chunk("IDAT", deflateSync(pixels)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

async function main() {
  const folder = process.argv[2] ?? "";
  if (folder === "")
    throw new Error("usage: bun tests/powerpoint/decks.ts FOLDER");
  fs.mkdirSync(folder, { recursive: true });
  // Nothing is overwritten.
  if (fs.readdirSync(folder).length > 0)
    throw new Error(`${folder} isn't empty. Name a new folder.`);
  const work = fs.mkdtempSync(path.join(folder, "work-"));
  const png = path.join(work, "board.png");
  fs.writeFileSync(png, board());
  const decks = publicFiles("deck");
  const publicDeck = (name: string) => {
    const file = decks.find((deck) => path.basename(deck) === name);
    if (file === undefined)
      throw new Error(`No public deck is called ${name}.`);
    return file;
  };
  const sourceOf = ({ from, make }: Row) => {
    if (make === "scene")
      return path.resolve(
        import.meta.dirname,
        `../decks/golden/${from}.scene.json`,
      );
    return publicDeck(from);
  };

  async function make(row: (typeof DECKS)[number], i: number): Promise<string> {
    const from = sourceOf(row);
    const name = row.file;
    const to = path.join(folder, name);
    const own = path.join(work, String(i));
    fs.mkdirSync(own);
    // `checks deck take` takes slides from the file before in its list.
    const others = row.other === undefined ? [] : [publicDeck(row.other)];
    const made = path.join(own, `${String(others.length)}.pptx`);
    const { code, out, err } = await (row.make === "scene"
      ? run("scene", own, from)
      : row.make[0] === "deck"
        ? run("deck", row.make[1], own, ...others, from)
        : run("gallery", row.make[1], from, made, png));
    if (code !== 0 || !fs.existsSync(made))
      throw new Error(`${name} wasn't made: ${err}${out}`);
    fs.linkSync(made, to);
    // These rules compare a deck with the one before its change, and a new deck has none.
    const faults =
      row.make === "scene"
        ? []
        : judge(
            fs.readFileSync(from),
            fs.readFileSync(to),
            [],
            ...others.map((other) => fs.readFileSync(other)),
          ).faults.filter(
            // `checks gallery` doesn't say which old parts it changed.
            (fault) => !fault.endsWith("nobody said so"),
          );
    for (const fault of faults) {
      console.error(`${name}: ${fault}`);
      process.exitCode = 1;
    }
    return `| \`${name}\` | ${[row.from, ...others.map((other) => path.basename(other))].join(" and ")} | ${row.look} |`;
  }

  const lines: Array<string> = [];
  for (let i = 0; i < DECKS.length; i += 4)
    lines.push(
      ...(await Promise.all(
        DECKS.slice(i, i + 4).map((row, k) => make(row, i + k)),
      )),
    );
  fs.rmSync(work, { recursive: true });
  fs.writeFileSync(
    path.join(folder, "README.md"),
    `# Decks for PowerPoint

Each file was made by \`pptx-blood\`. PowerPoint should open each one without offering a repair.

| File | Made from | What it should show |
| --- | --- | --- |
${lines.join("\n")}
`,
    { flag: "wx" },
  );
  console.log(
    `${String(lines.length)} decks are in ${folder}, and README.md there says what each should show.`,
  );
}

if (import.meta.main) await main();

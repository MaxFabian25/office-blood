/**
 * Runs `tests/powerpoint/check.ts` as somebody does before a release, with `tests/powerpoint/stand-in/` in the place of Windows, PowerPoint and
 * Excel. It needs a PowerShell: the one of Windows, or `pwsh`, which GitHub's machines have.
 */
import { afterAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import * as os from "node:os";
import * as path from "node:path";
import { Schema } from "effect";
import { expectedIn, NAMES } from "./powerpoint/list.ts";
import { writeZip } from "./zip.ts";

const IS_WINDOWS = fs.existsSync(
  "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe",
);
const withShell = test.skipIf(!IS_WINDOWS && Bun.which("pwsh") === null);
const SECONDS = 120_000;

const root = fs.mkdtempSync(path.join(os.tmpdir(), "powerpoint-test-"));
afterAll(() => {
  fs.rmSync(root, { recursive: true });
});

// --- Decks, as files and as what the stand-in shows

type Value = string | number | boolean | null;
interface Series {
  readonly name: string;
  readonly categories: ReadonlyArray<Value>;
  readonly values: ReadonlyArray<Value>;
}
interface Plan {
  readonly slide: number;
  readonly workbook?: "outside" | "none";
  /** What stands around the value of an attribute, which XML leaves open. */
  readonly quote?: "'";
  readonly file: ReadonlyArray<Series>;
  /** What PowerPoint shows, when that is something else. */
  readonly shown?: ReadonlyArray<Series>;
  readonly workbookHas?: ReadonlyArray<Series>;
  readonly refuses?: boolean;
  readonly emptyTimes?: number;
  /** "Edit Data" marks the deck as changed. */
  readonly marks?: boolean;
  readonly bookChanged?: boolean;
  /** The workbook opens in an Excel that somebody else started. */
  readonly inTheirs?: boolean;
}

const SALES: ReadonlyArray<Series> = [
  { name: "North", categories: ["Q1", "Q2 & <3"], values: [1, 2.5] },
  { name: "South", categories: ["Q1", "Q2 & <3"], values: [0.1, null] },
];
const first = SALES[0] ?? { name: "", categories: [], values: [] };
const wrong: ReadonlyArray<Series> = [
  { ...first, values: [1, 99] },
  ...SALES.slice(1),
];

const escaped = (text: string) =>
  text.replaceAll("&", "&amp;").replaceAll("<", "&lt;");
const LETTERS = "BCDEFG";
/** The cells of each part of a series: the sheet has a name that needs quotes. */
const areas = (i: number, count: number) => {
  const column = LETTERS[i] ?? "";
  const last = String(count + 1);
  return {
    name: `$${column}$1`,
    categories: `$A$2:$A$${last}`,
    values: `$${column}$2:$${column}$${last}`,
  };
};

function chartXml(series: ReadonlyArray<Series>, quote: string) {
  const cache = (
    kind: "str" | "num",
    area: string,
    values: ReadonlyArray<Value>,
  ) =>
    `<c:${kind}Ref><c:f>'It''s data'!${area}</c:f><c:${kind}Cache><c:ptCount val="${String(values.length)}"/>${values
      .map((value, i) =>
        value === null
          ? ""
          : `<c:pt idx="${String(i)}"><c:v>${escaped(String(value))}</c:v></c:pt>`,
      )
      .join("")}</c:${kind}Cache></c:${kind}Ref>`;
  const all = series.map(({ name, categories, values }, i) => {
    const at = areas(i, categories.length);
    return `<c:ser><c:idx val="${String(i)}"/><c:order val="${String(i)}"/><c:tx>${cache("str", at.name, [name])}</c:tx><c:cat>${cache("str", at.categories, categories)}</c:cat><c:val>${cache("num", at.values, values)}</c:val></c:ser>`;
  });
  // PowerPoint goes by the order that each series names, and not by its place.
  return `<c:chartSpace xmlns:c="c" xmlns:r="r"><c:chart><c:plotArea><c:barChart>${all.toReversed().join("")}</c:barChart></c:plotArea></c:chart><c:externalData r:id=${quote}rId1${quote}/></c:chartSpace>`;
}

const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const relations = (...all: ReadonlyArray<readonly [string, string, string?]>) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${all.map(([kind, target, mode], i) => `<Relationship Id="rId${String(i + 1)}" Type="${OFFICE}/${kind}" Target="${target}"${mode === undefined ? "" : ` TargetMode="${mode}"`}/>`).join("")}</Relationships>`;

function deckFile(
  slides: number,
  charts: ReadonlyArray<Plan>,
  hasMacros: boolean,
): Buffer {
  const numbers = Array.from({ length: slides }, (_, i) => i + 1);
  return writeZip([
    {
      name: "_rels/.rels",
      data: relations(["officeDocument", "ppt/presentation.xml"]),
    },
    {
      name: "ppt/presentation.xml",
      data: `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="${OFFICE}"><p:sldIdLst>${numbers.map((n) => `<p:sldId id="${String(255 + n)}" r:id="rId${String(n)}"/>`).join("")}</p:sldIdLst></p:presentation>`,
    },
    {
      name: "ppt/_rels/presentation.xml.rels",
      data: relations(
        ...numbers.map(
          (n) => ["slide", `slides/slide${String(n)}.xml`] as const,
        ),
      ),
    },
    ...(hasMacros ? [{ name: "ppt/vbaProject.bin", data: "macros" }] : []),
    ...numbers.flatMap((n) => {
      const own = charts.flatMap((chart, i) =>
        chart.slide === n ? [i + 1] : [],
      );
      return [
        {
          name: `ppt/slides/slide${String(n)}.xml`,
          data: `<p:sld xmlns:r="${OFFICE}">${own.map((_, i) => `<c:chart xmlns:c="c" r:id="rId${String(i + 1)}"/>`).join("")}</p:sld>`,
        },
        {
          name: `ppt/slides/_rels/slide${String(n)}.xml.rels`,
          data: relations(
            ...own.map(
              (i) => ["chart", `../charts/chart${String(i)}.xml`] as const,
            ),
          ),
        },
      ];
    }),
    ...charts.flatMap(({ file, workbook, quote = '"' }, i) => [
      {
        name: `ppt/charts/chart${String(i + 1)}.xml`,
        data: chartXml(file, quote),
      },
      {
        name: `ppt/charts/_rels/chart${String(i + 1)}.xml.rels`,
        data: BOOKS[workbook ?? "inside"],
      },
    ]),
  ]);
}

/** The relation of a chart to its workbook. */
const BOOKS = {
  inside: relations(["package", "../embeddings/book.xlsx"]),
  outside: relations(["oleObject", "file:///D:\\book.xlsx", "External"]),
  none: relations(),
};

/** One value alone, as Excel gives one cell, and a list otherwise. */
const cellsOf = (
  series: ReadonlyArray<Series>,
): Readonly<Record<string, Value | ReadonlyArray<Value>>> =>
  Object.fromEntries<Value | ReadonlyArray<Value>>(
    series.flatMap(({ name, categories, values }, i) => {
      const at = areas(i, categories.length);
      return [
        [`It's data!${at.name}`, name],
        [`It's data!${at.categories}`, categories],
        [`It's data!${at.values}`, values],
      ];
    }),
  );

const CHARTS: Readonly<Record<string, ReadonlyArray<Plan>>> = {
  "01": [1, 2, 2].map((slide) => ({ slide, file: SALES, refuses: true })),
  "06": [{ slide: 1, file: SALES }],
  "15": [
    { slide: 2, file: SALES, workbook: "outside" },
    { slide: 2, file: SALES },
    { slide: 2, file: SALES, workbook: "outside" },
  ],
};
/** The charts of a deck, with good ones up to the number that it has to have. */
const filled = (name: string, all: ReadonlyArray<Plan>) => [
  ...all,
  ...Array.from(
    { length: Math.max(0, expectedIn(name).charts - all.length) },
    (): Plan => ({
      slide: 2,
      file: SALES,
    }),
  ),
];

interface Process {
  readonly name: string;
  readonly id: number;
  readonly started: string;
  readonly command: string;
  readonly windows: ReadonlyArray<object>;
  readonly decks: ReadonlyArray<object>;
  readonly workbooks: number;
  readonly theirs: boolean;
}
const theirs = (
  name: string,
  id: number,
  more: Partial<Process> = {},
): Process => ({
  name,
  id,
  started: "earlier",
  command: `C:\\Office\\${name}.EXE`,
  windows: [],
  decks: [],
  workbooks: 0,
  theirs: true,
  ...more,
});

const decodeWorld = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Struct({
      next: Schema.Finite,
      processes: Schema.Array(
        Schema.Struct({
          name: Schema.String,
          id: Schema.Finite,
          started: Schema.String,
          command: Schema.String,
          windows: Schema.Unknown,
          workbooks: Schema.Finite,
          theirs: Schema.optional(Schema.Boolean),
          decks: Schema.Array(
            Schema.Struct({
              path: Schema.String,
              saved: Schema.Finite,
              window: Schema.Finite,
              readOnly: Schema.Finite,
            }),
          ),
        }),
      ),
      events: Schema.Array(Schema.String),
    }),
  ),
  { onExcessProperty: "error" },
);
const decodeReport = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Struct({
      good: Schema.Boolean,
      standIn: Schema.Boolean,
      powerpoint: Schema.String,
      asked: Schema.Finite,
      of: Schema.Finite,
      damagedDeck: Schema.Unknown,
      faults: Schema.Array(Schema.String),
      notes: Schema.Array(Schema.String),
      decks: Schema.Array(
        Schema.Struct({
          deck: Schema.String,
          sha256: Schema.String,
          openedByProgram: Schema.Boolean,
          openedByDoubleClick: Schema.Boolean,
          dialogs: Schema.Array(Schema.String),
          slides: Schema.Finite,
          charts: Schema.Unknown,
          faults: Schema.Array(Schema.String),
        }),
      ),
    }),
  ),
  { onExcessProperty: "error" },
);

interface Setup {
  /** What each deck does, by its number, beside what `CHARTS` says. */
  readonly decks?: Readonly<Record<string, object>>;
  readonly charts?: Readonly<Record<string, ReadonlyArray<Plan>>>;
  /** The decks that have no other charts than those. */
  readonly exactly?: ReadonlyArray<string>;
  /** The numbers on the command line. */
  readonly only?: ReadonlyArray<string>;
  /** Those that lie in the folder. */
  readonly there?: ReadonlyArray<string>;
  readonly world?: object;
  readonly patience?: number;
  /** Stops the program as Ctrl+C does, once the stand-in has done this. */
  readonly stopAt?: string;
  readonly before?: (results: string, folder: string, standIn: string) => void;
}

const DAMAGED = {
  damaged: true,
  slides: 1,
  dialog: ["PowerPoint found a problem with content.", "Repair", "Cancel"],
};

let runs = 0;
async function check(setup: Setup = {}) {
  const own = path.join(root, String(runs++));
  const folder = path.join(own, "decks");
  const results = path.join(own, "results");
  const standIn = path.join(own, "stand-in");
  fs.mkdirSync(folder, { recursive: true });
  fs.cpSync(path.join(import.meta.dirname, "powerpoint/stand-in"), standIn, {
    recursive: true,
  });
  const world = path.join(own, "world.json");
  const charts = { ...CHARTS, ...setup.charts };
  const plans = NAMES.map((name) => {
    const number = name.slice(0, 2);
    const named = charts[number] ?? [];
    const all =
      setup.exactly?.includes(number) === true ? named : filled(name, named);
    if (setup.there?.includes(number) ?? true)
      fs.writeFileSync(
        path.join(folder, name),
        deckFile(2, all, name.endsWith("m")),
      );
    return [
      number,
      {
        slides: 2,
        charts: all.map(({ file, shown, workbookHas, ...rest }) => ({
          emptyTimes: 0,
          ...rest,
          shown: shown ?? file,
          cells: cellsOf(workbookHas ?? file),
        })),
        ...setup.decks?.[number],
      },
    ] as const;
  });
  setup.before?.(results, folder, standIn);
  fs.writeFileSync(
    path.join(standIn, "scenario.json"),
    JSON.stringify({
      later: [],
      ...setup.world,
      world: IS_WINDOWS
        ? Bun.spawnSync(["wslpath", "-w", own]).stdout.toString().trim() +
          "\\world.json"
        : world,
      decks: {
        damaged: DAMAGED,
        ...Object.fromEntries(plans),
        ...(setup.decks?.["damaged"] === undefined
          ? {}
          : { damaged: setup.decks["damaged"] }),
      },
    }),
  );
  const child = Bun.spawn(
    [
      process.execPath,
      path.join(import.meta.dirname, "powerpoint/check.ts"),
      folder,
      results,
      ...(setup.only ?? []),
    ],
    {
      env: {
        ...process.env,
        POWERPOINT_STAND_IN: standIn,
        POWERPOINT_PATIENCE: String(setup.patience ?? 60),
      },
      stdout: "pipe",
      stderr: "pipe",
    },
  );
  const { stopAt } = setup;
  if (stopAt !== undefined) {
    while (
      child.exitCode === null &&
      !(fs.existsSync(world) && fs.readFileSync(world, "utf8").includes(stopAt))
    )
      await Bun.sleep(100);
    child.kill("SIGINT");
  }
  const [out, err, code] = await Promise.all([
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
    child.exited,
  ]);
  const report = path.join(results, "report.json");
  // A folder of copies that stays is the program's to name, and the test's to delete.
  const kept = /The copies stay in (.*?)\.?$/m.exec(out)?.[1];
  if (kept !== undefined) fs.rmSync(kept, { recursive: true });
  return {
    code,
    text: out + err,
    kept,
    results,
    report: fs.existsSync(report)
      ? decodeReport(fs.readFileSync(report, "utf8"))
      : null,
    world: fs.existsSync(world)
      ? decodeWorld(fs.readFileSync(world, "utf8"))
      : { processes: [], events: [] },
  };
}
type Ran = Awaited<ReturnType<typeof check>>;
const faultsOf = ({ report }: Ran, number: string) =>
  report?.decks.find(({ deck }) => deck.startsWith(number))?.faults ?? [];
const ids = ({ world }: Ran) => world.processes.map(({ id }) => id);

// --- Before anything starts

test("all 27 decks have to be there, unless somebody names a part of them", async () => {
  const one = await check({ there: ["06"] });
  expect(one.code).toBe(2);
  expect(one.text).toContain("26 of the 27 decks aren't in");
  expect(one.text).toContain("18-macros-kept.pptm");
  expect(one.world.events).toEqual([]);
  const other = await check({ only: ["28"] });
  expect(other.code).toBe(2);
  const none = await check({ there: ["06"], only: ["07"] });
  expect(none.code).toBe(2);
});

test("a folder with somebody's files gets no results, and the files stay", async () => {
  const mine = "26-charts-edited.pdf";
  const ran = await check({
    only: ["26"],
    before: (results) => {
      fs.mkdirSync(results);
      fs.writeFileSync(path.join(results, mine), "mine");
    },
  });
  expect(ran.code).toBe(2);
  expect(ran.world.events).toEqual([]);
  expect(fs.readdirSync(ran.results)).toEqual([mine]);
  expect(fs.readFileSync(path.join(ran.results, mine), "utf8")).toBe("mine");
});

// --- With PowerShell

withShell.concurrent(
  "27 good decks pass, and nothing stays open",
  async () => {
    const ran = await check();
    expect(ran.text).toContain("27 of 27 decks have no fault.");
    expect(ran.code).toBe(0);
    expect(ran.text).toContain(
      "Charts: 29. The file, PowerPoint and the workbook agree in 24. Wrong or not checked: 0. Can't open their data, as in Microsoft's template: 3. Workbook outside of the deck: 2.",
    );
    expect(ran.text).toContain("Stand-ins took the place of Office");
    expect(ran.report).toMatchObject({ good: true, standIn: true });
    expect(ran.report?.decks.map(({ deck }) => deck)).toEqual([...NAMES]);
    expect(ran.world.processes).toEqual([]);
    expect(ran.kept).toBeUndefined();
    // Each deck was opened both ways, the one with macros too, without the repair, the macros and the alerts.
    for (const name of NAMES) {
      expect(ran.world.events).toContain(
        `open ${name} repair=0 macros=3 alerts=1`,
      );
      expect(ran.world.events).toContain(`double-click ${name}`);
      expect(
        fs
          .readdirSync(path.join(ran.results, path.parse(name).name))
          .toSorted(),
      ).toEqual(["slide-01.png", "slide-02.png"]);
    }
    // Nobody asks for data that lies outside of the deck.
    expect(
      ran.world.events.filter((event) => event.startsWith("edit data 15")),
    ).toHaveLength(4);
  },
  SECONDS,
);

withShell.concurrent(
  "a part of the decks is named in the answer",
  async () => {
    const ran = await check({ only: ["6", "18"], there: ["06", "18"] });
    expect(ran.code).toBe(0);
    expect(ran.text).toContain("2 of 2 decks have no fault");
    expect(ran.text).toContain("Only these of the 27 were named: 06, 18");
  },
  SECONDS,
);

withShell.concurrent(
  "an open PowerPoint or Excel stops the program before it does anything",
  async () => {
    for (const name of ["POWERPNT", "EXCEL"]) {
      const ran = await check({
        only: ["06"],
        world: { processes: [theirs(name, 77)] },
      });
      expect(ran.code).toBe(2);
      expect(ran.text).toContain(`${name} with the ID 77`);
      expect(ran.world.events).toEqual([]);
      expect(fs.existsSync(ran.results)).toBe(false);
    }
  },
  SECONDS,
);

withShell.concurrent(
  "a PowerPoint that somebody starts in the same moment stays as it is",
  async () => {
    const ran = await check({ only: ["06"], world: { somebodyStarts: true } });
    expect(ran.code).toBe(2);
    expect(ran.world.events).toHaveLength(1);
    expect(ran.world.processes).toHaveLength(1);
  },
  SECONDS,
);

withShell.concurrent(
  "only the Excel behind the charts ends, also when it has to be stopped",
  async () => {
    for (const excelStays of [false, true]) {
      const ran = await check({
        only: ["06"],
        world: {
          excelStays,
          later: [theirs("EXCEL", 78, { workbooks: 1 }), theirs("EXCEL", 79)],
        },
      });
      expect(ran.text).toContain("1 of 1 decks have no fault");
      expect(ran.code).toBe(0);
      expect(ids(ran)).toEqual([78, 79]);
      expect(ran.text).toContain("EXCEL with the ID 78 started meanwhile.");
      expect(ran.world.events.join("\n")).toMatch(
        excelStays ? /EXCEL \d{4} stopped/ : /EXCEL \d{4} quit/,
      );
    }
  },
  SECONDS,
);

withShell.concurrent(
  "a PowerPoint without a window that doesn't end is stopped",
  async () => {
    const ran = await check({
      only: ["07"],
      world: { powerpointStays: true },
    });
    expect(ran.code).toBe(0);
    expect(ran.world.processes).toEqual([]);
    expect(ran.world.events.join("\n")).toMatch(/POWERPNT \d+ stopped/);
  },
  SECONDS,
);

withShell.concurrent(
  "a deck in somebody else's PowerPoint stays open there, with its changes",
  async () => {
    // The second one has another deck open, whose name only contains the one that is looked for.
    for (const command of [
      '"C:\\Office\\POWERPNT.EXE"',
      '"C:\\Office\\POWERPNT.EXE" "C:\\07-smartart-copied.pptx (1).pptx"',
    ]) {
      const ran = await check({
        only: ["07"],
        decks: { "07": { theirs: command, changed: true } },
      });
      expect(ran.code).toBe(1);
      expect(faultsOf(ran, "07").join()).toContain("can't show to be its own");
      expect(ran.world.processes).toHaveLength(1);
      expect(ran.world.processes[0]?.decks).toHaveLength(1);
      expect(ran.world.events.at(-1)).toMatch(/^POWERPNT \d+ started$/);
      expect(ran.kept).toBeDefined();
    }
  },
  SECONDS,
);

withShell.concurrent(
  "a deck that somebody changed after the double-click stays open, and the others go on",
  async () => {
    const ran = await check({
      only: ["07", "08"],
      decks: { "07": { changed: true } },
    });
    expect(ran.code).toBe(1);
    expect(ran.text).toContain("somebody changed this deck");
    expect(faultsOf(ran, "08")).toEqual([]);
    expect(
      ran.world.processes.flatMap(({ decks }) =>
        decks.map((deck) =>
          path.win32.basename(deck.path.replaceAll("/", "\\")),
        ),
      ),
    ).toEqual(["07-smartart-copied.pptx"]);
  },
  SECONDS,
);

withShell.concurrent(
  "a damaged deck is a fault with the words of its dialog",
  async () => {
    const ran = await check({
      only: ["07", "08"],
      decks: { "07": DAMAGED },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "07")).toEqual([
      "it didn't open",
      "PowerPoint could not open the file. (0x80004005)",
      "by a double-click: it didn't open",
      "by a double-click: PowerPoint showed: Microsoft PowerPoint | PowerPoint found a problem with content. | Repair | Cancel",
    ]);
    expect(faultsOf(ran, "08")).toEqual([]);
    expect(ran.world.processes).toEqual([]);
  },
  SECONDS,
);

withShell.concurrent(
  "a dialog over a deck that opens is a fault, and so is a deck that never comes up",
  async () => {
    const ran = await check({
      only: ["07", "08"],
      decks: {
        "07": { dialog: ["A font is missing."] },
        "08": { never: true },
      },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "07").join()).toContain("A font is missing.");
    expect(faultsOf(ran, "08").join()).toContain("didn't come up");
    expect(ran.world.processes).toEqual([]);
  },
  SECONDS,
);

withShell.concurrent(
  "nothing counts when the damaged deck of the program itself isn't noticed",
  async () => {
    const ran = await check({
      only: ["07"],
      decks: { damaged: { slides: 1 } },
    });
    expect(ran.code).toBe(1);
    expect(ran.text).toContain("A program opened the deck that was damaged");
    expect(ran.text).toContain("damaged for this check showed no dialog");
  },
  SECONDS,
);

withShell.concurrent(
  "a deck with macros is only double-clicked where the settings keep them off",
  async () => {
    const click = "double-click 18-macros-kept.pptm";
    for (const macros of [
      { warnings: [1] },
      { warnings: [3] },
      { warnings: [2, 1] },
      { unreadable: true },
      { trusted: [{ path: "HERE", below: true }] },
    ]) {
      const ran = await check({ only: ["18"], world: { macros } });
      const why = JSON.stringify(macros);
      expect(ran.code, why).toBe(1);
      expect(faultsOf(ran, "18").join(), why).toContain("it wasn't checked");
      expect(ran.world.events, why).not.toContain(click);
    }
    for (const macros of [
      { warnings: [2, 4] },
      // The copies are in a folder of this one.
      { trusted: [{ path: "HERE", below: false }] },
    ]) {
      const ran = await check({ only: ["18"], world: { macros } });
      expect(ran.code, JSON.stringify(macros)).toBe(0);
      expect(ran.world.events).toContain(click);
    }
  },
  SECONDS,
);

withShell.concurrent(
  "a number that differs in PowerPoint or in the workbook is named",
  async () => {
    const ran = await check({
      only: ["06"],
      charts: {
        "06": [
          { slide: 1, file: SALES, shown: wrong },
          { slide: 1, file: SALES },
          { slide: 2, file: SALES, workbookHas: wrong },
        ],
      },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "06")).toEqual([
      "slide 1, chart 1: series 1, value 2: 2.5 in the file, 99 in PowerPoint and 2.5 in the workbook",
      "slide 2, chart 1: series 1, value 2: 2.5 in the file, 2.5 in PowerPoint and 99 in the workbook",
    ]);
    expect(ran.text).toContain("agree in 3. Wrong or not checked: 2.");
  },
  SECONDS,
);

withShell.concurrent(
  "a chart without any series is asked again after 2 seconds, and that is reported",
  async () => {
    const ran = await check({
      only: ["06", "26"],
      charts: {
        "06": [{ slide: 1, file: SALES, emptyTimes: 1 }],
        "26": [{ slide: 1, file: SALES, shown: [] }],
      },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "06")).toEqual([]);
    expect(ran.text).toMatch(/note {3}06-.*asked again after 2 seconds/);
    expect(faultsOf(ran, "26")).toEqual([
      "slide 1, chart 1: PowerPoint shows 0 series, also when it was asked again after 2 seconds, and the file has 2",
    ]);
  },
  SECONDS,
);

withShell.concurrent(
  "a chart that doesn't open its data is only expected in deck 01",
  async () => {
    const ran = await check({
      only: ["06"],
      charts: { "06": [{ slide: 1, file: SALES, refuses: true }] },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "06").join()).toContain("0xB0D7019E");
  },
  SECONDS,
);

withShell.concurrent(
  "an answer about another file than the one in the folder doesn't count",
  async () => {
    const ran = await check({
      only: ["07"],
      world: { replaces: "07-smartart-copied.pptx" },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "07").join()).toContain("isn't the file that was");
  },
  SECONDS,
);

withShell.concurrent(
  "a deck that ends PowerPoint is a fault, and the ones after it are checked",
  async () => {
    const ran = await check({
      only: ["06", "07", "08"],
      decks: { "07": { ends: true } },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "07").join()).toContain("PowerPoint ended");
    expect(faultsOf(ran, "06")).toEqual([]);
    expect(faultsOf(ran, "08")).toEqual([]);
    expect(ran.world.processes).toEqual([]);
  },
  SECONDS,
);

withShell.concurrent(
  "a PowerPoint that hangs is ended, and the decks after that one are checked",
  async () => {
    const ran = await check({
      only: ["06", "07", "08"],
      decks: { "07": { hangs: true } },
      world: { later: [theirs("EXCEL", 78, { workbooks: 1 })] },
      patience: 30,
    });
    expect(ran.code).toBe(1);
    expect(ran.text).toContain("gave no answer for 30 seconds");
    expect(faultsOf(ran, "07")).toContain("it wasn't checked");
    expect(faultsOf(ran, "08")).toEqual([]);
    expect(ids(ran)).toEqual([78]);
  },
  SECONDS,
);

withShell.concurrent(
  "somebody who stops the program gets no open PowerPoint or Excel",
  async () => {
    const ran = await check({
      only: ["06", "07"],
      decks: { "07": { hangs: true } },
      stopAt: "open 07",
    });
    expect(ran.code).toBe(1);
    expect(ran.text).toContain("Somebody stopped this program.");
    expect(ran.world.processes).toEqual([]);
    expect(ran.world.events).not.toContain("double-click damaged.pptx");
  },
  SECONDS,
);

// --- What the reviews of this program found

withShell.concurrent(
  "a lost chart and a lost workbook are faults",
  async () => {
    const good: Plan = { slide: 1, file: SALES };
    for (const [charts, fault] of [
      [[], "its file has 0 charts"],
      [Array.from({ length: 7 }, () => good), "its file has 7 charts"],
      [[{ ...good, workbook: "none" }], "names no workbook"],
      [[{ ...good, workbook: "outside" }], "outside of the deck"],
      // The same relation in the other quotes is there, and its workbook is compared.
      [[{ ...good, quote: "'", workbookHas: wrong }], "99 in the workbook"],
      [[{ ...good, workbookHas: [{ ...first, values: [true, 2.5] }] }], "true"],
      [
        [{ slide: 1, file: [{ ...first, values: [null, null] }] }],
        "the file has no values",
      ],
    ] satisfies ReadonlyArray<readonly [ReadonlyArray<Plan>, string]>) {
      const ran = await check({
        only: ["25"],
        charts: { "25": charts },
        ...(fault.startsWith("its file") ? { exactly: ["25"] } : {}),
      });
      expect(ran.code, fault).toBe(1);
      expect(faultsOf(ran, "25").join("\n")).toContain(fault);
    }
  },
  SECONDS,
);

withShell.concurrent(
  "a deck that changed under the program stays open, and the others go on",
  async () => {
    const ran = await check({
      only: ["26", "27"],
      charts: { "26": [{ slide: 1, file: SALES, marks: true }] },
    });
    expect(ran.code).toBe(1);
    expect(ran.text).toMatch(
      /unchanged before "Edit Data" of slide 1, chart 1/,
    );
    expect(ran.text).toMatch(/left open: .*26-charts-edited\.pptx: somebody/);
    expect(faultsOf(ran, "27")).toEqual([]);
    expect(ran.world.processes.flatMap(({ decks }) => decks)).toHaveLength(1);
    expect(ran.world.events.join()).not.toContain("closed with a deck");
    expect(ran.kept).toBeDefined();
  },
  SECONDS,
);

withShell.concurrent(
  "a changed workbook and one in somebody else's Excel stay open",
  async () => {
    const changed = await check({
      only: ["26"],
      charts: { "26": [{ slide: 1, file: SALES, bookChanged: true }] },
    });
    expect(changed.code).toBe(1);
    expect(changed.text).toContain("somebody changed its workbook");
    expect(changed.world.processes.map(({ workbooks }) => workbooks)).toEqual([
      1,
    ]);
    const other = await check({
      only: ["26"],
      charts: { "26": [{ slide: 1, file: SALES, inTheirs: true }] },
      world: { later: [theirs("EXCEL", 78)] },
    });
    expect(other.code).toBe(1);
    expect(other.text).toContain("can't show to be its own");
    expect(other.world.processes).toMatchObject([{ id: 78, workbooks: 1 }]);
  },
  SECONDS,
);

withShell.concurrent(
  "a deck that the program didn't ask for stays open",
  async () => {
    const ran = await check({
      only: ["07"],
      decks: { "07": { opensOther: true } },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "07").join()).toContain("opened another file");
    const open = ran.world.processes.flatMap(({ decks }) =>
      decks.map((deck) => deck.path),
    );
    expect(open).toHaveLength(1);
    expect(open.join()).toMatch(/07-smartart-copied\.pptx \(1\)\.pptx$/);
  },
  SECONDS,
);

withShell.concurrent(
  "an Excel that holds somebody's workbook or doesn't answer stays, also after a hang",
  async () => {
    const hang = await check({
      only: ["06", "07"],
      decks: { "07": { hangs: true, othersWorkbook: true } },
      patience: 30,
    });
    expect(hang.code).toBe(1);
    expect(hang.text).toMatch(/left open: EXCEL .*1 workbooks are still open/);
    expect(hang.world.processes.map(({ workbooks }) => workbooks)).toEqual([1]);
    const silent = await check({ only: ["06"], world: { excelSilent: true } });
    expect(silent.code).toBe(1);
    expect(silent.text).toContain("didn't say which workbooks are open");
    expect(silent.world.processes.map(({ name }) => name)).toEqual(["EXCEL"]);
  },
  SECONDS,
);

withShell.concurrent(
  "a PowerPoint that doesn't say what is open in it isn't stopped",
  async () => {
    const ran = await check({
      only: ["07"],
      world: { powerpointStays: true, powerpointHidden: true },
    });
    expect(ran.code).toBe(1);
    expect(ran.text).toContain("didn't say which decks are open");
    expect(ran.world.events.join()).not.toMatch(/POWERPNT \d+ stopped/);
  },
  SECONDS,
);

withShell.concurrent(
  "a PowerPoint that ends just after a deck came up hasn't opened it",
  async () => {
    const ran = await check({
      only: ["07", "08"],
      decks: { "07": { crashes: true } },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "07").join()).toContain("was gone again");
    expect(faultsOf(ran, "08")).toEqual([]);
  },
  SECONDS,
);

withShell.concurrent(
  "a dialog that can't be read leaves no PowerPoint behind",
  async () => {
    const ran = await check({
      only: ["07"],
      decks: { "07": { dialog: ["A font is missing."] } },
      world: { wordsFail: true },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "07").join()).toContain("The window gave no words.");
    expect(ran.world.processes).toEqual([]);
  },
  SECONDS,
);

withShell.concurrent(
  "a job that breaks off in its own clean-up leaves nothing behind",
  async () => {
    const ran = await check({
      only: ["06", "07", "08"],
      decks: { "07": { listFails: true } },
    });
    expect(ran.code).toBe(1);
    expect(ran.text).toContain("Windows gave no list of its processes");
    expect(faultsOf(ran, "08")).toEqual([]);
    expect(ran.world.processes).toEqual([]);
  },
  SECONDS,
);

withShell.concurrent(
  "a deck that can't be read is a fault, and the others are checked",
  async () => {
    const ran = await check({
      only: ["07", "08"],
      decks: { "07": DAMAGED },
      before: (_, folder) => {
        fs.writeFileSync(path.join(folder, "07-smartart-copied.pptx"), "no");
      },
    });
    expect(ran.code).toBe(1);
    expect(faultsOf(ran, "07").join()).toContain("its file can't be read");
    expect(faultsOf(ran, "08")).toEqual([]);
  },
  SECONDS,
);

test("a stand-in without its Windows never gets the real one", async () => {
  const ran = await check({
    only: ["07"],
    before: (_, __, standIn) => {
      fs.rmSync(path.join(standIn, "windows.ps1"));
    },
  });
  expect(ran.code).toBe(2);
  expect(ran.text).toContain("The stand-in has no windows.ps1");
});

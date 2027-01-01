/**
 * `tests/powerpoint/open.ts` with stand-ins for PowerPoint, Excel and Windows, from its command to its report. Each test has a folder, decks
 * and a world of its own. Nothing here can reach the real Office: the stand-ins take the place of the only file that does.
 */
import { afterAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { Schema } from "effect";
import { NAMES, ROWS } from "./powerpoint/decks.ts";
import { writeZip } from "./zip.ts";

const HERE = path.join(import.meta.dirname, "powerpoint");
const WINDOWS = "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe";
/** `STAND_INS=windows` runs the tests with the PowerShell 5.1 that the real check uses, where there is one. */
const onWindows =
  process.env["STAND_INS"] === "windows" && fs.existsSync(WINDOWS);
const powershell = onWindows ? WINDOWS : Bun.which("pwsh");
/** Only a computer of one's own may lack PowerShell. In CI the tests fail then. */
const skip = powershell === null && process.env["CI"] === undefined;

// --- Made-up decks ----------------------------------------------------------------------------------------------

type Parts = Map<string, string>;
const MAIN = "http://schemas.openxmlformats.org/";
const KIND = `${MAIN}officeDocument/2006/relationships`;
const links = (...all: ReadonlyArray<readonly [string, string, string?]>) =>
  `<Relationships xmlns="${MAIN}package/2006/relationships">${all
    .map(
      ([kind, target, mode]) =>
        `<Relationship Id="${kind}${/\d*(?=\.\w+$|$)/.exec(target)?.[0] ?? ""}" Type="${KIND}/${kind}" Target="${target}"${mode ?? ""}/>`,
    )
    .join("")}</Relationships>`;

/** The numbers of the series of every made-up chart. */
const SERIES = [
  { name: "North", column: "B", values: [1, 2.5, 3] },
  { name: "South", column: "C", values: [0.1, -20, 3e10] },
];
const chartXml = `<c:chartSpace xmlns:c="${MAIN}drawingml/2006/chart" xmlns:r="${KIND}"><c:chart><c:plotArea><c:barChart>${SERIES.map(
  ({ name, column, values }) =>
    `<c:ser><c:tx><c:strRef><c:f>'My data'!$${column}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${name}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:val><c:numRef><c:f>'My data'!$${column}$2:$${column}$4</c:f><c:numCache><c:ptCount val="3"/>${values
      .map(
        (value, i) =>
          `<c:pt idx="${String(i)}"><c:v>${String(value)}</c:v></c:pt>`,
      )
      .join("")}</c:numCache></c:numRef></c:val></c:ser>`,
).join(
  "",
)}</c:barChart></c:plotArea></c:chart><c:externalData r:id="package1"/></c:chartSpace>`;
const sheetXml = (rows: ReadonlyArray<string>) =>
  `<worksheet xmlns="${MAIN}spreadsheetml/2006/main"><sheetData>${rows.join("")}</sheetData></worksheet>`;
const ROWS_OF_SHEET = [
  `<row r="1">${SERIES.map(({ name, column }) => `<c r="${column}1" t="inlineStr"><is><t>${name}</t></is></c>`).join("")}</row>`,
  ...[0, 1, 2].map(
    (i) =>
      `<row r="${String(i + 2)}">${SERIES.map(({ column, values }) => `<c r="${column}${String(i + 2)}"><v>${String(values[i])}</v></c>`).join("")}</row>`,
  ),
];
const workbook = (sheet: string) =>
  writeZip([
    { name: "_rels/.rels", data: links(["officeDocument", "xl/workbook.xml"]) },
    {
      name: "xl/workbook.xml",
      data: `<workbook xmlns="${MAIN}spreadsheetml/2006/main" xmlns:r="${KIND}"><sheets><sheet name="My data" sheetId="1" r:id="worksheet1"/></sheets></workbook>`,
    },
    {
      name: "xl/_rels/workbook.xml.rels",
      data: links(["worksheet", "worksheets/sheet1.xml"]),
    },
    { name: "xl/worksheets/sheet1.xml", data: sheet },
  ]).toString("latin1");

/** A deck with two slides, and all of its charts on the second. Workbooks are in it as Latin-1. */
function partsOf(row: number): Parts {
  const only = (when: boolean, name: string, data: string) =>
    when ? [[name, data] as const] : [];
  const { charts = 0, outside = 0 } = ROWS[row] ?? {};
  const numbers = Array.from({ length: charts }, (_, i) => i + 1);
  const slide = (inside: string) =>
    `<p:sld xmlns:p="${MAIN}presentationml/2006/main" xmlns:c="${MAIN}drawingml/2006/chart" xmlns:r="${KIND}"><p:cSld><p:spTree>${inside}</p:spTree></p:cSld></p:sld>`;
  return new Map([
    ["_rels/.rels", links(["officeDocument", "ppt/presentation.xml"])],
    [
      "ppt/presentation.xml",
      `<p:presentation xmlns:p="${MAIN}presentationml/2006/main" xmlns:r="${KIND}"><p:sldIdLst><p:sldId id="256" r:id="slide1"/><p:sldId id="257" r:id="slide2"/></p:sldIdLst></p:presentation>`,
    ],
    [
      "ppt/_rels/presentation.xml.rels",
      links(["slide", "slides/slide1.xml"], ["slide", "slides/slide2.xml"]),
    ],
    ["ppt/slides/slide1.xml", slide("")],
    [
      "ppt/slides/slide2.xml",
      slide(numbers.map((n) => `<c:chart r:id="chart${String(n)}"/>`).join("")),
    ],
    [
      "ppt/slides/_rels/slide2.xml.rels",
      links(
        ...numbers.map(
          (n) => ["chart", `../charts/chart${String(n)}.xml`] as const,
        ),
      ),
    ],
    ...numbers.flatMap((n): Array<[string, string]> => [
      [`ppt/charts/chart${String(n)}.xml`, chartXml],
      [
        `ppt/charts/_rels/chart${String(n)}.xml.rels`,
        n <= outside
          ? links([
              "package",
              "file:///C:/book1.xlsx",
              ' TargetMode="External"',
            ])
          : links(["package", `../embeddings/book1.xlsx`]),
      ],
    ]),
    ...only(
      charts > outside,
      "ppt/embeddings/book1.xlsx",
      workbook(sheetXml(ROWS_OF_SHEET)),
    ),
    ...only((NAMES[row] ?? "").endsWith("m"), "ppt/vbaProject.bin", "macros"),
  ]);
}
const packed = (parts: Parts) =>
  writeZip(
    [...parts].map(([name, data]) => ({
      name,
      data: name.endsWith(".xlsx") ? Buffer.from(data, "latin1") : data,
    })),
  );

interface ShownChart {
  readonly slide: number;
  readonly index: number;
  code: string;
  cells: Array<{ sheet: string; area: string; values: Array<string> }>;
  series: Array<{ name: string; values: Array<string> }>;
}
const change = (
  parts: Parts,
  name: string,
  from: string | RegExp,
  to: string,
) => {
  const old = parts.get(name) ?? "";
  const made = old.replace(from, to);
  expect(made).not.toBe(old);
  parts.set(name, made);
};
/** What the stand-ins show for a deck. */
function shownOf(row: number) {
  const { charts = 0, closed = false } = ROWS[row] ?? {};
  return {
    slides: 2,
    charts: Array.from({ length: charts }, (_, index): ShownChart => ({
      slide: 2,
      index,
      code: closed ? "B0D7019E" : "",
      cells: SERIES.flatMap(({ name, column, values }) => [
        {
          sheet: "My data",
          area: `$${column}$1`,
          values: [`t:${name}`],
        },
        {
          sheet: "My data",
          area: `$${column}$2:$${column}$4`,
          values: values.map((value) => `n:${String(value)}`),
        },
      ]),
      series: SERIES.map(({ name, values }) => ({
        name,
        values: values.map((value) => `n:${String(value)}`),
      })),
    })),
  };
}

// --- One run ----------------------------------------------------------------------------------------------------

/** A row or the whole of the world, of which a test looks at these fields only. */
const some = <F extends Schema.Struct.Fields>(fields: F) =>
  Schema.StructWithRest(Schema.Struct(fields), [
    Schema.Record(Schema.String, Schema.Unknown),
  ]);
const World = Schema.fromJsonString(
  some({
    processes: Schema.Array(some({ id: Schema.Finite, kind: Schema.String })),
    decks: Schema.Array(some({ path: Schema.String })),
    books: Schema.Array(some({ name: Schema.String })),
    log: Schema.Array(Schema.String),
  }),
);

interface Case {
  /** The numbers of the decks in the folder, and what `--only` names. */
  readonly decks?: ReadonlyArray<number>;
  readonly all?: boolean;
  /** PowerShell for `Invoke-Scenario $event $count $what`. */
  readonly scenario?: string;
  /** The world before the run. */
  readonly world?: Readonly<Record<string, unknown>>;
  readonly parts?: (parts: Parts, row: number) => void;
  readonly shown?: (charts: Array<ShownChart>, row: number) => void;
  readonly pace?: Readonly<Record<string, number>>;
  readonly before?: (place: Place) => void;
  readonly during?: (place: Place, child: Bun.Subprocess) => Promise<void>;
}
interface Place {
  readonly root: string;
  readonly decks: string;
  readonly results: string;
  readonly temp: string;
  readonly standIns: string;
}

const roots: Array<string> = [];
// Deleting them on a disk of Windows takes longer than the usual limit.
afterAll(() => {
  for (const root of roots) fs.rmSync(root, { recursive: true, force: true });
}, 120_000);
/** Windows has to reach the folder too. */
const base = () =>
  onWindows
    ? Bun.spawnSync([
        "wslpath",
        "-u",
        Bun.spawnSync(
          [WINDOWS, "-NoProfile", "-Command", "[IO.Path]::GetTempPath()"],
          { cwd: "/mnt/c/Windows" },
        )
          .stdout.toString()
          .trim(),
      ])
        .stdout.toString()
        .trim()
    : tmpdir();

async function open(one: Case) {
  const root = fs.mkdtempSync(path.join(base(), "office-blood-test-"));
  roots.push(root);
  const place: Place = {
    root,
    decks: path.join(root, "decks"),
    results: path.join(root, "results"),
    temp: path.join(root, "temp"),
    standIns: path.join(root, "stand-ins"),
  };
  for (const folder of [place.decks, place.temp, place.standIns])
    fs.mkdirSync(folder);
  const chosen = one.decks ?? [27];
  const shown: Record<string, unknown> = {
    "damaged.pptx": { slides: 2, charts: [] },
  };
  for (const number of chosen) {
    const name = NAMES[number - 1] ?? "";
    const parts = partsOf(number - 1);
    one.parts?.(parts, number);
    fs.writeFileSync(path.join(place.decks, name), packed(parts));
    const deck = shownOf(number - 1);
    one.shown?.(deck.charts, number);
    shown[name] = deck;
  }
  const write = (name: string, value: unknown) => {
    fs.writeFileSync(path.join(place.temp, name), JSON.stringify(value));
  };
  write("decks.json", shown);
  if (one.world !== undefined) write("world.json", one.world);
  if (one.scenario !== undefined)
    fs.writeFileSync(
      path.join(place.temp, "scenario.ps1"),
      `function Invoke-Scenario($event, $count, $what) {\n${one.scenario}\n}\n`,
    );
  fs.copyFileSync(
    path.join(HERE, "stand-ins/office.ps1"),
    path.join(place.standIns, "office.ps1"),
  );
  fs.writeFileSync(
    path.join(place.standIns, "host.json"),
    JSON.stringify({
      powershell: [
        powershell,
        "-NoProfile",
        "-NonInteractive",
        ...(onWindows ? ["-ExecutionPolicy", "Bypass"] : []),
      ],
      temp: place.temp,
      windows: onWindows,
      pace: {
        step: 60,
        clean: 30,
        open: 2,
        look: 0.1,
        again: 0.05,
        poll: 0.05,
        ...one.pace,
      },
    }),
  );
  one.before?.(place);
  const child = Bun.spawn(
    [
      process.execPath,
      "--no-env-file",
      path.join(HERE, "open.ts"),
      place.decks,
      place.results,
      "--stand-ins",
      place.standIns,
      ...(one.all === true ? [] : ["--only", chosen.join(",")]),
    ],
    { stdout: "pipe", stderr: "pipe", stdin: "ignore" },
  );
  const [out, err] = await Promise.all([
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
    one.during?.(place, child),
  ]);
  const code = await child.exited;
  const file = path.join(place.temp, "world.json");
  const world = fs.existsSync(file)
    ? Schema.decodeSync(World, { onExcessProperty: "error" })(
        fs.readFileSync(file, "utf8"),
      )
    : { processes: [], decks: [], books: [], log: [] };
  const said = out + err;
  // Whatever else a test looks at, nothing of anybody may get lost.
  expect(
    world.log.filter((line) => line.includes("LOST")),
    said,
  ).toEqual([]);
  return {
    place,
    code,
    said,
    world,
    /** The folders of runs that are still there. */
    kept: fs
      .readdirSync(place.temp)
      .filter((name) => name.startsWith("office-blood-")),
  };
}

const check = (name: string, run: () => Promise<void>) => {
  test.skipIf(skip)(name, run, 240_000);
};
/** A run that ends without a fault and leaves nothing open. */
function expectGood({
  code,
  said,
  world,
  kept,
}: Awaited<ReturnType<typeof open>>) {
  expect(said).not.toContain("FAULT");
  expect(code, said).toBe(0);
  expect(world.processes).toEqual([]);
  expect(kept).toEqual([]);
}
const mine = (said: string) =>
  said.split("\n").filter((line) => line.includes("stays open"));

// --- What a good run is -----------------------------------------------------------------------------------------

check(
  "all 27 decks are opened in both ways, and each chart is compared",
  async () => {
    const ran = await open({ decks: NAMES.map((_, i) => i + 1), all: true });
    expectGood(ran);
    expect(ran.said).toContain(
      "27 of 27 decks opened without a repair, and 27 of 27 by a double-click.",
    );
    expect(ran.said).toContain("24 of 29 charts have the same numbers");
    expect(ran.said).toContain("2 more have their workbook outside");
    expect(ran.said).toContain(`3 more don't open "Edit Data"`);
    expect(ran.said).toContain("PowerPoint found a problem with content.");
    expect(fs.readdirSync(ran.place.results).toSorted()).toEqual(
      [
        ...NAMES.map((name) => `${path.parse(name).name}.pdf`),
        "report.json",
      ].toSorted(),
    );
  },
);

check(
  "a chart that came back without series is asked again, and that is said",
  async () => {
    const once = await open({ world: { noSeries: 1 } });
    expectGood(once);
    expect(once.said).toContain("was asked again and then had them");
  },
);
check("a chart without series the second time too is a fault", async () => {
  const twice = await open({ world: { noSeries: 2 } });
  expect(twice.code).toBe(1);
  expect(twice.said).toContain("was asked again and again had none");
});

// --- Calls that are refused -------------------------------------------------------------------------------------

check(
  "a deck that is missing is a fault, unless somebody named the others",
  async () => {
    const { code, said } = await open({ decks: [24], all: true });
    expect(code).toBe(1);
    expect(said.match(/The deck is missing/g)).toHaveLength(26);
    expect(said).toContain("1 of 27 decks opened");
  },
);
check(
  "a folder with somebody's files gets no results, and nothing is opened",
  async () => {
    const { code, place, world } = await open({
      before: ({ results }) => {
        fs.mkdirSync(results);
        fs.writeFileSync(path.join(results, "27-golden-charts.pdf"), "mine");
      },
    });
    expect(code).toBe(2);
    expect(fs.readdirSync(place.results)).toEqual(["27-golden-charts.pdf"]);
    expect(world.log).toEqual([]);
  },
);
for (const name of ["office.ps1", "host.json"])
  check(`stand-ins without ${name} never lead to the real Office`, async () => {
    const { code, said, world } = await open({
      before: ({ standIns }) => {
        fs.rmSync(path.join(standIns, name));
      },
    });
    expect(code).toBe(2);
    expect(said).toContain(`has no ${name}`);
    expect(world.log).toEqual([]);
  });
check("stand-ins that lack a part of Office stop the check", async () => {
  const { code, said, world, kept } = await open({
    before: ({ standIns }) => {
      fs.appendFileSync(
        path.join(standIns, "office.ps1"),
        "\nRemove-Item function:Start-ByDoubleClick\n",
      );
    },
  });
  expect(code).toBe(1);
  expect(said).toContain("has no Start-ByDoubleClick");
  expect(world.log).toEqual([]);
  expect(kept).toEqual([]);
});
const EXCEL = {
  id: 7,
  kind: "Excel",
  started: "1",
  command: "EXCEL.EXE",
  windows: [],
};
check(
  "an Excel that is open before keeps the check from starting",
  async () => {
    const { code, said, world, kept } = await open({
      world: { processes: [EXCEL] },
    });
    expect(code).toBe(3);
    expect(said).toContain("Excel (process 7) is open");
    expect(world.processes.map(({ id }) => id)).toEqual([7]);
    expect(kept).toEqual([]);
  },
);

// --- Other programs ---------------------------------------------------------------------------------------------

check(
  "a hidden Excel of another program stays, and that is no fault",
  async () => {
    const { code, said, world } = await open({
      scenario: `if ($event -eq 'opened' -and $count -eq 1) { [void](Add-Process 'Excel' 'EXCEL.EXE /automation -Embedding') }`,
    });
    expect(code, said).toBe(0);
    expect(said).toContain("didn't start it and left it alone");
    expect(world.processes).toHaveLength(1);
  },
);
check(
  "a PowerPoint of somebody with the same deck open keeps its deck",
  async () => {
    const { code, said, world } = await open({
      scenario: `if ($event -eq 'click' -and $count -eq 1) { $script:world.noClick = $true; $one = Add-Process 'PowerPoint' 'POWERPNT.EXE' (New-Frame 'mine'); Add-Deck $one.id $what 0 }`,
    });
    expect(code).toBe(1);
    expect(said).toContain("no PowerPoint came up for it");
    expect(world.decks).toHaveLength(1);
    expect(said).toContain("PowerPoint (process");
  },
);
for (const moment of ["open", "click"])
  check(
    `a deck whose name only begins like ours stays (${moment})`,
    async () => {
      const { code, said, world } = await open({
        scenario:
          moment === "open"
            ? `if ($event -eq 'open' -and $count -eq 1) { $script:world.opensInstead = "$what (1).pptx" }; if ($event -eq 'opened') { $script:world.opensInstead = $null }`
            : `if ($event -eq 'clicked' -and $count -eq 1) { $script:world.decks[-1].path = "$what (1).pptx" }`,
      });
      expect(code).toBe(1);
      expect(
        world.decks.map((deck) =>
          path.basename(deck.path.replaceAll("\\", "/")),
        ),
      ).toEqual(["27-golden-charts.pptx (1).pptx"]);
      expect(said).toContain("27-golden-charts.pptx (1).pptx");
    },
  );
check(
  "a workbook that opens in an Excel from before is closed nowhere",
  async () => {
    const { code, said, world } = await open({
      scenario: `if ($event -eq 'opened' -and $count -eq 1) { $script:world.useExcel = (Add-Process 'Excel' 'EXCEL.EXE').id }`,
    });
    expect(code).toBe(1);
    expect(said).toContain("that ran before");
    expect(world.books).toHaveLength(2);
    expect(world.log).not.toContain("closed 27-golden-charts.pptx (1).pptx");
  },
);
check(
  "a PowerPoint that somebody opens between two decks is left, and the next deck isn't opened in it",
  async () => {
    const { code, said, world } = await open({
      decks: [24, 27],
      scenario: `if ($event -eq 'closed deck' -and $count -eq 2) { $script:world.then = $true }
if ($event -eq 'list' -and $script:world.then -and -not (Get-Running 'PowerPoint').Count) { $script:world.then = $false; $one = Add-Process 'PowerPoint' 'POWERPNT.EXE'; Add-Deck $one.id 'C:\\mine.pptx' 0 }`,
    });
    expect(code).not.toBe(0);
    expect(said).toContain("this check didn't start it");
    expect(world.decks.map((deck) => deck.path)).toEqual(["C:\\mine.pptx"]);
  },
);

// --- What is open when it ends ----------------------------------------------------------------------------------

check(
  "a workbook that opens during the last question keeps Excel open",
  async () => {
    const { code, said, world } = await open({
      scenario: `if ($event -eq 'closed deck' -and $count -eq 1) { $script:world.soon = $true }
if ($event -eq 'count books' -and $script:world.soon) { $script:world.soon = $false; Add-Book $what 'Mine.xlsx' $false }`,
    });
    expect(code).toBe(1);
    expect(mine(said).join("\n")).toContain("Mine.xlsx");
    expect(world.books.map((book) => book.name)).toEqual(["Mine.xlsx"]);
  },
);
check(
  "a workbook of another program in our Excel stays open when a deck hangs",
  async () => {
    const { code, said, world } = await open({
      decks: [25, 27],
      scenario: `if ($event -eq 'series' -and $count -eq 2) { Add-Book (Get-First 'Excel').id 'Mine.xlsx' $false; Wait-Forever }`,
    });
    expect(code).toBe(1);
    expect(said).toContain("hung or broke off");
    expect(mine(said).join("\n")).toContain("Mine.xlsx");
    expect(world.books.map(({ name }) => name)).toContain("Mine.xlsx");
    // The deck after it is still checked.
    expect(said).toMatch(/good +27-golden-charts/);
  },
);
check(
  "a deck that hangs is a fault, is closed, and the next one is checked",
  async () => {
    const { code, said, world, kept } = await open({
      decks: [24, 27],
      pace: { step: 30 },
      scenario: `if ($event -eq 'open' -and $count -eq 1) { Start-Sleep 600 }`,
    });
    expect(code).toBe(1);
    expect(said).toMatch(/FAULT +24-deck/);
    expect(said).toMatch(/good +27-golden-charts/);
    expect(world.processes).toEqual([]);
    expect(kept).toEqual([]);
  },
);
check(
  "a PowerPoint that doesn't answer the clean-up either is named, within its time",
  async () => {
    const { code, said, world, kept } = await open({
      decks: [24, 27],
      scenario: `if ($event -eq 'open' -or $event -eq 'attach') { Wait-Forever }`,
    });
    expect(code).toBe(1);
    expect(mine(said).join("\n")).toMatch(/PowerPoint \(process \d+\)/);
    expect(said).toContain("27-golden-charts.pptx");
    expect(said).toContain("doesn't answer");
    expect(world.processes).toHaveLength(1);
    expect(kept).toHaveLength(1);
  },
);
for (const [what, count] of [
  ["Workbooks.Count", "Excel"],
  ["Presentations.Count", "PowerPoint"],
  ["Deck.FullName", "PowerPoint"],
  ["Deck.Saved", "PowerPoint"],
  ["Book.Saved", "Excel"],
] as const)
  check(`no answer for ${what} leaves ${count} open`, async () => {
    const { code, said, world, kept } = await open({
      scenario: `if ($event -eq 'series' -and $count -eq 1) { $script:world.mute = @('${what}') }`,
    });
    expect(code).toBe(1);
    expect(mine(said).join("\n")).toMatch(
      new RegExp(`${count} \\(process \\d+\\)`),
    );
    expect(world.processes.map(({ kind }) => kind)).toContain(count);
    expect(kept).toHaveLength(1);
  });
check(
  "without a list of processes at the end, everything is named and its files stay",
  async () => {
    const { code, said, world, kept } = await open({
      scenario: `if ($event -eq 'series' -and $count -eq 1) { $script:world.mute = @('processes'); Wait-Forever }`,
    });
    expect(code).toBe(1);
    const named = mine(said).join("\n");
    for (const { id, kind } of world.processes)
      expect(named).toContain(`${kind} (process ${String(id)})`);
    expect(world.processes).toHaveLength(2);
    expect(kept).toHaveLength(1);
  },
);
for (const kind of ["deck", "workbook"])
  check(
    `a changed ${kind} stays open, and the decks after it are checked`,
    async () => {
      const { code, said, world } = await open({
        decks: [25, 27],
        scenario: `if ($event -eq 'series' -and $count -eq 1) { ${kind === "deck" ? "$script:world.decks[-1].saved = 0" : "$script:world.books[-1].saved = $false"} }`,
      });
      expect(code).toBe(1);
      expect(said).toContain("a change that nobody saved");
      expect(world.decks).toHaveLength(1);
      expect(world.books).toHaveLength(kind === "deck" ? 0 : 1);
      expect(said).toMatch(/good +27-golden-charts/);
    },
  );
check("somebody who stops the check gets everything closed", async () => {
  const { code, said, world, kept } = await open({
    scenario: `if ($event -eq 'series' -and $count -eq 2) { [IO.File]::WriteAllText((Join-Path $place 'waits'), ''); Start-Sleep 600 }`,
    during: async ({ temp }, child) => {
      const until = Date.now() + 60_000;
      while (Date.now() < until && !fs.existsSync(path.join(temp, "waits")))
        await Bun.sleep(50);
      child.kill("SIGINT");
    },
  });
  expect(code, said).toBe(130);
  expect(world.processes).toEqual([]);
  expect(kept).toEqual([]);
});
check("an Excel whose workbook can't be asked for is named", async () => {
  const { code, said, world } = await open({
    world: { mute: ["ChartData.Workbook"] },
  });
  expect(code).toBe(1);
  expect(said).toContain("didn't say which workbook it opened");
  expect(mine(said).join("\n")).toMatch(/Excel \(process \d+\)/);
  expect(world.processes.map(({ kind }) => kind)).toContain("Excel");
});
check(
  "an Excel that came up just before the check broke off is named",
  async () => {
    const { code, said, world } = await open({
      scenario: `if ($event -eq 'activated' -and $count -eq 1) { Wait-Forever }`,
    });
    expect(code).toBe(1);
    const excel = world.processes.find(({ kind }) => kind === "Excel");
    expect(mine(said).join("\n")).toContain(
      `Excel (process ${String(excel?.id)})`,
    );
  },
);
check("a failed Edit Data that may have left an Excel names it", async () => {
  const { code, said, world } = await open({
    decks: [1],
    scenario: `if ($event -eq 'activate' -and $count -eq 1) { [void](Add-Process 'Excel' 'EXCEL.EXE /automation -Embedding') }`,
  });
  expect(code).toBe(1);
  expect(mine(said).join("\n")).toContain(
    "Nothing shows whether this check started it",
  );
  expect(world.processes).toHaveLength(1);
});

for (const [what, one] of [
  ["doesn't say which it is", { world: { mute: ["ChartData.Workbook"] } }],
  ["has no name", { world: { mute: ["Book.FullName"] } }],
  ["was opened just before the check broke off", {}],
] as const)
  check(`a changed workbook that ${what} keeps its deck open`, async () => {
    const { code, said, world, kept } = await open({
      scenario: `if ($event -eq 'activated' -and $count -eq 1) { $script:world.books[-1].saved = $false; ${"world" in one ? "" : "Wait-Forever"} }`,
      ...one,
    });
    expect(code).toBe(1);
    expect(said).toContain(
      'nothing shows whether "Edit Data" opened a workbook',
    );
    // The one of the first step, and not the one of the double-click after it.
    expect(world.decks).toHaveLength(1);
    expect(world.decks[0]?.path).toMatch(/[\\/]0[\\/]27-golden/);
    expect(world.books.length).toBeGreaterThan(0);
    expect(kept).toHaveLength(1);
  });
check(
  "a workbook that a failed Edit Data opened in our Excel keeps the deck open",
  async () => {
    const { code, said, world } = await open({
      shown: (charts) => {
        const [, second] = charts;
        if (second !== undefined) second.code = "80004005";
      },
      scenario: `if ($event -eq 'activate' -and $count -eq 2) { Add-Book (Get-First 'Excel').id 'Half open' $false }`,
    });
    expect(code).toBe(1);
    expect(said).toContain("Half open");
    expect(world.decks).toHaveLength(1);
    expect(world.books.map(({ name }) => name)).toEqual(["Half open"]);
  },
);
for (const [what, words, scenario] of [
  [
    "an Excel that ends while its numbers are read",
    "its Excel ended before this check closed it",
    "if ($event -eq 'series' -and $count -eq 1) { Remove-Process (Get-First 'Excel').id }",
  ],
  [
    "a workbook that somebody closes while its numbers are read",
    "it was gone before this check closed it",
    "if ($event -eq 'series' -and $count -eq 1) { $script:world.books = @() }",
  ],
  [
    "a PowerPoint that ends after the last chart",
    "PowerPoint ended before this check closed it",
    "if ($event -eq 'close book' -and $count -eq 2) { Remove-Process (Get-First 'PowerPoint').id }",
  ],
  [
    "a deck that somebody closes after the last chart",
    "the deck didn't stay open: it was gone",
    "if ($event -eq 'close book' -and $count -eq 2) { $script:world.decks = @() }",
  ],
] as const)
  check(`a fault: ${what}`, async () => {
    const { code, said } = await open({ scenario });
    expect(code, said).toBe(1);
    expect(said).toContain(words);
  });
check("an answer of another deck isn't taken for the next one", async () => {
  const { code, said } = await open({
    decks: [3, 24],
    scenario: `if ($event -eq 'click' -and $count -eq 2) { Copy-Item -Force (Join-Path $dir '0/seen.json') (Join-Path $dir '2/seen.json') }`,
  });
  expect(code, said).toBe(1);
  expect(said).toMatch(
    /FAULT +24-deck-from-nothing\.pptx\n +Opened by the program: there is no result/,
  );
});
test.skipIf(skip || onWindows)(
  "a PowerShell that outlives its time is ended before the clean-up begins",
  async () => {
    const { code, place } = await open({
      scenario: `if ($event -eq 'open' -and $count -eq 1) {
  $old = Start-Process (Get-Process -Id $PID).Path -PassThru -ArgumentList '-NoProfile', '-Command', 'Start-Sleep 600'
  [IO.File]::WriteAllText((Join-Path $place 'old'), "$($old.Id)")
  Write-Json (Join-Path $dir 'worker.json') @{ id = $old.Id; started = $old.StartTime.ToUniversalTime().Ticks.ToString() }
  Wait-Forever
}`,
    });
    expect(code).toBe(1);
    const old = Number(fs.readFileSync(path.join(place.temp, "old"), "utf8"));
    expect(() => process.kill(old, 0)).toThrow();
  },
  240_000,
);

// --- Dialogs and the double-click -------------------------------------------------------------------------------

check(
  "a dialog is a fault with its words, and nothing stays open",
  async () => {
    const { code, said, world } = await open({
      scenario: `if ($event -eq 'clicked' -and $count -eq 1) { $one = (Get-First 'PowerPoint'); $one.windows += New-Dialog 'Note' @('Something is odd', 'OK') }`,
    });
    expect(code).toBe(1);
    expect(said).toContain(`"Note": Something is odd | OK`);
    expect(world.processes).toEqual([]);
  },
);
check(
  "a dialog whose words can't be read is reported, and nothing stays open",
  async () => {
    const { code, said, world } = await open({
      scenario: `if ($event -eq 'clicked' -and $count -eq 1) { $one = (Get-First 'PowerPoint'); $one.windows += New-Dialog 'Note' @('x') }
if ($event -eq 'words' -and $count -le 5) { throw 'no access' }`,
    });
    expect(code).toBe(1);
    expect(said).toContain(`"Note", whose words can't be read (no access)`);
    expect(world.processes).toEqual([]);
  },
);
check(
  "a PowerPoint that ends right after it showed the deck is a fault",
  async () => {
    const { code, said } = await open({
      pace: { look: 0.5 },
      scenario: `if ($event -eq 'clicked' -and $count -eq 1) { $script:world.ends = $true }
if ($event -eq 'list' -and $script:world.ends -and $script:world.seen) { $script:world.ends = $false; $script:world.processes = @(); $script:world.decks = @() }
if ($event -eq 'count decks' -and $script:world.ends) { $script:world.seen++ }`,
    });
    expect(code).toBe(1);
    expect(said).toContain("PowerPoint showed the deck, and then");
  },
);
check("a repair that a window only names in its title is a fault", async () => {
  const { code, said } = await open({
    scenario: `if ($event -eq 'clicked' -and $count -eq 1) { (Get-First 'PowerPoint').windows[0].title = '25 [Repaired] - PowerPoint' }`,
  });
  expect(code).toBe(1);
  expect(said).toContain("[Repaired]");
});
check("a check that doesn't notice the damaged deck is a fault", async () => {
  const { code, said } = await open({ world: { blindToDamage: true } });
  expect(code).toBe(1);
  expect(said).toContain("opened the damaged deck as if nothing was wrong");
});

check("words that come a moment after their dialog are read", async () => {
  const { code, said } = await open({
    scenario: `if ($event -eq 'clicked' -and $count -eq 1) { (Get-First 'PowerPoint').windows += New-Dialog 'Note' @() }
if ($event -eq 'words' -and $count -eq 2) { foreach ($window in (Get-First 'PowerPoint').windows) { if ($window.title -eq 'Note') { $window.words = @('Something is odd') } } }`,
  });
  expect(code).toBe(1);
  expect(said).toContain(`"Note": Something is odd`);
});
for (const [what, one, words] of [
  [
    "Access is denied",
    {
      scenario: `if ($event -eq 'open' -and $what -like '*damaged*') { throw 'Access is denied.' }`,
    },
    "The program: look whether these words of PowerPoint are about the damage: Access is denied.",
  ],
  [
    "a dialog without words that can be read",
    { scenario: `if ($event -eq 'words') { throw 'no access' }` },
    "The double-click showed no words of PowerPoint about the damage.",
  ],
] as const)
  check(`${what} doesn't show that damage is noticed`, async () => {
    const { code, said } = await open(one);
    expect(code, said).toBe(what.startsWith("Access") ? 4 : 1);
    expect(said).toContain(words);
    expect(said).not.toMatch(/good +damaged/);
  });
check(
  "a dialog that Office draws in a window of its own kind is a fault",
  async () => {
    const { code, said } = await open({
      scenario: `if ($event -eq 'clicked' -and $count -eq 1) { (Get-First 'PowerPoint').windows += @{ handle = 99; kind = 'NetUIHWND'; title = 'Note'; ownerWaits = $false; words = @('Something is odd') } }`,
    });
    expect(code).toBe(1);
    expect(said).toContain('"Note": Something is odd');
  },
);

// --- Macros -----------------------------------------------------------------------------------------------------

const SECURITY =
  "HKEY_CURRENT_USER\\Software\\Microsoft\\Office\\16.0\\PowerPoint\\Security";
const POLICY =
  "HKEY_LOCAL_MACHINE\\Software\\Policies\\Microsoft\\Office\\16.0\\PowerPoint\\Security";
const unsafe: ReadonlyArray<readonly [string, Case]> = [
  ["1", { world: { settings: { [SECURITY]: { VBAWarnings: 1 } } } }],
  ["3", { world: { settings: { [SECURITY]: { VBAWarnings: 3 } } } }],
  [
    "1 by a policy",
    {
      world: {
        settings: {
          [SECURITY]: { VBAWarnings: 4 },
          [POLICY]: { VBAWarnings: 1 },
        },
      },
    },
  ],
  [
    "1 for an Office of 32 bits",
    {
      world: {
        settings: {
          "HKEY_LOCAL_MACHINE\\Software\\WOW6432Node\\Microsoft\\Office\\16.0\\PowerPoint\\Security":
            { VBAWarnings: 1 },
        },
      },
    },
  ],
  [
    "a trusted folder that nobody can find",
    {
      world: {
        settings: {
          [`${SECURITY}\\Trusted Locations\\Location1`]: {
            Path: "%NOT_SET_ANYWHERE%\\decks",
          },
        },
      },
    },
  ],
  [
    "a setting that can't be read",
    { scenario: `if ($event -eq 'setting') { throw 'no access' }` },
  ],
  [
    "a trusted folder",
    {
      scenario: `if ($event -eq 'setting') { $script:world.settings['${SECURITY}\\Trusted Locations\\Location1'] = @{ Path = $place; AllowSubFolders = 1 } }`,
    },
  ],
];
for (const [name, one] of unsafe)
  check(
    `macros: ${name} keeps deck 18 from a double-click, and that is said`,
    async () => {
      const { code, said, world } = await open({ decks: [18, 24], ...one });
      expect(code, said).toBe(4);
      expect(said).toMatch(/NOT CHECKED +18-macros-kept\.pptm/);
      expect(world.log).toContain("opened 18-macros-kept.pptm");
      expect(world.log).not.toContain(
        "opened 18-macros-kept.pptm by a double-click",
      );
    },
  );
for (const [name, number, parts] of [
  [
    "another name for the part with them",
    18,
    (all: Parts) => {
      all.delete("ppt/vbaProject.bin");
      all.set("ppt/project.bin", "macros");
      change(
        all,
        "ppt/_rels/presentation.xml.rels",
        "</Relationships>",
        `<Relationship Id="m" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="project.bin"/></Relationships>`,
      );
    },
  ],
  [
    "no sign of them in a .pptm",
    18,
    (all: Parts) => {
      all.delete("ppt/vbaProject.bin");
    },
  ],
  [
    "a .pptx that has them",
    24,
    (all: Parts) => {
      all.set(
        "[Content_Types].xml",
        '<Types><Override PartName="/ppt/p.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
      );
    },
  ],
] as const)
  check(`macros: ${name} is no way around the setting`, async () => {
    const { code, said, world } = await open({
      decks: [number, 27],
      world: { settings: { [SECURITY]: { VBAWarnings: 1 } } },
      parts: (all, row) => {
        if (row === number) parts(all);
      },
    });
    expect(code, said).toBe(4);
    expect(said).toContain("a double-click could run its macros");
    expect(world.log).not.toContain(
      `opened ${NAMES[number - 1] ?? ""} by a double-click`,
    );
  });
check("macros: deck 18 alone borrows a deck to damage", async () => {
  const ran = await open({
    decks: [18],
    before: ({ decks }) => {
      fs.writeFileSync(path.join(decks, NAMES[23] ?? ""), packed(partsOf(23)));
    },
  });
  expectGood(ran);
  expect(ran.said).toContain("problem with content");
  expect(ran.world.log).not.toContain(`opened ${NAMES[23] ?? ""}`);
});
for (const [name, settings] of [
  ["2", { [SECURITY]: { VBAWarnings: 2 } }],
  [
    "a trusted folder without the ones in it",
    {
      [`${SECURITY}\\Trusted Locations\\Location1`]: {
        Path: onWindows ? "C:\\" : "/",
        AllowSubFolders: 0,
      },
    },
  ],
] as const)
  check(`macros: ${name} lets deck 18 open by a double-click`, async () => {
    const ran = await open({ decks: [18, 24], world: { settings } });
    expectGood(ran);
    expect(ran.world.log).toContain(
      "opened 18-macros-kept.pptm by a double-click",
    );
  });

// --- What the file itself shows ---------------------------------------------------------------------------------

const CHART = "ppt/charts/chart1.xml";
const CHART_LINKS = "ppt/charts/_rels/chart1.xml.rels";
/** A change to one part of deck 01, whose charts don't open their data, so only the file can show it. */
const inFile = (name: string, from: string | RegExp, to: string): Case => ({
  decks: [1],
  parts: (parts) => {
    change(parts, name, from, to);
  },
});
const inBook = (from: string, to: string): Case => ({
  decks: [1],
  parts: (parts) => {
    const sheet = sheetXml(ROWS_OF_SHEET);
    expect(sheet).toContain(from);
    parts.set("ppt/embeddings/book1.xlsx", workbook(sheet.replace(from, to)));
  },
});
const broken: ReadonlyArray<readonly [string, string, Case]> = [
  [
    "a relation of another kind to the workbook",
    'a relation of the kind "image"',
    inFile(CHART_LINKS, "relationships/package", "relationships/image"),
  ],
  [
    "two relations with one name",
    "is there twice",
    inFile(
      CHART_LINKS,
      /(<Relationship .*?\/>)/,
      '$1<Relationship Id="package1" Type="package" Target="../embeddings/none.xlsx"/>',
    ),
  ],
  [
    "a point after the last one",
    "isn't one of its 3",
    inFile(
      CHART,
      "</c:numCache>",
      '<c:pt idx="3"><c:v>7</c:v></c:pt></c:numCache>',
    ),
  ],
  [
    "two points at one place",
    'its point "1" is there twice',
    inFile(CHART, 'idx="2"', 'idx="1"'),
  ],
  [
    "a series that doesn't say how many points it has",
    "how many points",
    inFile(CHART, '<c:ptCount val="3"/>', ""),
  ],
  [
    "a point without a number",
    'its point 0 says ""',
    inFile(CHART, "<c:v>1</c:v>", "<c:v/>"),
  ],
  [
    "a cell without a number beside 0 in the chart",
    "which is no value",
    {
      decks: [1],
      parts: (parts) => {
        change(parts, CHART, "<c:v>1</c:v>", "<c:v>0</c:v>");
        inBook("<v>1</v>", "<v/>").parts?.(parts, 1);
      },
    },
  ],
  ["a cell that is there twice", "is there twice", inBook('r="C2"', 'r="B2"')],
  [
    "deck 01 without the workbook that its charts name",
    "can't be read",
    { decks: [1], parts: (parts) => parts.delete("ppt/embeddings/book1.xlsx") },
  ],
  [
    "deck 25 without its charts",
    "has 0 charts, and should have 8",
    {
      decks: [25],
      parts: (parts) => {
        change(parts, "ppt/slides/slide2.xml", /<c:chart .*\/>/, "");
      },
      shown: (charts) => charts.splice(0),
    },
  ],
  [
    "a chart without the relation to its workbook",
    "it names no workbook",
    {
      parts: (parts) => parts.delete("ppt/charts/_rels/chart1.xml.rels"),
    },
  ],
  [
    "a chart whose workbook is outside where it shouldn't be",
    "1 charts have their workbook outside",
    {
      parts: (parts) => {
        change(
          parts,
          "ppt/charts/_rels/chart1.xml.rels",
          "/></",
          ' TargetMode="External"/></',
        );
      },
    },
  ],
  [
    "a chart with no values",
    "has no numbers",
    {
      parts: (parts) => {
        change(parts, CHART, /<c:pt idx="\d"><c:v>[-\d.]+<\/c:v><\/c:pt>/g, "");
      },
    },
  ],
  [
    "another number in the workbook of the file",
    "of its workbook in the file",
    {
      parts: (parts) => {
        parts.set(
          "ppt/embeddings/book1.xlsx",
          workbook(sheetXml(ROWS_OF_SHEET).replace("2.5", "2.6")),
        );
      },
    },
  ],
  [
    "another number under Edit Data",
    `of "Edit Data" n:1 n:2.5 n:4`,
    { shown: ([chart]) => chart?.cells[1]?.values.splice(2, 1, "n:4") },
  ],
  [
    "TRUE in a cell beside 1 in the chart",
    "b:True",
    { shown: ([chart]) => chart?.cells[1]?.values.splice(0, 1, "b:True") },
  ],
  [
    "another number in PowerPoint",
    "PowerPoint shows for",
    { shown: ([chart]) => chart?.series[0]?.values.splice(0, 1, "n:9") },
  ],
  [
    "a chart that PowerPoint doesn't have",
    "PowerPoint doesn't have Chart 2",
    { shown: (charts) => charts.pop() },
  ],
  [
    "another failure of Edit Data",
    "failed with 0x80004005",
    {
      decks: [1],
      shown: ([chart]) => {
        if (chart !== undefined) chart.code = "80004005";
      },
    },
  ],
];
for (const [name, words, one] of broken)
  check(`a fault: ${name}`, async () => {
    const { code, said, world } = await open(one);
    expect(code, said).toBe(1);
    expect(said).toContain(words);
    expect(world.processes).toEqual([]);
  });

check(
  "XML with other quotes, prefixes and spaces is read the same",
  async () => {
    const ran = await open({
      parts: (parts) => {
        for (const [name, xml] of parts)
          if (/\.(?:xml|rels)$/.test(name))
            parts.set(
              name,
              xml
                .replaceAll("'My data'", "&apos;My data&apos;")
                .replaceAll(/="([^"]*)"/g, "\n = '$1'")
                .replaceAll("c:", "other:")
                .replaceAll(":c\n", ":other\n")
                .replaceAll("/>", " />"),
            );
      },
    });
    expectGood(ran);
    expect(ran.said).toContain("2 of 2 charts");
  },
);
check(
  "a deck that can't be read is a fault, and the others go on",
  async () => {
    const { code, said } = await open({
      decks: [24, 27],
      before: ({ decks }) => {
        fs.writeFileSync(
          path.join(decks, NAMES[23] ?? ""),
          "no archive at all",
        );
      },
    });
    expect(code).toBe(1);
    expect(said).toMatch(
      /FAULT +24-deck-from-nothing\.pptx\n +The file can't be read/,
    );
    expect(said).toMatch(/good +27-golden-charts/);
  },
);
check("a deck that changes on its way to PowerPoint is a fault", async () => {
  const { code, said } = await open({
    scenario: `if ($event -eq 'new' -and $count -eq 1) { [IO.File]::AppendAllText($script:step.path, 'x') }`,
  });
  expect(code).toBe(1);
  expect(said).toContain("changed before PowerPoint opened it");
});

test.skipIf(!onWindows)(
  "the words of a real dialog above a window of the same program are read",
  () => {
    // Windows runs scripts only from its own disks without a question.
    const root = fs.mkdtempSync(path.join(base(), "office-blood-test-"));
    roots.push(root);
    fs.mkdirSync(path.join(root, "stand-ins"));
    for (const name of ["office.ps1", "stand-ins/window.ps1"])
      fs.copyFileSync(path.join(HERE, name), path.join(root, name));
    const script = Bun.spawnSync([
      "wslpath",
      "-w",
      path.join(root, "stand-ins/window.ps1"),
    ])
      .stdout.toString()
      .trim();
    const { stdout, stderr } = Bun.spawnSync(
      [WINDOWS, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script],
      { cwd: "/mnt/c/Windows" },
    );
    const said = stdout.toString() + stderr.toString();
    for (const part of [
      `"Words of the dialog"`,
      `"title":"Title of the dialog"`,
      `"ownerWaits":true`,
      `"ended":true`,
    ])
      expect(said).toContain(part);
  },
  60_000,
);

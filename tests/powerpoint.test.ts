/**
 * `tests/powerpoint/open.ts` with stand-ins for PowerPoint and Windows, from its command to its report. Each test has a folder, decks
 * and a world of its own. Nothing here can reach the real Office: the stand-ins take the place of the only file that does.
 */
import { afterAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { Schema } from "effect";
import { NAMES } from "./powerpoint/decks.ts";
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

type Parts = Map<string, string | Buffer>;
const RELATION =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DECK = "ppt/presentation.xml";
/** A deck with two slides, and a section that names one of them again. */
const partsOf = (row: number): Parts =>
  new Map([
    ["[Content_Types].xml", "<Types></Types>"],
    [
      "_rels/.rels",
      `<Relationships><Relationship Id="a" Type="${RELATION}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
    ],
    [
      DECK,
      '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:s="http://schemas.microsoft.com/office/powerpoint/2010/main"><p:sldIdLst><p:sldId id="256"/><p:sldId id="257"/></p:sldIdLst><p:extLst><s:section><s:sldIdLst><s:sldId id="256"/></s:sldIdLst></s:section></p:extLst></p:presentation>',
    ],
    ["ppt/_rels/presentation.xml.rels", "<Relationships></Relationships>"],
    ...((NAMES[row] ?? "").endsWith("m")
      ? [["ppt/vbaProject.bin", "macros"] as const]
      : []),
  ]);
const packed = (parts: Parts) =>
  writeZip([...parts].map(([name, data]) => ({ name, data })));

const change = (
  parts: Parts,
  name: string,
  from: string | RegExp,
  to: string,
) => {
  const old = String(parts.get(name) ?? "");
  const made = old.replace(from, to);
  expect(made).not.toBe(old);
  parts.set(name, made);
};
// --- One run ----------------------------------------------------------------------------------------------------

/** A row or the whole of the world, of which a test looks at these fields only. */
const some = <F extends Schema.Struct.Fields>(fields: F) =>
  Schema.StructWithRest(Schema.Struct(fields), [
    Schema.Record(Schema.String, Schema.Unknown),
  ]);
const World = Schema.fromJsonString(
  some({
    processes: Schema.Array(some({ id: Schema.Finite })),
    decks: Schema.Array(some({ path: Schema.String })),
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
  /** How many slides PowerPoint says it has. */
  readonly slides?: number;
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
  const shown: Record<string, number> = {};
  for (const number of chosen) {
    const name = NAMES[number - 1] ?? "";
    const parts = partsOf(number - 1);
    one.parts?.(parts, number);
    fs.writeFileSync(path.join(place.decks, name), packed(parts));
    shown[name] = one.slides ?? 2;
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
    : { processes: [], decks: [], log: [] };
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
const wide = (xml: string, encoding: "utf-16le" | "utf-16be") => {
  const bytes = Buffer.from(`\uFEFF${xml}`, "utf16le");
  return encoding === "utf-16le" ? bytes : bytes.swap16();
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

check("all 27 decks are opened in both ways", async () => {
  const ran = await open({ decks: NAMES.map((_, i) => i + 1), all: true });
  expectGood(ran);
  expect(ran.said).toContain(
    "27 of 27 decks opened without a repair, and 27 of 27 by a double-click.",
  );
  expect(fs.readdirSync(ran.place.results).toSorted()).toEqual(
    [
      ...NAMES.map((name) => `${path.parse(name).name}.pdf`),
      "report.json",
    ].toSorted(),
  );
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
check(
  "a PowerPoint that is open before keeps the check from starting",
  async () => {
    const { code, said, world, kept } = await open({
      world: {
        processes: [
          { id: 7, started: "1", command: "POWERPNT.EXE", windows: [] },
        ],
      },
    });
    expect(code).toBe(3);
    expect(said).toContain("PowerPoint (process 7) is open");
    expect(world.processes.map(({ id }) => id)).toEqual([7]);
    expect(kept).toEqual([]);
  },
);

// --- Other programs ---------------------------------------------------------------------------------------------

check(
  "a PowerPoint of somebody with the same deck open keeps its deck",
  async () => {
    const { code, said, world } = await open({
      scenario: `if ($event -eq 'click' -and $count -eq 1) { $script:world.noClick = $true; $one = Add-Process 'POWERPNT.EXE' (New-Frame 'mine'); Add-Deck $one.id $what 0 }`,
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
  "a PowerPoint that somebody opens between two decks is left, and the next deck isn't opened in it",
  async () => {
    const { code, said, world } = await open({
      decks: [24, 27],
      scenario: `if ($event -eq 'closed deck' -and $count -eq 2) { $script:world.then = $true }
if ($event -eq 'list' -and $script:world.then -and -not $script:world.processes.Count) { $script:world.then = $false; $one = Add-Process 'POWERPNT.EXE'; Add-Deck $one.id 'C:\\mine.pptx' 0 }`,
    });
    expect(code).not.toBe(0);
    expect(said).toContain("this check didn't start it");
    expect(world.decks.map((deck) => deck.path)).toEqual(["C:\\mine.pptx"]);
  },
);

// --- What is open when it ends ----------------------------------------------------------------------------------

for (const [which, event] of [
  ["during the first", "count decks"],
  ["right before the last", "count protected"],
] as const)
  check(
    `a deck that opens ${which} question keeps PowerPoint open`,
    async () => {
      const { code, said, world } = await open({
        scenario: `if ($event -eq 'closed deck' -and $count -eq 1) { $script:world.soon = $true }
if ($event -eq '${event}' -and $script:world.soon) { $script:world.soon = $false; Add-Deck $what 'C:\\mine.pptx' 0 }`,
      });
      expect(code).toBe(1);
      expect(mine(said).join("\n")).toContain("mine.pptx");
      expect(world.decks.map((deck) => deck.path)).toEqual(["C:\\mine.pptx"]);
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
for (const what of ["Presentations.Count", "Deck.FullName", "Deck.Saved"])
  check(`no answer for ${what} leaves PowerPoint open`, async () => {
    const { code, said, world, kept } = await open({
      scenario: `if ($event -eq 'pdf' -and $count -eq 1) { $script:world.mute = @('${what}') }`,
    });
    expect(code).toBe(1);
    expect(mine(said).join("\n")).toMatch(/PowerPoint \(process \d+\)/);
    expect(world.processes).toHaveLength(1);
    expect(kept).toHaveLength(1);
  });
check(
  "without a list of processes at the end, everything is named and its files stay",
  async () => {
    const { code, said, world, kept } = await open({
      scenario: `if ($event -eq 'pdf' -and $count -eq 1) { $script:world.mute = @('processes'); Wait-Forever }`,
    });
    expect(code).toBe(1);
    const named = mine(said).join("\n");
    for (const { id } of world.processes)
      expect(named).toContain(`PowerPoint (process ${String(id)})`);
    expect(world.processes).toHaveLength(1);
    expect(kept).toHaveLength(1);
  },
);
check(
  "a changed deck stays open, and the decks after it are checked",
  async () => {
    const { code, said, world } = await open({
      decks: [25, 27],
      scenario: `if ($event -eq 'pdf' -and $count -eq 1) { $script:world.decks[-1].saved = 0 }`,
    });
    expect(code).toBe(1);
    expect(said).toContain("a change that nobody saved");
    expect(world.decks).toHaveLength(1);
    expect(said).toMatch(/good +27-golden-charts/);
  },
);
check("somebody who stops the check gets everything closed", async () => {
  const { code, said, world, kept } = await open({
    scenario: `if ($event -eq 'pdf' -and $count -eq 1) { [IO.File]::WriteAllText((Join-Path $place 'waits'), ''); Start-Sleep 600 }`,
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
for (const [what, words, scenario] of [
  [
    "a PowerPoint that ends after the PDF",
    "PowerPoint ended before this check closed it",
    "if ($event -eq 'pdf' -and $count -eq 1) { Remove-Process (Get-First).id }",
  ],
  [
    "a deck that somebody closes after the PDF",
    "the deck didn't stay open: it was gone",
    "if ($event -eq 'pdf' -and $count -eq 1) { $script:world.decks = @() }",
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
  "a PowerShell that outlives its time is never ended, and what it left open is named",
  async () => {
    const { code, said, place, world, kept } = await open({
      pace: { worker: 0.5 },
      scenario: `if ($event -eq 'open' -and $count -eq 1) {
  $old = Start-Process (Get-Process -Id $PID).Path -PassThru -ArgumentList '-NoProfile', '-Command', 'Start-Sleep 600'
  [IO.File]::WriteAllText((Join-Path $place 'old'), "$($old.Id)")
  Write-Json (Join-Path $dir 'worker.json') @{ id = $old.Id; started = "$($old.StartTime.ToUniversalTime().Ticks - 5000000)" }
  Wait-Forever
}`,
    });
    const old = Number(fs.readFileSync(path.join(place.temp, "old"), "utf8"));
    // It fails when nothing has that number any more.
    process.kill(old);
    expect(code).toBe(1);
    expect(mine(said).join("\n")).toMatch(/PowerPoint \(process \d+\)/);
    expect(world.processes).toHaveLength(1);
    expect(kept).toHaveLength(1);
  },
  240_000,
);
for (const [moment, decks] of [
  ["new", 0],
  ["clicked", 1],
] as const)
  test.skipIf(skip || onWindows)(
    `a clean-up that gives up before anything is known keeps the copies and says so (${moment})`,
    async () => {
      const { code, said, place, world, kept } = await open({
        pace: { worker: 0.5 },
        scenario: `if ($event -eq '${moment}' -and $count -eq 1) {
  $old = Start-Process (Get-Process -Id $PID).Path -PassThru -ArgumentList '-NoProfile', '-Command', 'Start-Sleep 600'
  [IO.File]::WriteAllText((Join-Path $place 'old'), "$($old.Id)")
  Write-Json (Join-Path $dir 'worker.json') @{ id = $old.Id; started = "$($old.StartTime.ToUniversalTime().Ticks)" }
  Wait-Forever
}`,
      });
      process.kill(
        Number(fs.readFileSync(path.join(place.temp, "old"), "utf8")),
      );
      expect(code).toBe(1);
      expect(said).toContain(
        "Nothing says what 27-golden-charts.pptx left open",
      );
      expect(said).toContain("still runs");
      expect(world.decks).toHaveLength(decks);
      expect(kept).toHaveLength(1);
    },
    240_000,
  );
check(
  "a double-click without a PowerPoint keeps the copy of its deck",
  async () => {
    const { code, said, kept } = await open({ world: { noClick: true } });
    expect(code).toBe(1);
    expect(said).toContain("no PowerPoint came up for it");
    expect(said).toContain("Nothing says what 27-golden-charts.pptx left open");
    expect(kept).toHaveLength(1);
  },
);
check("a record of another opening closes nothing", async () => {
  const { code, said, world } = await open({
    decks: [3, 24],
    scenario: `if ($event -eq 'pdf' -and $count -eq 2) { Copy-Item -Force (Join-Path $dir '0/record.json') (Join-Path $dir '2/record.json'); Wait-Forever }`,
  });
  expect(code).toBe(1);
  expect(said).toContain(
    "Nothing says what 24-deck-from-nothing.pptx left open",
  );
  expect(world.processes).toHaveLength(1);
});

// --- Dialogs and the double-click -------------------------------------------------------------------------------

check(
  "a dialog is a fault with its words, and nothing stays open",
  async () => {
    const { code, said, world } = await open({
      scenario: `if ($event -eq 'clicked' -and $count -eq 1) { $one = (Get-First); $one.windows += New-Dialog 'Note' @('Something is odd', 'OK') }`,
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
      scenario: `if ($event -eq 'clicked' -and $count -eq 1) { $one = (Get-First); $one.windows += New-Dialog 'Note' @('x') }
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
    scenario: `if ($event -eq 'clicked' -and $count -eq 1) { (Get-First).windows[0].title = '25 [Repaired] - PowerPoint' }`,
  });
  expect(code).toBe(1);
  expect(said).toContain("[Repaired]");
});
check("a deck that PowerPoint refuses is a fault with its words", async () => {
  const { code, said, world } = await open({
    scenario: `if ($event -eq 'open') { throw 'PowerPoint found a problem with content.' }`,
  });
  expect(code).toBe(1);
  expect(said).toContain(
    "refused it without a repair: PowerPoint found a problem with content.",
  );
  expect(world.processes).toEqual([]);
});
const EXTRA = (parts: Parts) => {
  change(
    parts,
    DECK,
    "</p:sldIdLst>",
    '<x:more xmlns:x="urn:x"/></p:sldIdLst>',
  );
};
check("something else in the list of slides is no slide", async () => {
  expectGood(await open({ parts: EXTRA }));
  const { code, said } = await open({ parts: EXTRA, slides: 3 });
  expect(code).toBe(1);
  expect(said).toContain("PowerPoint has 3 slides, and the file 2");
});
check("a deck in the strict form has the same slides", async () => {
  expectGood(
    await open({
      parts: (parts) => {
        change(
          parts,
          DECK,
          "http://schemas.openxmlformats.org/presentationml/2006/main",
          "http://purl.oclc.org/ooxml/presentationml/main",
        );
      },
    }),
  );
});
for (const [what, change_, words] of [
  [
    "two lists of slides",
    (parts: Parts) => {
      change(parts, DECK, "<p:extLst>", "<p:sldIdLst/><p:extLst>");
    },
    "which of its lists of slides counts",
  ],
  [
    "a slide in a choice of its list",
    (parts: Parts) => {
      change(parts, DECK, '<p:sldId id="257"/>', '<c><p:sldId id="257"/></c>');
    },
    "which of its lists of slides counts",
  ],
  [
    "another main part",
    (parts: Parts) => {
      change(parts, "_rels/.rels", "ppt/presentation.xml", "ppt/other.xml");
    },
    "its main part isn't ppt/presentation.xml",
  ],
  [
    "one part twice",
    (parts: Parts) => {
      parts.set("PPT/presentation.xml", parts.get(DECK) ?? "");
    },
    "two of its parts have the same name",
  ],
  [
    "UTF-16 without its mark",
    (parts: Parts) => {
      parts.set(
        "[Content_Types].xml",
        Buffer.from(String(parts.get("[Content_Types].xml")), "utf16le"),
      );
    },
    "The XML doesn't end",
  ],
  [
    "a document type with words of its own",
    (parts: Parts) => {
      change(
        parts,
        "[Content_Types].xml",
        "<Types>",
        '<!DOCTYPE Types [<!ENTITY m "vbaProject">]><Types>',
      );
    },
    "[content_types].xml has no Types",
  ],
] as const)
  check(`${what} can be read in two ways, so nothing is opened`, async () => {
    const { code, said, world } = await open({ parts: change_ });
    expect(code).toBe(1);
    expect(said).toContain(words);
    expect(world.log).toEqual([]);
  });
check("another number of slides in PowerPoint is a fault", async () => {
  const { code, said } = await open({ slides: 3 });
  expect(code).toBe(1);
  expect(said).toContain("PowerPoint has 3 slides, and the file 2");
});
check("words that come a moment after their dialog are read", async () => {
  const { code, said } = await open({
    scenario: `if ($event -eq 'clicked' -and $count -eq 1) { (Get-First).windows += New-Dialog 'Note' @() }
if ($event -eq 'words' -and $count -eq 2) { foreach ($window in (Get-First).windows) { if ($window.title -eq 'Note') { $window.words = @('Something is odd') } } }`,
  });
  expect(code).toBe(1);
  expect(said).toContain(`"Note": Something is odd`);
});
check(
  "a dialog that Office draws in a window of its own kind is a fault",
  async () => {
    const { code, said } = await open({
      scenario: `if ($event -eq 'clicked' -and $count -eq 1) { (Get-First).windows += @{ handle = 99; kind = 'NetUIHWND'; title = 'Note'; ownerWaits = $false; words = @('Something is odd') } }`,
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
  ...(["utf-16le", "utf-16be"] as const).map(
    (encoding) =>
      [
        `${encoding} in the parts that name them`,
        24,
        (all: Parts) => {
          all.set("ppt/project.bin", "macros");
          change(
            all,
            "ppt/_rels/presentation.xml.rels",
            "</Relationships>",
            '<Relationship Id="m" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="project.bin"/></Relationships>',
          );
          for (const part of [
            "ppt/_rels/presentation.xml.rels",
            "[Content_Types].xml",
            DECK,
          ])
            all.set(part, wide(String(all.get(part)), encoding));
        },
      ] as const,
  ),
  [
    "a letter of their name as a number",
    24,
    (all: Parts) => {
      all.set(
        "[Content_Types].xml",
        '<Types><Override PartName="/ppt/p.bin" ContentType="application/vnd.ms-office.vba&#80;roject"/></Types>',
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

/**
 * The program that opens the release decks in PowerPoint, on a computer whose Windows and Office are stand-ins. Each test runs it as somebody
 * does, and looks at what it says, how it ends, and what it did to the programs of that computer.
 */
import { expect, test } from "bun:test";
import * as fs from "node:fs";
import * as path from "node:path";
import { DECKS } from "./powerpoint/decks.ts";
import { madeDeck } from "./powerpoint/made.ts";
import type { Change } from "./powerpoint/made.ts";
import { check, DAMAGE, program } from "./powerpoint/run.ts";
import type { Setting } from "./powerpoint/run.ts";
import { readZip, writeZip } from "./zip.ts";

const POWERSHELL =
  "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe";
/** GitHub's computers have PowerShell, so a test that can't run there is a fault. */
const canRun =
  process.env["CI"] !== undefined ||
  Bun.which("pwsh") !== null ||
  fs.existsSync(POWERSHELL);
/** A busy computer needs a second and more for each PowerShell that starts. */
const PATIENCE = 600_000;

type Result = Awaited<ReturnType<typeof check>>;
const say = (
  name: string,
  setting: Setting,
  look: (result: Result) => void,
) => {
  test.skipIf(!canRun).concurrent(
    name,
    async () => {
      look(await check(setting));
    },
    PATIENCE,
  );
};

/** The programs that still run, such as `EXCEL 7`. */
const running = ({ processes, clock }: Result) =>
  processes
    .filter(({ ends }) => ends < 0 || ends > clock)
    .map(({ name, id }) => `${name} ${String(id)}`);
const quits = ({ log }: Result) => log.filter((x) => x.startsWith("asked"));
const copyOf = (number: string) => madeDeck(number).file;

// ---- Good decks

say(
  "all 27 decks are good, and nothing stays open",
  { only: [], decks: DECKS.map(({ file }) => madeDeck(file.slice(0, 2))) },
  (result) => {
    expect(result.code, result.out).toBe(0);
    for (const { file } of DECKS) {
      expect(result.report).toContain(`## ${file}: good`);
      expect(result.log).toContain(`opened ${file}`);
      expect(result.log).toContain(`double-clicked ${file}`);
      expect(result.results).toContain(`${file.slice(0, 2)}/slide-02.png`);
    }
    expect(result.report).toContain("## a deck with a damaged slide: good");
    expect(result.report).toContain(
      'Of 6 charts, 4 agree in the file, in PowerPoint and under "Edit Data", and 2 have their workbook outside',
    );
    expect(running(result)).toEqual([]);
    expect(result.copies).toEqual([]);
    expect(quits(result).every((x) => x.includes("with 0"))).toBe(true);
  },
);

// ---- What is there before the first deck

say(
  "a deck that is missing in the folder is a fault",
  { only: [], decks: [madeDeck("24")] },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report.split("It isn't in the folder").length).toBe(27);
    expect(result.report).toContain(`## ${copyOf("24")}: good`);
  },
);
say(
  "a file that isn't one of the 27 is a fault",
  { decks: [madeDeck("24"), { ...madeDeck("24"), file: "24-old.pptx" }] },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("24-old.pptx isn't one of the 27 decks");
  },
);
say(
  "somebody's folder of results stays as it is",
  {
    before: (folder) => {
      fs.mkdirSync(path.join(folder, "results"));
      fs.writeFileSync(path.join(folder, "results/report.md"), "mine");
    },
  },
  (result) => {
    expect(result.code).toBe(2);
    expect(result.report).toBe("mine");
    expect(result.log).toEqual([]);
  },
);
say(
  "stand-ins without their file never let the real Office in",
  {
    before: (folder) => {
      fs.rmSync(path.join(folder, "stand-ins/office.ps1"));
    },
  },
  (result) => {
    expect(result.code).toBe(2);
    expect(result.out).toContain("has no office.ps1");
  },
);
say(
  "stand-ins without one function never let the real one in",
  {
    before: (folder) => {
      const file = path.join(folder, "stand-ins/office.ps1");
      const text = fs.readFileSync(file, "utf8");
      fs.writeFileSync(
        file,
        text.replace("function New-PowerPoint {", "function New-Nothing {"),
      );
    },
  },
  (result) => {
    expect(result.code).toBe(2);
    expect(result.out).toContain("has no New-PowerPoint");
    expect(result.log).toEqual([]);
  },
);
say(
  "a PowerPoint that is open stops the check before it does anything",
  { world: { processes: [program(7, "POWERPNT")] } },
  (result) => {
    expect(result.code).toBe(2);
    expect(result.out).toContain("PowerPoint is open");
    expect(result.log).toEqual([]);
    expect(running(result)).toEqual(["POWERPNT 7"]);
  },
);

// ---- Excel

const mine = { key: 1, name: "Budget.xlsx", saved: false };
say(
  "the hidden Excel of another program stays, and the charts are compared",
  {
    only: ["06"],
    on: `if ($event -eq 'opened') { $e = New-Process 'EXCEL'; $e.books += [pscustomobject]@{ key = 1; name = 'Budget.xlsx'; saved = $false } }`,
  },
  (result) => {
    expect(result.code, result.out).toBe(0);
    expect(running(result).join()).toMatch(/^EXCEL \d+$/);
    expect(result.report).toContain("nothing shows whose it is");
    expect(result.report).toContain("Of 5 charts, 5 agree");
    expect(quits(result).filter((x) => x.includes("Excel")).length).toBe(5);
  },
);
for (const [what, on] of [
  ["changed", "$e.books[0].saved = $false"],
  ["doesn't say whether it changed", "$e.books[0].saved = $null"],
] as const)
  say(
    `a workbook that ${what} stays open to the end, and later charts don't clear it`,
    {
      only: ["06", "24"],
      on: `if ($event -eq 'series' -and $chart -eq 2) { $e = @(Get-Alive 'EXCEL')[-1]; ${on} }`,
    },
    (result) => {
      expect(result.code).toBe(1);
      expect(result.report).toContain(
        'the workbook of chart 2, "Chart 2" on slide 2',
      );
      expect(result.report).toContain("Of 5 charts, 5 agree");
      expect(running(result).length).toBe(2);
      expect(result.log.join()).not.toContain("workbook of chart 2");
      expect(result.log).toContain(
        "closed the workbook of chart 5, saved True",
      );
      expect(result.log.join()).not.toContain(
        `closed ${copyOf("06")} of a program`,
      );
      // The deck after it is checked in the same PowerPoint.
      expect(result.report).toContain(`## ${copyOf("24")}: good`);
      expect(result.log).toContain(`closed ${copyOf("24")} of a program`);
      expect(result.copies.join()).toContain(copyOf("06"));
      expect(result.copies.join()).not.toContain(copyOf("24"));
    },
  );
say(
  'an "Edit Data" that gives no workbook keeps the deck open, whatever Excel says',
  {
    only: ["27"],
    world: { noBook: true, reuse: "-Embedding" },
    on: `if ($event -eq 'activated') { @(Get-Alive 'EXCEL')[-1].books = @() }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("gave no workbook");
    expect(result.log.join()).not.toContain(
      `closed ${copyOf("27")} of a program`,
    );
    expect(result.copies.join()).toContain(copyOf("27"));
  },
);
say(
  "a workbook that somebody opens in the Excel behind a chart stays open",
  {
    only: ["27"],
    on: `if ($event -eq 'book-closed' -and $chart -eq 1) { @(Get-Alive 'EXCEL')[-1].books += [pscustomobject]@{ key = 1; name = 'Budget.xlsx'; saved = $false } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("stays open, because");
    expect(running(result).join()).toMatch(/^EXCEL \d+$/);
    expect(quits(result).every((x) => x.includes("with 0"))).toBe(true);
  },
);
say(
  "an Excel that doesn't say what is open in it stays",
  {
    only: ["27"],
    on: `if ($event -eq 'book-closed' -and $chart -eq 1) { @(Get-Alive 'EXCEL')[-1].answers = $false }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("doesn't say what is open in it");
    expect(running(result).join()).toContain("EXCEL");
    expect(result.copies.join()).toContain(copyOf("27"));
  },
);
say(
  "a workbook that opens in an Excel from before stays open there",
  {
    only: ["27"],
    world: { reuse: "", processes: [program(7, "EXCEL", { books: [mine] })] },
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(running(result)).toContain("EXCEL 7");
    expect(result.log.join()).not.toMatch(/workbook|Excel/);
    expect(result.report).toContain("isn't shown to belong to this check");
  },
);
say(
  "an Excel that ends during the comparison is a fault",
  {
    only: ["27"],
    on: `if ($event -eq 'series' -and $chart -eq 1) { @(Get-Alive 'EXCEL')[-1].ends = 0 }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("ended by itself while chart 1");
  },
);
say(
  "an Excel with the same ID and another start isn't the same Excel",
  {
    only: ["27"],
    on: `if ($event -eq 'series' -and $chart -eq 1) { @(Get-Alive 'EXCEL')[-1].start += '5' }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(running(result).join()).toContain("EXCEL");
    expect(result.log.join()).not.toContain("workbook of chart 1");
  },
);
say(
  "an Excel may need a moment to end",
  { only: ["27"], world: { excelDelay: 20_000 } },
  (result) => {
    expect(result.code, result.out).toBe(0);
    expect(running(result)).toEqual([]);
  },
);
say(
  "a chart without any series is asked again after 2 seconds",
  {
    only: ["27"],
    on: `if ($event -eq 'activated') { $World.noSeries = $chart -eq 1; $World.skip = $World.clock } elseif ($event -eq 'wait' -and $World.clock -ge $World.skip + 2000) { $World.noSeries = $false }`,
  },
  (result) => {
    expect(result.code, result.out).toBe(0);
    expect(result.report).toContain("came back without any series");
  },
);
say(
  "a chart that stays without any series is a fault",
  { only: ["27"], world: { noSeries: true } },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("PowerPoint shows 0 series");
  },
);
for (const [what, on] of [
  ["another number", "number:3.6"],
  ["a truth value", "truth:true"],
  ["0 for nothing", "number:0"],
  ["1E-10 for nothing", "number:1E-10"],
] as const)
  for (const where of ["cells", "series"])
    say(
      `${what} in the ${where} is a fault`,
      {
        only: ["27"],
        on: `if ($event -eq 'open') { $c = $Decks.'${copyOf("27")}'.charts[0]; ${where === "cells" ? `$c.cells | Add-Member -Force NoteProperty 'B3' '${on}'` : `$c.series[0].values[1] = '${on}'`} }`,
      },
      (result) => {
        expect(result.code).toBe(1);
        expect(result.report).toContain(
          "series 1, values: the file has nothing",
        );
        expect(result.report).toContain("Of 2 charts, 1 agree");
      },
    );

// ---- "Edit Data" of the old template

say(
  'an Excel that came while "Edit Data" failed can have its workbook, so the deck stays open',
  {
    only: ["01", "24"],
    on: `if ($event -eq 'activate' -and $chart -eq 2) { $e = New-Process 'EXCEL'; $e.books += [pscustomobject]@{ key = 1; name = 'Chart'; saved = $false } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.log.join()).not.toContain(
      `closed ${copyOf("01")} of a program`,
    );
    expect(result.copies.join()).toContain(copyOf("01"));
    expect(result.log).toContain(`closed ${copyOf("24")} of a program`);
  },
);
say(
  "an Excel that says nothing is open in it has no workbook of a chart",
  { only: ["01"], world: { processes: [program(7, "EXCEL")] } },
  (result) => {
    expect(result.code, result.out).toBe(0);
    expect(running(result)).toEqual(["EXCEL 7"]);
  },
);
say(
  '"Edit Data" that fails in another deck, or with another number, is a fault',
  {
    only: ["01", "27"],
    on: `if ($event -eq 'open') { if ($deck -eq '01') { $Decks.'${copyOf("01")}'.charts[1].fails = -2147467259 } else { $Decks.'${copyOf("27")}'.charts[0].fails = ${String(0xb0d7019e - 2 ** 32)} } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("fails: 0x80004005");
    expect(result.report).toContain("fails: 0xB0D7019E");
  },
);

// ---- PowerPoint

say(
  "a deck that changed stays open, and the next one is checked beside it",
  {
    only: ["23", "24"],
    on: `if ($event -eq 'export' -and $deck -eq '23') { @(Get-Alive 'POWERPNT')[0].decks[0].saved = 0 }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("The deck changed while it was open");
    expect(running(result).join()).toMatch(/^POWERPNT \d+$/);
    expect(quits(result)).toEqual([]);
    expect(result.copies.join()).toContain(copyOf("23"));
    expect(result.log).toContain(`closed ${copyOf("24")} of a program`);
  },
);
say(
  "a deck that somebody changed after the double-click stays open",
  {
    on: `if ($event -eq 'clicked' -and $deck -eq '24') { @(Get-Alive 'POWERPNT')[0].decks[0].saved = 0 }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(running(result).length).toBe(1);
    expect(result.copies.join()).toContain(copyOf("24"));
  },
);
say(
  "only the whole path makes a deck the one that was opened",
  {
    on: `if ($event -eq 'open') { $World.other = $spec.deck + ' (1).pptx' }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("Another deck came up");
    expect(result.log.join()).not.toContain("(1).pptx of");
    expect(running(result).length).toBe(1);
  },
);
say(
  "a PowerPoint that somebody opens meanwhile is left alone",
  {
    on: `if ($event -eq 'new-powerpoint') { $p = New-Process 'POWERPNT'; $p.decks += [pscustomobject]@{ path = 'C:\\mine.pptx'; saved = 0 } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.log.join()).not.toMatch(/opened|closed|asked/);
    expect(running(result).length).toBe(1);
  },
);
say(
  "somebody's deck in the PowerPoint of the check keeps it open",
  {
    on: `if ($event -eq 'export') { $p = @(Get-Alive 'POWERPNT')[0]; if ($p.decks.Count -eq 1) { $p.decks += [pscustomobject]@{ path = 'C:\\mine.pptx'; saved = 0 } } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("mine.pptx");
    expect(quits(result)).toEqual([]);
    expect(result.log).toContain(`closed ${copyOf("24")} of a program`);
  },
);
say(
  "a PowerPoint that gives no answer stays, with its deck",
  {
    on: `if ($event -eq 'export') { @(Get-Alive 'POWERPNT')[0].answers = $false }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(running(result).length).toBe(1);
    expect(result.log.join()).not.toMatch(/closed \d\d|asked/);
    expect(result.copies.join()).toContain(copyOf("24"));
  },
);
say(
  "without a list of processes everything stays and is named",
  {
    only: ["27"],
    on: `if ($event -eq 'activated') { $World.noList = $true }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.log.join()).not.toMatch(/closed|asked/);
    expect(result.copies.join()).toContain(copyOf("27"));
    expect(result.report).toContain("Nobody knows what still runs");
    expect(result.report).toMatch(/POWERPNT with the ID \d+/);
  },
);
for (const event of ["export", "activate", "activated"])
  say(
    `a deck that hangs at ${event} stays open and is named, and the next one is checked`,
    {
      only: ["06", "24"],
      limit: 15,
      on: `if ($event -eq '${event}' -and $deck -eq '06') { Save-World; Start-Sleep 999 }`,
    },
    (result) => {
      expect(result.code).toBe(1);
      expect(result.report).toContain("It hangs");
      expect(result.report).toMatch(/POWERPNT with the ID \d+/);
      expect(result.copies.join()).toContain(copyOf("06"));
      expect(result.log.join()).not.toContain(
        `closed ${copyOf("06")} of a program`,
      );
      expect(result.log).toContain(`closed ${copyOf("24")} of a program`);
      expect(quits(result)).toEqual([]);
    },
  );
say(
  "a check that can't even end itself keeps the copies and is named",
  {
    limit: 15,
    on: `if ($event -eq 'clicked' -and $deck -eq '24') { Save-World; $Shared.until = [DateTime]::MaxValue; Start-Sleep 45; [Environment]::Exit(0) }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toMatch(/PowerShell .* with the ID \d+ didn't end/);
    expect(result.copies.join()).toContain(copyOf("24"));
    expect(result.log.join()).not.toContain("one-slide-is-cut");
  },
);
say(
  "an answer that belongs to another opening doesn't count",
  {
    only: ["23", "24"],
    on: `if ($event -eq 'export') { $f = Join-Path $folder 'answer.jsonl'; if ($deck -eq '23') { Copy-Item $f (Join-Path $Here 'late') -Force } else { Copy-Item (Join-Path $Here 'late') $f } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("a line of another opening");
    expect(result.report).toContain(`## ${copyOf("23")}: good`);
  },
);
say(
  "a copy that isn't the file that was read isn't opened",
  {
    on: `if ($event -eq 'new-powerpoint') { [IO.File]::AppendAllText($spec.deck, 'x') }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("isn't the file that was read");
    expect(result.log).not.toContain(`opened ${copyOf("24")}`);
  },
);
say(
  "PowerPoint that shows the deck and crashes a second later is a fault",
  {
    on: `if ($event -eq 'clicked') { $World.skip = $World.clock } elseif ($event -eq 'wait' -and $World.skip -and $World.clock -ge $World.skip + 1500 -and $deck -ne 'on') { foreach ($p in Get-Alive 'POWERPNT') { $p.ends = 0 } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("has ended by itself");
  },
);
say(
  "an error while a dialog is read leaves PowerPoint open, and names it",
  { on: `if ($event -eq 'dialogs') { throw 'no dialog' }` },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("This may still be open");
    expect(result.copies.join()).toContain(copyOf("24"));
  },
);

say(
  "Ctrl+C lets the check close the deck that is open, and names the decks after it",
  {
    only: ["23", "24"],
    stopAfter: `opened ${copyOf("23")}`,
    on: `if ($event -eq 'export') { Start-Sleep 2 }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("The check was stopped");
    expect(result.log).not.toContain(`opened ${copyOf("24")}`);
    expect(result.log).toContain(`closed ${copyOf("23")} of a program`);
    expect(running(result)).toEqual([]);
    expect(result.copies).toEqual([]);
  },
);

// ---- Dialogs

say(
  "a dialog over a good deck is a fault, with each of its words",
  {
    on: `if ($event -eq 'clicked' -and $deck -eq '24') { @(Get-Alive 'POWERPNT')[0].dialogs += [pscustomobject]@{ window = 5; title = 'PowerPoint'; words = @('First words') } } elseif ($event -eq 'dialogs') { foreach ($d in @(Get-Alive 'POWERPNT')[0].dialogs) { if ($d.window -eq 5 -and $World.clock % 1000 -eq 750) { $d.words = @('Later words') } } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("First words");
    expect(result.report).toContain("Later words");
    expect(running(result)).toEqual([]);
  },
);
for (const words of [
  "Access denied to C:\\\\Temp\\\\damaged.pptx",
  "PowerPoint cannot find problem with content.pptx. Check the path and file name.",
  "You don't have permission. There is a problem with content in it.",
])
  say(
    `"${words}" doesn't show that the damage was noticed`,
    { world: { damage: [words] } },
    (result) => {
      expect(result.code).toBe(3);
      expect(result.report).toContain(words);
      expect(result.report).toContain("nobody knows whether it noticed");
    },
  );
say(
  "a dialog without words decides nothing, and stays open",
  { world: { damage: [] } },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("nobody knows whether it noticed");
    expect(running(result).length).toBe(1);
    expect(result.log.join()).not.toContain("closed the dialog");
  },
);
say(
  "a damaged deck that PowerPoint shows is a fault",
  {
    on: `if ($event -eq 'clicked' -and $deck -eq 'on') { $p = @(Get-Alive 'POWERPNT')[0]; $p.dialogs = @(); $p.decks += [pscustomobject]@{ path = $spec.deck; saved = -1 } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("wouldn't notice a damaged deck");
    expect(DAMAGE).toContain("problem with content");
  },
);

// ---- Macros

const KEY =
  "CurrentUser\\Software\\Microsoft\\Office\\16.0\\PowerPoint\\Security";
const warnings = (value: unknown) => [{ key: KEY, name: "VBAWarnings", value }];
const place = (value?: string) => [
  { key: `${KEY}\\Trusted Locations\\Location1`, name: "", value: null },
  ...(value === undefined
    ? []
    : [
        {
          key: `${KEY}\\Trusted Locations\\Location1`,
          name: "Path",
          value,
        },
      ]),
];
for (const [what, settings, isOpened] of [
  ["VBAWarnings 2", warnings(2), true],
  ["VBAWarnings 4", warnings(4), true],
  ["VBAWarnings 1", warnings(1), false],
  ["VBAWarnings 3", warnings(3), false],
  ["VBAWarnings as a text", warnings("2"), false],
  ["another folder that is trusted", place("C:\\Trusted"), true],
  ["a trusted folder that can't be found", place("C:\\missing"), false],
  ["a trusted folder without a path", place(), false],
  ["a trusted folder around the decks", "root", false],
] as const)
  say(
    `deck 18 with ${what} is ${isOpened ? "double-clicked" : "reported as not checked"}`,
    {
      only: ["18"],
      ...(settings === "root"
        ? {
            on: `if ($event -eq 'list') { $World.settings = @([pscustomobject]@{ key = '${KEY}\\Trusted Locations\\L'; name = ''; value = $null }, [pscustomobject]@{ key = '${KEY}\\Trusted Locations\\L'; name = 'Path'; value = [IO.Path]::GetTempPath() }) }`,
          }
        : { world: { settings } }),
    },
    (result) => {
      // It is the only deck, so there is none without macros to damage.
      expect(result.code).toBe(3);
      expect(result.log).toContain(`opened ${copyOf("18")}`);
      expect(result.log.includes(`double-clicked ${copyOf("18")}`)).toBe(
        isOpened,
      );
      expect(result.report.includes("its macros could run")).toBe(!isOpened);
    },
  );
say(
  "deck 18 isn't double-clicked when the settings can't be read",
  { only: ["18"], world: { noSettings: true } },
  (result) => {
    expect(result.code).toBe(3);
    expect(result.report).toContain("can't be read");
    expect(result.log).not.toContain(`double-clicked ${copyOf("18")}`);
  },
);

// ---- Files that can't be read in one way

const edit =
  (name: string, from: string | RegExp, to: string): Change =>
  (parts) => {
    const text = String(parts.get(name));
    const changed = text.replace(from, () => to);
    if (changed === text) throw new Error(`Nothing changed in ${name}`);
    parts.set(name, changed);
  };
const inBook =
  (from: string, to: string): Change =>
  (parts) => {
    const name = "ppt/embeddings/book1.xlsx";
    const book = parts.get(name);
    if (!(book instanceof Buffer)) throw new Error("There is no workbook");
    parts.set(
      name,
      writeZip(
        readZip(book).map((entry) => ({
          name: entry.name,
          data: entry
            .bytes()
            .toString()
            .replace(from, () => to),
        })),
      ),
    );
  };
const wide =
  (name: string): Change =>
  (parts) => {
    parts.set(name, Buffer.from(`\uFEFF${String(parts.get(name))}`, "utf16le"));
  };
const all =
  (...changes: ReadonlyArray<Change>): Change =>
  (parts) => {
    for (const change of changes) change(parts);
  };
const TYPES = "[Content_Types].xml";
const MAIN = "ppt/presentation.xml";
const MAIN_RELS = "ppt/_rels/presentation.xml.rels";
const CHART = "ppt/charts/chart1.xml";
const CHART_RELS = "ppt/charts/_rels/chart1.xml.rels";
const VBA =
  '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="charts/chart1.xml"/></Relationships>';
const IGNORED = (space: string) =>
  `<x:sldId xmlns:x="${space}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" id="300"/></p:sldIdLst>`;

for (const [what, change, fault] of [
  [
    "a workbook that isn't in the archive",
    (parts) => parts.delete("ppt/embeddings/book1.xlsx"),
    "isn't in the archive",
  ],
  [
    "a chart without its relation to the workbook",
    edit(CHART_RELS, /<Relationship .*\/>/, ""),
    "has no relation rId1",
  ],
  [
    "a workbook outside of the deck",
    edit(CHART_RELS, 'xlsx"', 'xlsx" TargetMode="External"'),
    "lies outside",
  ],
  [
    "a relation of an unknown type",
    edit(CHART_RELS, /Type="[^"]*"/, 'Type="urn:wrong/package"'),
    "unknown type urn:wrong/package",
  ],
  [
    "two relations with one name",
    edit(MAIN_RELS, 'Id="rId2"', 'Id="rId1"'),
    "the relation rId1 twice",
  ],
  [
    "a slide without its charts",
    edit("ppt/slides/slide2.xml", /<p:graphicFrame>[^]*<\/p:graphicFrame>/, ""),
    "a chart that is on no slide",
  ],
  [
    "a chart without any value",
    edit(
      CHART,
      /<c:val>[^]*?<\/c:val>/,
      '<c:val><c:numRef><c:f>S1!$B$2:$B$4</c:f><c:numCache><c:ptCount val="3"/></c:numCache></c:numRef></c:val>',
    ),
    "has no full values",
  ],
  [
    "two values in one point",
    edit(CHART, "<c:v>3.5</c:v>", "<c:v>3.5</c:v><c:v>4</c:v>"),
    "2 <v>",
  ],
  [
    "a point after the last one",
    edit(CHART, '<c:pt idx="2"><c:v>-2</c:v>', '<c:pt idx="3"><c:v>-2</c:v>'),
    "a point 3",
  ],
  [
    "two values in one cell",
    inBook("<v>3.5</v>", "<v>3.5</v><v>4</v>"),
    "2 <v>",
  ],
  ["another number in a cell", inBook("<v>3.5</v>", "<v>3.6</v>"), "has 3.6"],
  [
    "TRUE in a cell beside 1",
    all(
      edit(CHART, "<c:v>3.5</c:v>", "<c:v>1</c:v>"),
      inBook('"B2"><v>3.5</v>', '"B2" t="b"><v>1</v>'),
    ),
    "has true",
  ],
  [
    "an empty cell beside 0",
    edit(
      CHART,
      '<c:pt idx="2"><c:v>-2',
      '<c:pt idx="1"><c:v>0</c:v></c:pt><c:pt idx="2"><c:v>-2',
    ),
    "has nothing",
  ],
  [
    "1E-10 beside 0",
    all(
      edit(CHART, "<c:v>3.5</c:v>", "<c:v>0</c:v>"),
      inBook("<v>3.5</v>", "<v>1E-10</v>"),
    ),
    "has 1e-10",
  ],
  [
    "two roots in the list of types",
    edit(TYPES, "<Types", "<Types/><Types"),
    "two roots",
  ],
  [
    "two roots in the relations",
    edit(MAIN_RELS, "<Relationships", "<Relationships/><Relationships"),
    "two roots",
  ],
  [
    "a slide that isn't XML",
    edit("ppt/slides/slide1.xml", "</p:sld>", ""),
    "no end",
  ],
  [
    "a slide of the other form that may be ignored",
    edit(
      MAIN,
      "</p:sldIdLst>",
      IGNORED("http://purl.oclc.org/ooxml/presentationml/main"),
    ),
    "mixes the two forms",
  ],
  [
    "macros that only a relation names",
    edit(MAIN_RELS, "</Relationships>", VBA),
    "has macros",
  ],
  [
    "macros that a relation in UTF-16 names",
    all(edit(MAIN_RELS, "</Relationships>", VBA), wide(MAIN_RELS)),
    "has macros",
  ],
  [
    "macros that the types in UTF-16 name",
    all(
      edit(
        TYPES,
        "</Types>",
        '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
      ),
      wide(TYPES),
    ),
    "has macros",
  ],
  [
    "macros in a part that hides them",
    (parts) =>
      parts.set(
        "ppt/hidden.xlsx",
        Buffer.concat([
          Buffer.from("d0cf11e0", "hex"),
          Buffer.from("_VBA_PROJECT", "utf16le"),
        ]),
      ),
    "has macros",
  ],
] satisfies ReadonlyArray<readonly [string, Change, string]>)
  say(
    `${what} is a fault, and the deck isn't opened`,
    { only: ["27"], decks: [madeDeck("27", change)] },
    (result) => {
      expect(result.code).toBe(1);
      expect(result.report).toContain(fault);
      expect(result.log).toEqual([]);
    },
  );

for (const [what, change] of [
  [
    "an element in the list of slides that may be ignored",
    edit(MAIN, "</p:sldIdLst>", IGNORED("urn:new")),
  ],
  [
    "single quotes and other prefixes",
    all(
      edit("ppt/slides/slide2.xml", /r:id="rId1"/, "q:id = 'rId1'"),
      edit(
        "ppt/slides/slide2.xml",
        'xmlns:r="',
        `xmlns:q='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xmlns:r="`,
      ),
    ),
  ],
  ["its relations in UTF-16", wide(MAIN_RELS)],
] satisfies ReadonlyArray<readonly [string, Change]>)
  say(
    `a deck with ${what} is good`,
    { only: ["27"], decks: [madeDeck("27", change)] },
    (result) => {
      expect(result.code, result.out).toBe(0);
    },
  );

say(
  "deck 18 whose macros have another name is never double-clicked with macros on",
  {
    only: ["18"],
    decks: [
      madeDeck(
        "18",
        all(
          (parts) => {
            parts.set("ppt/other.bin", parts.get("ppt/vbaProject.bin") ?? "");
            parts.delete("ppt/vbaProject.bin");
          },
          edit(MAIN_RELS, "vbaProject.bin", "other.bin"),
          edit(TYPES, "/ppt/vbaProject.bin", "/ppt/other.bin"),
        ),
      ),
    ],
    world: { settings: warnings(1) },
  },
  (result) => {
    expect(result.code).toBe(3);
    expect(result.log).not.toContain(`double-clicked ${copyOf("18")}`);
  },
);
say(
  "one deck that can't be read doesn't stop the others",
  {
    only: ["23", "24"],
    decks: [
      { ...madeDeck("23"), bytes: Buffer.from("nothing") },
      madeDeck("24"),
    ],
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain(`## ${copyOf("23")}: a fault`);
    expect(result.report).toContain(`## ${copyOf("24")}: good`);
  },
);

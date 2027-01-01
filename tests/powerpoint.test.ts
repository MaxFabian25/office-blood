/**
 * The program that opens the release decks in PowerPoint, on a computer whose Windows and Office are stand-ins. Each test runs it as somebody
 * does, and looks at what it says, how it ends, and what it did to the programs of that computer.
 */
import { expect, test } from "bun:test";
import * as fs from "node:fs";
import * as path from "node:path";
import { deflateSync } from "node:zlib";
import { isAboutContent } from "./powerpoint/check.ts";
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

// CI has no Windows, so only a computer with one runs this.
test.skipIf(!fs.existsSync(POWERSHELL))(
  "real windows are read and closed, and a real object that fails doesn't look empty",
  () => {
    const cwd = "/mnt/c/Windows";
    const file = path.join(import.meta.dirname, "powerpoint/windows.ps1");
    const at = Bun.spawnSync(["wslpath", "-w", file]).stdout.toString().trim();
    const { stdout, stderr } = Bun.spawnSync(
      [
        POWERSHELL,
        "-NoProfile",
        "-STA",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        at,
      ],
      { cwd },
    );
    expect(stdout.toString().trim(), stderr.toString()).toBe("All good");
  },
  PATIENCE,
);

/** The programs that still run, such as `EXCEL 7`. */
const running = ({ processes, clock }: Result) =>
  processes
    .filter(({ ends }) => ends < 0 || ends > clock)
    .map(({ name, id }) => `${name} ${String(id)}`);
const quits = ({ log }: Result) => log.filter((x) => x.startsWith("asked"));
const copyOf = (number: string) => madeDeck(number).file;
/** A PNG of one point, with this size in its head, these packed points and a sum that is right or not. */
const png = (size: number, packed: Uint8Array, isSummed = true) => {
  const chunk = (kind: string, data: Buffer) => {
    const body = Buffer.concat([Buffer.from(kind), data]);
    const [length, sum] = [Buffer.alloc(4), Buffer.alloc(4)];
    length.writeUInt32BE(data.length);
    sum.writeUInt32BE(isSummed ? Bun.hash.crc32(body) : 1);
    return Buffer.concat([length, body, sum]);
  };
  return Buffer.concat([
    Buffer.from("89504e470d0a1a0a", "hex"),
    chunk(
      "IHDR",
      Buffer.from(`0000000${String(size)}000000010800000000`, "hex"),
    ),
    chunk("IDAT", Buffer.from(packed)),
    chunk("IEND", Buffer.alloc(0)),
  ]).toString("base64");
};

// ---- Good decks

say(
  "all decks are good, and nothing stays open",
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
    // One piece more than faults, and every deck but one is missing.
    expect(result.report.split("It isn't in the folder").length).toBe(
      DECKS.length,
    );
    expect(result.report).toContain(`## ${copyOf("24")}: good`);
  },
);
say(
  "a file that isn't one of the decks is a fault",
  { decks: [madeDeck("24"), { ...madeDeck("24"), file: "24-old.pptx" }] },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("24-old.pptx isn't one of the 30 decks");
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
    world: { noBook: true, reuse: '"EXCEL.EXE" -Embedding' },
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
  "an Excel that a person opens, and that gets the workbook of a chart, stays",
  {
    only: ["27"],
    on: `if ($event -eq 'activate' -and $chart -eq 1) { $e = New-Process 'EXCEL' '"EXCEL.EXE" /x' ; $World.reuse = $e.command } elseif ($event -eq 'activate') { $World.reuse = 'none' }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(running(result).join()).toContain("EXCEL");
    expect(result.report).toContain("isn't shown to belong to this check");
    // The one of the second chart is the check's, and the person's isn't.
    const [theirs] = result.processes.filter((x) => x.command.endsWith("/x"));
    expect(theirs?.ends).toBe(-1);
    expect(quits(result).join()).not.toContain(`Excel ${String(theirs?.id)}`);
    expect(result.log.join()).not.toContain("workbook of chart 1,");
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

say(
  "a cell that can't be read isn't an empty one",
  {
    only: ["27"],
    on: `if ($event -eq 'activated') { $World.fail = @('Value2') }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("Value2 failed");
  },
);
for (const [what, on] of [
  ["a list of workbooks that can't be read", "$World.fail = @('Workbooks')"],
  [
    "a number of files in Protected View that can't be read",
    "$World.fail = @('ProtectedViewWindows')",
  ],
  ["a file in Protected View", "@(Get-Alive 'EXCEL')[-1].views = 1"],
] as const)
  say(
    `${what} keeps the Excel behind a chart open`,
    {
      only: ["27"],
      on: `if ($event -eq 'book-closed' -and $chart -eq 1) { ${on} }`,
    },
    (result) => {
      expect(result.code).toBe(1);
      // The second chart has an Excel of its own.
      expect(
        quits(result).filter((x) => x.includes("Excel")).length,
      ).toBeLessThan(2);
      expect(running(result).join()).toContain("EXCEL");
      expect(result.report).toContain("stays");
    },
  );
say(
  "an Excel from before whose start couldn't be read then isn't a new one",
  {
    only: ["27"],
    world: { reuse: "", processes: [program(7, "EXCEL", { start: "" })] },
    on: `if ($event -eq 'activate') { @(Get-Alive 'EXCEL')[0].start = '17' }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(running(result)).toContain("EXCEL 7");
    expect(result.log.join()).not.toMatch(/workbook|Excel/);
  },
);

// ---- "Edit Data" of the old template

say(
  "an Excel that comes at the last moment before deck 01 closes keeps it open",
  {
    only: ["01"],
    on: `if ($event -eq 'deck-saved' -and @(Get-Alive 'EXCEL').Count -eq 0) { $e = New-Process 'EXCEL'; $e.books += [pscustomobject]@{ key = 1; name = 'Chart'; saved = $false } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.log.join()).not.toContain(
      `closed ${copyOf("01")} of a program`,
    );
    expect(result.copies.join()).toContain(copyOf("01"));
  },
);
say(
  'an Excel that needs a second to come up after a failed "Edit Data" counts',
  {
    only: ["01"],
    on: `if ($event -eq 'activate' -and $chart -eq 3) { $World.skip = $World.clock } elseif ($event -eq 'wait' -and $World.skip -and $World.clock -ge $World.skip + 1500 -and @(Get-Alive 'EXCEL').Count -eq 0) { $e = New-Process 'EXCEL'; $e.books += [pscustomobject]@{ key = 1; name = 'Chart'; saved = $false } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.log.join()).not.toContain(
      `closed ${copyOf("01")} of a program`,
    );
  },
);
say(
  "deck 01 that can't be written isn't the known failure",
  { only: ["01"], world: { readOnly: -1 } },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("can't be written or has no window");
  },
);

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
for (const [where, event, opening] of [
  ["after a program opened it", "export", "program"],
  ["after the double-click", "clicked", "double-click"],
] as const)
  say(
    `a deck that somebody changed and saved ${where} stays, with its copy`,
    {
      on: `if ($event -eq '${event}' -and $deck -eq '24') { [IO.File]::AppendAllText($spec.deck, 'x') }`,
    },
    (result) => {
      expect(result.code).toBe(1);
      expect(result.log.join()).not.toContain(
        `closed ${copyOf("24")} of a ${opening}`,
      );
      expect(result.copies.join()).toContain(`-${opening}/${copyOf("24")}`);
    },
  );
for (const [what, on] of [
  [
    "a change that is saved while the deck closes",
    "[IO.File]::AppendAllText($spec.deck, 'x')",
  ],
  [
    "somebody's file beside the copy",
    "[IO.File]::WriteAllText((Join-Path $folder 'mine.pptx'), 'x')",
  ],
  [
    "somebody's picture in the place of one of the check's",
    "[IO.File]::WriteAllText((Join-Path $folder 'slide-01.png'), 'x')",
  ],
  [
    "somebody's picture with a number that no slide has",
    "[IO.File]::WriteAllText((Join-Path $folder 'slide-77.png'), 'x')",
  ],
] as const)
  say(
    `${what} is a fault, and isn't deleted`,
    {
      on: `if ($event -eq 'deck-closed' -and $deck -eq '24' -and $spec.job -eq 'program') { ${on} }`,
    },
    (result) => {
      expect(result.code).toBe(1);
      expect(result.copies.join()).toContain(`-program/${copyOf("24")}`);
      expect(result.copies.join()).not.toContain("-double-click/");
      expect(result.report).toContain("save that somewhere else before");
    },
  );
say(
  "a picture that comes beside a deck after a double-click isn't deleted",
  {
    on: `if ($event -eq 'deck-closed' -and $deck -eq '24' -and $spec.job -eq 'double-click') { [IO.File]::WriteAllText((Join-Path $folder 'slide-01.png'), 'x') }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.copies.join()).toContain("-double-click/slide-01.png");
    expect(result.copies.join()).not.toContain("-program/");
  },
);
say(
  "a picture that is there before PowerPoint saves one isn't overwritten",
  {
    on: `if ($event -eq 'opened' -and $deck -eq '24') { [IO.File]::WriteAllText((Join-Path $folder 'slide-01.png'), 'x') }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("slide-01.png is there already");
    expect(result.copies.join()).toContain("-program/slide-01.png");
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
for (const [what, on] of [
  [
    "with the same deck",
    "$p.decks += [pscustomobject]@{ path = $spec.deck; saved = -1 }",
  ],
  ["without a deck", ""],
  [
    "with a question",
    "$p.dialogs += [pscustomobject]@{ window = 5; title = 'PowerPoint'; words = @('Save your changes?') }",
  ],
] as const)
  say(
    `a PowerPoint ${what} that comes at the double-click, and that Windows didn't start for it, is left alone`,
    {
      on: `if ($event -eq 'click' -and $deck -eq '24') { $World.skip = $true; $p = New-Process 'POWERPNT' '/AUTOMATION'; ${on} }`,
    },
    (result) => {
      expect(result.code).toBe(1);
      expect(result.report).toContain("the double-click's");
      expect(running(result).join()).toMatch(/^POWERPNT \d+$/);
      expect(result.log.join()).not.toMatch(
        /of a double-click|closed the dialog/,
      );
      // The one before was for the opening by a program.
      expect(quits(result).length).toBe(1);
      expect(result.copies.join()).toContain(`-double-click/${copyOf("24")}`);
    },
  );
say(
  "a PowerPoint that comes beside the one of the double-click is left alone",
  {
    on: `if ($event -eq 'clicked' -and $deck -eq '24') { $p = New-Process 'POWERPNT'; $p.decks += [pscustomobject]@{ path = 'C:\\mine.pptx'; saved = 0 } }`,
  },
  (result) => {
    expect(running(result).length).toBe(1);
    // The one that a program opened, and the one of the double-click.
    expect(quits(result).length).toBe(2);
  },
);
say(
  "a PowerPoint that is new and has something open already is somebody else's",
  {
    on: `if ($event -eq 'new-powerpoint') { $p = New-Process 'POWERPNT' '/AUTOMATION'; $p.decks += [pscustomobject]@{ path = 'C:\\mine.pptx'; saved = -1 } }`,
  },
  (result) => {
    expect(result.code).toBe(1);
    expect(result.log.join()).not.toMatch(/opened|closed|asked/);
  },
);
for (const list of ["Presentations", "ProtectedViewWindows"])
  say(
    `a PowerPoint whose ${list} can't be read stays`,
    {
      on: `if ($event -eq 'deck-closed') { @(Get-Alive 'POWERPNT')[0].decks += [pscustomobject]@{ path = 'C:\\mine.pptx'; saved = 0 }; $World.fail = @('${list}') }`,
    },
    (result) => {
      expect(result.code).toBe(1);
      expect(quits(result)).toEqual([]);
      expect(running(result).length).toBe(1);
    },
  );
for (const [what, picture] of [
  ["that ends early", "iVBORw0KGgo="],
  ["whose points can't be unpacked", png(1, Buffer.alloc(10))],
  ["that has fewer points than it says", png(2, deflateSync(Buffer.alloc(2)))],
  ["with a wrong sum", png(1, deflateSync(Buffer.alloc(2)), false)],
] as const)
  say(`a picture ${what} is a fault`, { world: { picture } }, (result) => {
    expect(result.code).toBe(1);
    expect(result.report).toContain("no picture of slide-01.png, slide-02.png");
  });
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
  "Unable to open and repair C:\\\\problem with content here\\\\one-slide-is-cut.pptx",
  "Unable to open and repair C:\\\\problem with content here",
  "PowerPoint can't repair 'problem with content.pptx'.",
  "Online content is disabled. Repair Office?",
  "There is a problem with content controls.",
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
const CUT = "C:\\a folder\\one-slide-is-cut.pptx";
for (const [what, body] of [
  ["with its name", [DAMAGE]],
  ["with its path", [DAMAGE.replace("one-slide-is-cut.pptx", CUT)]],
  [
    "with its path in quotes",
    [DAMAGE.replace("one-slide-is-cut.pptx", `"${CUT}"`)],
  ],
  ["in several texts", DAMAGE.split(/(?<=with |pptx\.) /)],
  ["in lines", [DAMAGE.replaceAll(" can ", "\ncan\n")]],
  ["read from a picture", ["(in its picture) Microsoft PowerPoint " + DAMAGE]],
  [
    "in Danish",
    [
      "PowerPoint fandt et problem med indhold i one-slide-is-cut.pptx. PowerPoint kan forsøge at reparere præsentationen.",
    ],
  ],
] as const)
  test(`an offer to repair this deck counts ${what}`, () => {
    expect(isAboutContent(body, CUT)).toBe(true);
  });
for (const [what, body] of [
  ["of another deck", [DAMAGE.replace("one-slide-is-cut", "other")]],
  [
    "of a deck with that name in another folder",
    [DAMAGE.replace("one-slide-is-cut.pptx", CUT.replace("a folder", "mine"))],
  ],
  [
    "in the name of a folder, in two texts",
    [
      "Unable to open and repair C:\\Temp\\office-blood-",
      "problem with content here\\one-slide-is-cut.pptx",
    ],
  ],
  [
    "in the name of a folder, word for word",
    [`Access denied to C:\\${DAMAGE}\\one-slide-is-cut.pptx`],
  ],
  ["without the repair", [DAMAGE.replace(/ PowerPoint can .*/, "")]],
] as const)
  test(`an offer ${what} doesn't count`, () => {
    expect(isAboutContent(body, CUT)).toBe(false);
  });
say(
  "another PowerPoint that offers a repair doesn't show that the damage was noticed",
  {
    world: { damage: ["This file is locked for editing."] },
    on: `if ($event -eq 'clicked' -and $deck -eq 'on') { $p = New-Process 'POWERPNT'; $p.dialogs += [pscustomobject]@{ window = 78; title = 'Microsoft PowerPoint'; words = @('${DAMAGE}') } }`,
  },
  (result) => {
    expect(result.code).toBe(3);
    expect(result.report).toContain("locked for editing");
    expect(result.report).toContain("isn't shown to be the check's says: ");
    expect(result.report).toContain("nobody knows whether it noticed");
    expect(result.log.join()).not.toContain("closed the dialog 78");
    expect(running(result).length).toBe(1);
  },
);
say(
  "a dialog of another PowerPoint doesn't take the place of its own, which comes later",
  {
    world: { damage: [] },
    on: `if ($event -eq 'clicked' -and $deck -eq 'on') { $own = @(Get-Alive 'POWERPNT')[0]; $own.dialogs = @(); $p = New-Process 'POWERPNT'; $p.dialogs += [pscustomobject]@{ window = 78; title = 'PowerPoint'; words = @('Save?') }; $World.late = $World.clock + 9000 } elseif ($event -eq 'wait' -and $World.late -gt 0 -and $World.clock -ge $World.late) { $World.late = 0; @(Get-Alive 'POWERPNT')[0].dialogs += [pscustomobject]@{ window = 77; title = 'PowerPoint'; words = @('${DAMAGE}') } }`,
  },
  (result) => {
    expect(result.code, result.report).toBe(0);
    expect(running(result).length).toBe(1);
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
const MC =
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable';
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
    edit(CHART_RELS, /Target="[^"]*"/, 'Target="Book1" TargetMode="External"'),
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
    "to be ignored",
  ],
  [
    "a slide of the other form",
    edit(
      MAIN,
      "</p:sldIdLst>",
      '<x:sldId xmlns:x="http://purl.oclc.org/ooxml/presentationml/main" id="300"/></p:sldIdLst>',
    ),
    "mixes the two forms",
  ],
  [
    "macros that only a relation names",
    edit(MAIN_RELS, "</Relationships>", VBA),
    "has macros",
  ],
  [
    "macros that only a list of relations with another spelling names",
    (parts) =>
      parts.set(
        "ppt/slides/_rels/slide1.xml.RELS",
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${VBA.replace("charts/", "../charts/")}`,
      ),
    "isn't a plain list of relations",
  ],
  [
    "a list of relations with another spelling and another type",
    all(
      (parts) =>
        parts.set(
          "ppt/slides/_rels/slide1.xml.RELS",
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
        ),
      edit(
        TYPES,
        "</Types>",
        '<Override PartName="/ppt/slides/_rels/slide1.xml.RELS" ContentType="application/xml"/></Types>',
      ),
    ),
    "isn't a plain list of relations",
  ],
  [
    "a list of relations that lies elsewhere",
    (parts) =>
      parts.set("ppt/slide1.xml.rels", String(parts.get("_rels/.rels"))),
    "isn't a plain list of relations",
  ],
  [
    "a list of relations that only its type names",
    all(
      (parts) => parts.set("ppt/slide1.xml", String(parts.get("_rels/.rels"))),
      edit(
        TYPES,
        "</Types>",
        '<Override PartName="/ppt/slide1.xml" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
      ),
    ),
    "isn't a plain list of relations",
  ],
  [
    "a relation inside of a relation",
    edit(
      MAIN_RELS,
      "/></Relationships>",
      `>${VBA.replace("</Relationships>", "")}</Relationship></Relationships>`,
    ),
    "has something inside",
  ],
  [
    "a relation with an attribute that nobody knows",
    edit(MAIN_RELS, 'Id="rId2"', 'Id="rId2" xml:base="/ppt/"'),
    "has the unknown attribute",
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
    "macros that the types want to be ignored",
    edit(
      TYPES,
      "</Types>",
      `<x:Default xmlns:x="http://schemas.openxmlformats.org/package/2006/content-types" ${MC}="x" Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>`,
    ),
    "to be ignored",
  ],
  [
    "macros that a relation in an unknown form names",
    edit(
      MAIN_RELS,
      "</Relationships>",
      `<x:Relationship xmlns:x="urn:new" ${MC}="x" Id="rId9" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="charts/chart1.xml"/></Relationships>`,
    ),
    "an element that may be ignored",
  ],
  [
    "an attribute to keep that nothing ignores",
    edit(
      MAIN,
      "</p:sldIdLst>",
      IGNORED("urn:new").replace(
        'mc:Ignorable="x"',
        'mc:PreserveAttributes="x:*"',
      ),
    ),
    "wants to keep x:*",
  ],
  [
    "a form that has to be understood",
    edit(
      MAIN,
      "</p:sldIdLst>",
      IGNORED("urn:new").replace("mc:Ignorable", "mc:MustUnderstand"),
    ),
    "MustUnderstand, which this reader doesn't know",
  ],
  [
    "a workbook outside that is inside too",
    edit(
      CHART_RELS,
      /Type="[^"]*" Target="[^"]*"/,
      `Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/./Book1.xlsx" TargetMode="External"`,
    ),
    "and the archive has that part",
  ],
  [
    "1E-400 beside 0",
    all(
      edit(CHART, "<c:v>3.5</c:v>", "<c:v>0</c:v>"),
      inBook("<v>3.5</v>", "<v>1E-400</v>"),
    ),
    "too small to be compared",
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
    "attributes to keep that may be ignored",
    edit(
      MAIN,
      "</p:sldIdLst>",
      IGNORED("urn:new").replace(' id="', ' mc:PreserveAttributes="x:*" id="'),
    ),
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

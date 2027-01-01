/** The program that opens the release decks in PowerPoint, with stand-ins for Windows, PowerPoint and Excel. */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fs from "node:fs";
import * as path from "node:path";
import { deflateSync } from "node:zlib";
import { isAboutContent, isPicture } from "./powerpoint/open.ts";
import { DAMAGE, nameOf, open, PICTURE, program } from "./powerpoint/run.ts";

// Each run starts PowerShell three times, and waits for its turn within this time.
setDefaultTimeout(180_000);

const clicked = (...numbers: ReadonlyArray<string>) => [
  ...numbers.map((number) => `double-clicked ${nameOf(number)}`),
  "double-clicked the damaged deck",
];

test.concurrent(
  "each deck is opened, and everything stays open and where it is",
  async () => {
    const numbers = ["01", "06", "15", "18", "24", "27"];
    const { code, out, log, processes, files, isSame, isCopySame } = await open(
      {
        only: numbers,
      },
    );
    // The numbers of deck 01 can't be compared.
    expect(code, out).toBe(3);
    // The stand-in logs each Close, Quit and Save too.
    expect(log).toEqual(clicked(...numbers));
    expect(processes.map(({ name }) => name)).toEqual(["POWERPNT", "EXCEL"]);
    expect(processes[0]?.decks.length).toBe(6);
    expect(processes[0]?.messages.length).toBe(1);
    // 5 charts of deck 06, 4 of deck 15 and 2 of deck 27.
    expect(processes[1]?.books).toBe(11);
    expect(out).toContain(`## ${nameOf("01")}: not fully checked`);
    for (const number of numbers) {
      if (number !== "01") expect(out).toContain(`## ${nameOf(number)}: good`);
      expect(isSame(number)).toBe(true);
      expect(isCopySame(number)).toBe(true);
      for (const name of ["slide-01.png", "slide-02.png"])
        expect(files.has(path.join(number, name))).toBe(true);
    }
    expect(out).toContain("## a deck with a damaged slide: good");
    expect(out).toContain(
      'Of 6 charts, 4 agree in the file, in PowerPoint and under "Edit Data", and 2 have their workbook outside of the deck.',
    );
    expect(out.split("fails with 0xB0D7019E").length).toBe(4);
    expect(out).toContain("This is open now: POWERPNT with the ID");
    expect(files.get("report.md")?.toString()).toContain("# What PowerPoint");
  },
);

test.concurrent.each(["POWERPNT", "EXCEL"] as const)(
  "nothing is opened or written while a %s runs",
  async (name) => {
    const { code, out, log, files } = await open({
      world: { processes: [program(7, name)] },
    });
    expect(code).toBe(2);
    expect(out).toContain(`This is open: ${name} with the ID 7`);
    expect(log).toEqual([]);
    expect(files.size).toBe(0);
  },
);

test.concurrent(
  "nothing is opened when Excel starts right after the first look",
  async () => {
    const { code, out, log } = await open({
      on: "if ($event -eq 'list') { $World.clock++; if ($World.clock -eq 1002) { [void](New-Process 'EXCEL') }; Save-World }",
    });
    expect(code).toBe(1);
    expect(out).toContain("came before the first deck, so nothing was opened");
    expect(log).toEqual([]);
  },
);

test.concurrent(
  "nothing is opened when Windows doesn't say what runs",
  async () => {
    const { code, out, log } = await open({ world: { noList: true } });
    expect(code).toBe(2);
    expect(out).toContain("Windows gave no list of processes");
    expect(log).toEqual([]);
  },
);

test.concurrent.each(["clicked-on", "exported", "ask-powerpoint"])(
  "a change that somebody saves into a copy stays (%s)",
  async (moment) => {
    const save = "[IO.File]::WriteAllText($script:saved, 'mine')";
    const { code, out, files } = await open({
      on:
        moment === "clicked-on"
          ? `if ($event -eq 'click' -and $deck -eq '24') { $script:saved = $path }; if ($event -eq 'click' -and $deck -eq 'cu') { ${save} }`
          : `if ($event -eq '${moment}' -and $deck -eq '24') { $script:saved = $path; ${save} }`,
    });
    expect(code).toBe(1);
    expect(files.get(path.join("24", nameOf("24")))?.toString()).toBe("mine");
    expect(out).toContain("Its copy was changed and saved");
  },
);

test.concurrent.each(["export", "exported"])(
  "somebody's file with the name of a picture stays (%s)",
  async (moment) => {
    const { code, out, files } = await open({
      on: `if ($event -eq '${moment}') { [IO.File]::WriteAllText((Join-Path (Split-Path -Parent $path) 'slide-01.png'), 'mine') }`,
    });
    expect(code).toBe(1);
    expect(files.get(path.join("24", "slide-01.png"))?.toString()).toBe("mine");
    expect(out).toContain("There is no picture of slide 1");
    expect(out).toContain("Slide 1 has no whole picture");
  },
);

test.concurrent(
  "an Excel that somebody starts stays open with the chart's workbook in it",
  async () => {
    const { code, out, log, processes } = await open({
      only: ["27"],
      on: "if ($event -eq 'activate' -and $chart -eq 1) { $e = New-Process 'EXCEL'; $e.books = 3 }",
    });
    expect(code, out).toBe(0);
    expect(log).toEqual(clicked("27"));
    expect(processes[1]?.books).toBe(5);
  },
);

test.concurrent(
  "an offer to repair from another PowerPoint doesn't show that the damage was noticed",
  async () => {
    const { code, out } = await open({
      world: { damage: [] },
      on: `if ($event -eq 'click' -and $deck -eq 'cu') { $p = New-Process 'POWERPNT'; $p.dialogs += [pscustomobject]@{ window = 5; title = 'x'; words = @('${DAMAGE}' -replace 'DECK', (Split-Path -Leaf $path)) }; Save-World }`,
    });
    expect(code).toBe(3);
    expect(out).toContain("one that has none of these decks");
    expect(out).toContain("PowerPoint doesn't offer to repair this deck");
  },
);

test.concurrent(
  "it is a fault when PowerPoint says nothing about the damaged deck",
  async () => {
    const { code, out } = await open({ world: { damage: [] } });
    expect(code).toBe(1);
    expect(out).toContain("PowerPoint showed neither the deck nor a dialog");
  },
);

test.concurrent(
  "it is a fault when PowerPoint shows the damaged deck",
  async () => {
    const { code, out } = await open({
      world: { damage: [] },
      on: "if ($event -eq 'click' -and $deck -eq 'cu') { $World.processes[0].decks += [pscustomobject]@{ path = $path } }",
    });
    expect(code).toBe(1);
    expect(out).toContain("wouldn't notice a damaged deck");
  },
);

test("the offer has to name this deck, and no folder", () => {
  const deck = String.raw`C:\Temp\damaged\cut-house-tiger.pptx`;
  const offer = (name: string) => [DAMAGE.replace("DECK", name)];
  expect(isAboutContent(offer("cut-house-tiger.pptx"), deck)).toBe(true);
  // The name goes over two lines.
  expect(isAboutContent(offer("cut-house- tiger.pptx"), deck)).toBe(true);
  expect(isAboutContent(offer("cut-horse-tiger.pptx"), deck)).toBe(false);
  expect(
    isAboutContent(
      [`Locked: C:\\a\\${DAMAGE.replace("DECK", "x\\cut-house-tiger.pptx")}`],
      deck,
    ),
  ).toBe(false);
  expect(isAboutContent(["This file is locked for editing."], deck)).toBe(
    false,
  );
});

test.concurrent(
  "a dialog over a good deck is a fault with its words, and the later decks aren't opened",
  async () => {
    const { code, out, log } = await open({
      only: ["24", "27"],
      on: "if ($event -eq 'dialogs' -and @($World.processes[0].dialogs).Count -eq 0) { $World.processes[0].dialogs += [pscustomobject]@{ window = 5; title = 'Microsoft PowerPoint'; words = @('Repair it?') } }",
    });
    expect(code).toBe(1);
    expect(out).toContain(
      'PowerPoint says, in "Microsoft PowerPoint": Repair it?',
    );
    expect(log).toEqual([`double-clicked ${nameOf("24")}`]);
    expect(out).toContain(
      "PowerPoint didn't open it, because the program stopped",
    );
    expect(out).toContain(
      "It wasn't opened, because the program stopped before",
    );
  },
);

test.concurrent(
  "a good deck that PowerPoint offers to repair is a fault with its words, and the later decks aren't opened",
  async () => {
    const { code, out, log } = await open({
      only: ["24", "27"],
      on: `if ($event -eq 'click' -and $deck -eq '24') { $World.skip = $true; $p = New-Process 'POWERPNT'; $p.messages += [pscustomobject]@{ window = 5; title = 'PowerPoint'; words = @('Shall I repair it?') }; Save-World }`,
    });
    expect(code).toBe(1);
    expect(out).toContain('PowerPoint says, in "PowerPoint": Shall I repair');
    expect(out).toContain(
      "PowerPoint didn't open it, because the program stopped",
    );
    expect(log).toEqual([`double-clicked ${nameOf("24")}`]);
  },
);

test.concurrent(
  "words that PowerPoint shows only while it opens a deck aren't a message",
  async () => {
    const { code, out } = await open({
      only: ["24"],
      on: `if ($event -eq 'click' -and $deck -eq '24') { $World.skip = $true; $p = New-Process 'POWERPNT'; $p.messages += [pscustomobject]@{ window = 5; title = 'PowerPoint'; words = @('Opening') }; $script:shown = $World.clock + 15000; $script:late = $path; Save-World }
if ($event -eq 'wait' -and $script:late -and $World.clock -ge $script:shown) { $World.processes[0].messages = @(); $World.processes[0].decks += [pscustomobject]@{ path = $script:late }; $script:late = $null; Save-World }`,
    });
    expect(code, out).toBe(0);
    expect(out).not.toContain("Opening");
  },
);

test.concurrent("a deck that doesn't come up is a fault", async () => {
  const { code, out } = await open({
    on: "if ($event -eq 'click' -and $deck -eq '24') { $World.skip = $true }",
  });
  expect(code).toBe(1);
  expect(out).toContain("PowerPoint showed neither the deck nor a dialog");
});

test.concurrent(
  "another number in PowerPoint or under Edit Data is a fault",
  async () => {
    const cell = await open({
      only: ["27"],
      shown: (text) =>
        text.replaceAll('"B2":"number:3.5"', '"B2":"number:3.25"'),
    });
    expect(cell.code).toBe(1);
    expect(cell.out).toContain(
      'the file has 3.5, and B2 under "Edit Data" has 3.25',
    );
    expect(cell.out).not.toContain("and PowerPoint has");
    const series = await open({
      only: ["27"],
      shown: (text) =>
        text.replaceAll('"values":["number:3.5"', '"values":["number:3.25"'),
    });
    expect(series.code).toBe(1);
    expect(series.out).toContain("the file has 3.5, and PowerPoint has 3.25");
  },
);

test.concurrent("another chart on a slide is a fault", async () => {
  const { code, out } = await open({
    only: ["27"],
    shown: (text) => text.replaceAll('"id":1,', '"id":99,'),
  });
  expect(code).toBe(1);
  expect(out).toContain(
    "PowerPoint shows other charts than the file has: the one with the ID 99 on slide 2",
  );
});

test.concurrent(
  "it is a fault when two programs show a deck with the same title",
  async () => {
    const { code, out } = await open({
      on: "if ($event -eq 'click' -and $deck -eq '24') { [void](New-Process 'POWERPNT'); $p = New-Process 'POWERPNT'; $p.decks += [pscustomobject]@{ path = (Join-Path ([IO.Path]::GetTempPath()) (Split-Path -Leaf $path)) }; Save-World }",
    });
    expect(code).toBe(1);
    expect(out).toContain(
      "2 programs show a window with the title of this deck",
    );
  },
);

test.concurrent(
  "a chart without series is asked again after 2 seconds, and the report says so",
  async () => {
    const { code, out } = await open({
      only: ["27"],
      world: { noSeries: true },
      on: "if ($event -eq 'wait') { $World.noSeries = $chart -ne 0 -or @(Get-Alive 'EXCEL').Count -eq 0 }",
    });
    expect(code, out).toBe(0);
    expect(out).toContain("was asked again after 2 seconds");
    const never = await open({ only: ["27"], world: { noSeries: true } });
    expect(never.code).toBe(1);
    expect(never.out).toContain("PowerPoint shows 0 series");
  },
);

test.concurrent.each(["Value2", "Worksheets", "Slides", "Presentations"])(
  "it is a fault when Office doesn't answer about %s",
  async (name) => {
    const { code, out } = await open({ only: ["27"], world: { fail: [name] } });
    expect(code).toBe(1);
    expect(out).toContain(`${name} failed`);
  },
);

test.concurrent("a deck that can't be written is a fault", async () => {
  const { code, out } = await open({ world: { readOnly: -1 } });
  expect(code).toBe(1);
  expect(out).toContain("It can't be written");
});

test.concurrent(
  "a PowerPoint that hangs stops the run, and the words of its dialog are in the report",
  async () => {
    const { code, out, log, processes } = await open({
      only: ["24", "27"],
      limit: 15,
      on: "if ($event -eq 'export' -and $deck -eq '24') { $World.processes[0].dialogs += [pscustomobject]@{ window = 5; title = 'x'; words = @('Wait for me') }; Save-World; Start-Sleep 600 }",
    });
    expect(code).toBe(1);
    expect(out).toContain(
      "PowerPoint gave no answer when it was asked a picture of slide 1",
    );
    expect(out).toContain("Wait for me");
    expect(out).toContain("Look for PowerPoint and Excel");
    expect(log).toEqual([`double-clicked ${nameOf("24")}`]);
    expect(processes.length).toBe(1);
  },
);

test.concurrent.each([
  [{ key: "k", name: "VBAWarnings", value: 1 }],
  [
    { key: "k", name: "" },
    { key: "k", name: "Path", value: "missing" },
  ],
  [
    { key: "k", name: "" },
    { key: "k", name: "Path", value: "TEMP" },
  ],
])("deck 18 isn't opened when its macros could run", async (...settings) => {
  const { code, out, log } = await open({
    only: ["18", "24"],
    world: { settings },
    // The folder of the decks is trusted in the last case.
    on: "foreach ($one in $World.settings) { if ($one.value -eq 'TEMP') { $one.value = [IO.Path]::GetTempPath() } }",
  });
  expect(code).toBe(3);
  expect(out).toContain("Not opened, because its macros could run");
  expect(log).toEqual(clicked("24"));
});

test.concurrent(
  "deck 18 isn't opened when its macros could run since the first deck",
  async () => {
    for (const on of [
      // Somebody allows macros while deck 01 is open.
      "if ($event -eq 'export' -and $deck -eq '01') { $World.settings = @([pscustomobject]@{ key = 'k'; name = 'VBAWarnings'; value = 1 }) }",
      // PowerPoint started while they were allowed.
      "if ($event -eq 'export' -and $deck -eq '01') { $World.settings = @() }",
    ]) {
      const { code, out, log } = await open({
        only: ["01", "18"],
        on,
        world: {
          settings: on.endsWith("@() }")
            ? [{ key: "k", name: "VBAWarnings", value: 1 }]
            : [],
        },
      });
      expect(code).toBe(3);
      expect(out).toContain("its macros could run: k has VBAWarnings 1");
      expect(log).toEqual(clicked("01"));
    }
  },
);

test.concurrent(
  "a path through a link leads to the folder that check.ts reads",
  async () => {
    const { code, out, log } = await open({
      place: (folder) => {
        fs.mkdirSync(path.join(folder, "../other/nested"), { recursive: true });
        fs.symlinkSync("../other/nested", path.join(folder, "link"));
        return `${folder}/link/..`;
      },
    });
    expect(code).toBe(1);
    expect(out).toContain("It isn't in the folder");
    expect(log).toEqual([]);
  },
);

test.concurrent(
  "an offer to repair the damaged deck of another run doesn't count",
  async () => {
    const setting = {
      world: {
        damage: [DAMAGE.replace("DECK", "cut-one-two-three-four.pptx")],
      },
    };
    const [{ code, out, files }, other] = await Promise.all([
      open(setting),
      open(setting),
    ]);
    // Each run has another name for it.
    const [name = ""] = [...files.keys()].filter((x) => x.includes("cut-"));
    expect(name).not.toBe("");
    expect(other.files.has(name)).toBe(false);
    expect(code).toBe(3);
    expect(out).toContain("PowerPoint doesn't offer to repair this deck");
  },
);

test.concurrent(
  "a PowerPoint that got the ID of an ended one doesn't count for it",
  async () => {
    const { code, out } = await open({
      on: "if ($event -eq 'click' -and $deck -eq 'cu') { $World.processes[0].start = 'later'; $World.processes[0].decks = @(); Save-World }",
    });
    expect(code).toBe(3);
    expect(out).toContain("one that has none of these decks");
  },
);

test.concurrent.each([
  ["PowerPoint", "exported", "24", 0],
  ["Excel", "activated", "27", 1],
] as const)(
  "a dialog of %s while a deck is read is a fault and ends the run",
  async (name, moment, number, process) => {
    const { code, out, log } = await open({
      only: [number, "30"],
      on: `if ($event -eq '${moment}' -and $deck -eq '${number}') { $World.processes[${String(process)}].dialogs = @([pscustomobject]@{ window = 5; title = 'x'; words = @('Cannot update links') }); Save-World }`,
    });
    expect(code).toBe(1);
    expect(out).toContain(`${name} says, in "x": Cannot update links`);
    expect(log).toEqual([`double-clicked ${nameOf(number)}`]);
  },
);

test.concurrent(
  "a dialog ends the run also when the deck couldn't be read",
  async () => {
    const { code, out, log } = await open({
      only: ["24", "27"],
      world: { fail: ["Slides"] },
      on: "if ($event -eq 'failed') { $World.processes[0].dialogs = @([pscustomobject]@{ window = 5; title = 'x'; words = @('Out of memory') }); Save-World }",
    });
    expect(code).toBe(1);
    expect(out).toContain("Out of memory");
    expect(log).toEqual([`double-clicked ${nameOf("24")}`]);
  },
);

test.concurrent(
  "an Excel that hangs stops the run, and the words of its dialog are in the report",
  async () => {
    const { code, out } = await open({
      only: ["27"],
      limit: 15,
      on: "if ($event -eq 'activated') { $World.processes[1].dialogs = @([pscustomobject]@{ window = 5; title = 'x'; words = @('Cannot update links') }); Save-World; Start-Sleep 600 }",
    });
    expect(code).toBe(1);
    expect(out).toContain(
      'While PowerPoint gave no answer, Excel said, in "x": Cannot update links',
    );
  },
);

test.concurrent(
  "a copy that somebody moves is a fault, and the report has the other decks and what is open",
  async () => {
    const { code, out } = await open({
      only: ["24", "27"],
      on: "if ($event -eq 'click' -and $deck -eq '24') { $script:first = $path }; if ($event -eq 'click' -and $deck -eq 'cu') { [IO.File]::Move($script:first, \"$($script:first).moved\") }",
    });
    expect(code).toBe(1);
    expect(out).toContain("Its copy or its pictures can't be read any more");
    expect(out).toContain(`## ${nameOf("27")}: good`);
    expect(out).toContain("This is open now: POWERPNT");
  },
);

test.concurrent(
  "somebody's file with the name of the report stays, and the report is still shown",
  async () => {
    const { code, out, files } = await open({
      on: "if ($event -eq 'click' -and $deck -eq 'cu') { [IO.File]::WriteAllText((Join-Path (Split-Path -Parent (Split-Path -Parent $path)) 'report.md'), 'mine') }",
    });
    expect(code).toBe(1);
    expect(files.get("report.md")?.toString()).toBe("mine");
    expect(out).toContain("This report couldn't be saved");
    expect(out).toContain(`## ${nameOf("24")}: good`);
    expect(out).toContain("This is open now: POWERPNT");
  },
);

test.concurrent(
  "the report is still shown when the answer of the script is gone",
  async () => {
    const { code, out } = await open({
      on: "if ($event -eq 'click' -and $deck -eq 'cu') { $script:gone = Join-Path (Split-Path -Parent (Split-Path -Parent $path)) 'open-answer.jsonl' }; if ($event -eq 'wait' -and $script:gone) { [IO.File]::Delete($script:gone); New-Item -ItemType Directory $script:gone | Out-Null; $script:gone = $null }",
    });
    expect(code).toBe(1);
    expect(out).toContain("The answer is gone");
    expect(out).toContain("Look for PowerPoint and Excel");
  },
);

test.concurrent("a missing deck is a fault", async () => {
  const { code, out } = await open({ only: ["24", "27"], decks: ["24"] });
  expect(code).toBe(1);
  expect(out).toContain("It isn't in the folder");
  expect(out).toContain(`## ${nameOf("24")}: good`);
});

test("a picture counts only when each of its lines can be read", () => {
  const good = Buffer.from(PICTURE, "base64");
  expect(isPicture(good)).toBe(true);
  const chunk = (kind: string, data: Buffer) => {
    const body = Buffer.concat([Buffer.from(kind), data]);
    const [size, sum] = [Buffer.alloc(4), Buffer.alloc(4)];
    size.writeUInt32BE(data.length);
    sum.writeUInt32BE(Number(Bun.hash.crc32(body)));
    return Buffer.concat([size, body, sum]);
  };
  const withPoints = (...points: ReadonlyArray<number>) =>
    Buffer.concat([
      good.subarray(0, 33),
      chunk("IDAT", deflateSync(Buffer.from(points))),
      chunk("IEND", Buffer.alloc(0)),
    ]);
  expect(isPicture(withPoints(4, 255))).toBe(true);
  expect(isPicture(withPoints(5, 255))).toBe(false);
  expect(isPicture(withPoints(0, 255, 0, 255))).toBe(false);
  expect(isPicture(good.subarray(0, -4))).toBe(false);
});

/**
 * The program that opens the release decks in PowerPoint. `tests/powerpoint/stand-in.ts` takes the place of Windows and Office here, so this
 * never starts any of them. Each test starts the program as somebody does, and looks at what it prints, its folder and how it ends.
 */
import { expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { crc32, deflateSync } from "node:zlib";
import { DECKS } from "./powerpoint/decks.ts";
import { madeDeck } from "./powerpoint/made.ts";
import type { Change } from "./powerpoint/made.ts";
import { PROGRAM } from "./powerpoint/open.ts";
import { pictureFault } from "./powerpoint/picture.ts";
import { STAND_IN } from "./powerpoint/stand-in.ts";
import type { Plan } from "./powerpoint/stand-in.ts";

interface Given {
  readonly numbers: ReadonlyArray<string>;
  readonly plan?: Plan;
  /** A change to a deck in the folder. */
  readonly change?: Readonly<Record<string, Change>>;
  /** Changes the folder with the decks first. */
  readonly before?: (folder: string) => void;
  /** Where the program finds the decks, from that folder. */
  readonly place?: string;
  readonly look?: (run: {
    /** The new folder, or nothing when the program made none. */
    readonly made: string;
    readonly files: ReadonlyArray<string>;
    /** The decks that somebody clicked on. */
    readonly clicks: ReadonlyArray<string>;
  }) => void;
}

async function open({ numbers, plan = {}, ...given }: Given) {
  const work = fs.mkdtempSync(path.join(tmpdir(), "office-blood-open-"));
  try {
    const at = (name: string) => path.join(work, name);
    fs.mkdirSync(at("decks"));
    fs.mkdirSync(at("temp"));
    fs.writeFileSync(at("plan.json"), JSON.stringify(plan));
    for (const number of numbers) {
      const { file, bytes } = madeDeck(number, given.change?.[number]);
      fs.writeFileSync(at(`decks/${file}`), bytes);
    }
    given.before?.(at("decks"));
    const child = Bun.spawn(
      [
        process.execPath,
        "--no-env-file",
        PROGRAM,
        `${at("decks")}${given.place ?? ""}`,
        ...numbers,
      ],
      {
        env: {
          ...process.env,
          POWERPOINT_STAND_IN: STAND_IN,
          POWERPOINT_STAND_IN_PLAN: work,
        },
        stdout: "pipe",
        stderr: "pipe",
      },
    );
    const [out, err, code] = await Promise.all([
      new Response(child.stdout).text(),
      new Response(child.stderr).text(),
      child.exited,
    ]);
    const folders = fs.readdirSync(at("temp"));
    expect(folders.length).toBeLessThan(2);
    const made = folders[0] === undefined ? "" : at(`temp/${folders[0]}`);
    given.look?.({
      made,
      files: made === "" ? [] : fs.readdirSync(made).toSorted(),
      clicks: fs.existsSync(at("clicks"))
        ? fs.readFileSync(at("clicks"), "utf8").trim().split("\n")
        : [],
    });
    return { code, out, err, whole: `${String(code)}\n${out}\n${err}` };
  } finally {
    fs.rmSync(work, { recursive: true });
  }
}
/** What the report says about a deck, or about the whole run. */
function about(out: string, name: string): string {
  const all = out.split(/^- \*\*/m).slice(1);
  const found = all.find((x) => x.startsWith(name));
  if (found === undefined) throw new Error(`${name} isn't in ${out}`);
  return found.split("\n\n")[0] ?? "";
}
const nameOf = (number: string) => madeDeck(number).file;
const DIALOG = {
  do: "window",
  program: "EXCEL",
  kind: "dialog",
  words: "Cannot update links",
} as const;

// ---- What it does when all is well

test("each deck is opened once and has its pictures, and the damaged one comes last", async () => {
  const { code, out, whole } = await open({
    numbers: ["06", "18", "24"],
    look({ made, files, clicks }) {
      expect(clicks.slice(0, 3)).toEqual(
        ["06", "18", "24"].map((x) => path.parse(nameOf(x)).name),
      );
      expect(clicks.length).toBe(4);
      expect(clicks[3]).toStartWith("Damaged ");
      expect(files).toEqual(
        [
          ...["06", "18", "24"].flatMap((x) => [
            nameOf(x),
            `${x}-slide-01.png`,
            `${x}-slide-02.png`,
          ]),
          `${String(clicks[3])}.pptx`,
          "report.md",
        ].toSorted(),
      );
      expect(
        fs
          .readFileSync(path.join(made, nameOf("06")))
          .equals(madeDeck("06").bytes),
      ).toBe(true);
    },
  });
  expect(code, whole).toBe(0);
  expect(about(out, nameOf("06"))).toContain("5 of 5 charts are the same");
  expect(about(out, nameOf("18"))).toContain("2 of 2 slides have a picture");
  expect(about(out, "Damaged")).toContain("PowerPoint noticed the damage");
  expect(out).toContain(`${path.parse(nameOf("24")).name} - PowerPoint`);
  expect(out).toContain("Excel (process 8)");
  expect(out).toContain("closed nothing and deleted nothing");
});

test("all 30 decks go in one run, and charts with a workbook outside are counted apart", async () => {
  const { code, out, whole } = await open({
    numbers: DECKS.map(({ file }) => file.slice(0, 2)),
  });
  expect(code, whole).toBe(0);
  expect(about(out, nameOf("15"))).toContain("4 of 4 charts are the same");
  expect(about(out, nameOf("15"))).toContain("2 more charts have their");
});

test("the report says to save changes first, and to close PowerPoint before Excel", async () => {
  const { out } = await open({ numbers: ["24"] });
  const steps = out.slice(out.indexOf("## What to do now"));
  const places = ["save that somewhere else first", "close only", "Delete"].map(
    (x) => steps.indexOf(x),
  );
  expect(places).not.toContain(-1);
  expect(places).toEqual(places.toSorted((a, b) => a - b));
  expect(steps).toContain("in PowerPoint before you touch Excel");
});

// ---- It can't start

for (const program of ["POWERPNT", "EXCEL"] as const)
  test(`it changes nothing when ${program} runs already`, async () => {
    const { code, err } = await open({
      numbers: ["24"],
      plan: { running: [program] },
      look: ({ made }) => {
        expect(made).toBe("");
      },
    });
    expect(code).toBe(2);
    expect(err).toContain("is running");
  });

test("it opens nothing when Windows doesn't say what runs", async () => {
  const { code, err } = await open({
    numbers: ["24"],
    plan: { mishaps: [{ at: "hello", do: "blind" }] },
    look: ({ made }) => {
      expect(made).toBe("");
    },
  });
  expect(code).toBe(2);
  expect(err).toContain("Access is denied");
});

test("an Excel that starts just before the first double-click keeps it from opening anything", async () => {
  const { code, whole } = await open({
    numbers: ["24"],
    plan: {
      mishaps: [
        { at: "click", before: true, ...DIALOG, kind: "bare", for: 99999 },
      ],
    },
    look: ({ clicks }) => {
      expect(clicks).toEqual([]);
    },
  });
  expect(code, whole).toBe(2);
});

// ---- The folder and the files

test("a path through a link leads to the folder that check.ts reads", async () => {
  const { code, out, whole } = await open({
    numbers: ["24", "27"],
    before(folder) {
      const other = path.join(folder, "other");
      fs.mkdirSync(path.join(other, "nested"), { recursive: true });
      fs.symlinkSync("other/nested", path.join(folder, "link"));
      fs.renameSync(
        path.join(folder, nameOf("24")),
        path.join(other, nameOf("24")),
      );
    },
    place: "/link/..",
  });
  // That is `other`, and only 24 is there.
  expect(code, whole).toBe(1);
  expect(about(out, nameOf("24"))).toContain("good");
  expect(about(out, nameOf("27"))).toContain("It isn't in the folder");
});

test("a deck that is missing or can't be read is a fault, and the others are opened", async () => {
  const { code, out, whole } = await open({
    numbers: ["23", "24", "25"],
    before(folder) {
      fs.rmSync(path.join(folder, nameOf("23")));
      fs.writeFileSync(path.join(folder, nameOf("25")), "nothing");
    },
  });
  expect(code, whole).toBe(1);
  expect(about(out, nameOf("23"))).toContain("It isn't in the folder");
  expect(about(out, nameOf("24"))).toContain("good");
  expect(about(out, nameOf("25"))).toContain("can't be read");
});

for (const [when, at] of [
  ["before it is opened", { at: "click", deck: "06" }],
  ["after it was opened", { at: "picture", deck: "24" }],
] as const)
  test(`a copy that somebody moves ${when} is a fault of that deck only`, async () => {
    const { code, out, whole } = await open({
      numbers: ["06", "24", "27"],
      plan: { mishaps: [{ ...at, nth: 1, do: "remove", file: nameOf("24") }] },
    });
    expect(code, whole).toBe(1);
    expect(about(out, nameOf("24"))).toContain(
      "Its copy isn't in the folder any more",
    );
    expect(about(out, nameOf("06"))).toContain("good");
    expect(about(out, nameOf("27"))).toContain("good");
    expect(out).toContain("## What is open\n\n- PowerPoint");
  });

test("a change that somebody saves into a copy stays, and the report says so", async () => {
  const { code, out } = await open({
    numbers: ["24", "27"],
    plan: {
      mishaps: [{ at: "state", deck: "27", do: "write", file: nameOf("24") }],
    },
    look({ made }) {
      expect(fs.readFileSync(path.join(made, nameOf("24")), "utf8")).toBe(
        "mine",
      );
    },
  });
  expect(code).toBe(1);
  expect(about(out, nameOf("24"))).toContain("Somebody changed its copy");
  expect(about(out, nameOf("27"))).toContain("good");
});

test("a copy that somebody changed before the double-click stays closed", async () => {
  const { code, out } = await open({
    numbers: ["06", "24", "27"],
    plan: {
      mishaps: [{ at: "state", deck: "06", do: "write", file: nameOf("24") }],
    },
    look: ({ clicks }) => {
      expect(clicks.length).toBe(3);
      expect(clicks.some((x) => x.startsWith("24"))).toBe(false);
    },
  });
  expect(code).toBe(1);
  expect(about(out, nameOf("24")).split("Somebody changed").length).toBe(2);
});

for (const [what, mishap, words] of [
  ["goes", "remove", "isn't in the folder any more"],
  ["is changed", "write", "Somebody changed 24-slide-01.png"],
] as const)
  test(`a picture that ${what} later doesn't count`, async () => {
    const { code, out } = await open({
      numbers: ["24"],
      plan: {
        mishaps: [
          { at: "click", deck: "Damaged", do: mishap, file: "24-slide-01.png" },
        ],
      },
    });
    expect(code).toBe(1);
    expect(about(out, nameOf("24"))).toContain(words);
    expect(about(out, nameOf("24"))).toContain("1 of 2 slides have a picture");
  });

test("a file with the name of a picture stays and is a fault", async () => {
  const { code, out, whole } = await open({
    numbers: ["24"],
    plan: {
      mishaps: [
        { at: "picture", before: true, do: "write", file: "24-slide-02.png" },
      ],
    },
    look({ made }) {
      expect(fs.readFileSync(path.join(made, "24-slide-02.png"), "utf8")).toBe(
        "mine",
      );
    },
  });
  expect(code, whole).toBe(1);
  expect(about(out, nameOf("24"))).toContain("24-slide-02.png: A file with");
});

test("a report.md of somebody else stays, and the results are still printed", async () => {
  const { code, out } = await open({
    numbers: ["24"],
    plan: { mishaps: [{ at: "state", do: "write", file: "report.md" }] },
    look({ made }) {
      expect(fs.readFileSync(path.join(made, "report.md"), "utf8")).toBe(
        "mine",
      );
    },
  });
  expect(code).toBe(1);
  expect(about(out, nameOf("24"))).toContain("good");
  expect(about(out, "The run")).toContain("The report isn't in the folder");
  expect(out).toContain("- PowerPoint (process 7): 24-");
});

// ---- Macros

test("deck 18 stays closed once its macros may run, and the others are opened", async () => {
  const { code, out, whole } = await open({
    numbers: ["06", "18", "24"],
    plan: { mishaps: [{ at: "picture", deck: "06", do: "macros" }] },
    look: ({ clicks }) => {
      expect(clicks.some((x) => x.startsWith("18"))).toBe(false);
    },
  });
  expect(code, whole).toBe(3);
  expect(about(out, nameOf("18"))).toContain("not checked");
  expect(about(out, nameOf("18"))).toContain("VBAWarnings 1");
  expect(about(out, nameOf("24"))).toContain("good");
});

// ---- Dialogs

for (const [what, mishap, number] of [
  ["a picture", { at: "picture", deck: "06", nth: 2, ...DIALOG }, "06"],
  [
    "the last answer before the click",
    { at: "series", nth: 5, ...DIALOG },
    "06",
  ],
  ["the click itself", { at: "click", deck: "24", ...DIALOG }, "24"],
  ["the last look", { at: "click", deck: "24", before: true, ...DIALOG }, "06"],
  ["a chart's data", { at: "cells", deck: "06", nth: 1, ...DIALOG }, "06"],
] as const)
  test(`a dialog at ${what} ends the run before the next click, and its words stand with the right deck`, async () => {
    const { code, out, whole } = await open({
      numbers: ["06", "24", "27"],
      plan: { mishaps: [mishap] },
      look: ({ clicks }) => {
        expect(clicks.length).toBe(number === "24" ? 2 : 1);
      },
    });
    expect(code, whole).toBe(1);
    expect(about(out, nameOf(number))).toContain("a fault");
    expect(about(out, nameOf(number))).toContain("Excel (process 8) shows");
    expect(about(out, nameOf(number))).toContain("Cannot update links");
    expect(out.split("Cannot update links").length).toBe(2);
    expect(about(out, nameOf("27"))).toContain("It wasn't opened");
  });

test("a dialog just before the damaged deck ends a run with one deck with 1", async () => {
  const { code, out } = await open({
    numbers: ["24"],
    plan: {
      mishaps: [{ at: "click", deck: "Damaged", before: true, ...DIALOG }],
    },
  });
  expect(code).toBe(1);
  expect(about(out, nameOf("24"))).toContain("Cannot update links");
});

for (const [what, before, number] of [
  ["before the double-click", true, "24"],
  ["after the double-click", undefined, "27"],
] as const)
  test(`a dialog ${what} stands with the right deck when Windows is slow`, async () => {
    const at = { at: "click", deck: "27" } as const;
    const { code, out, whole } = await open({
      numbers: ["24", "27"],
      plan: {
        mishaps: [
          { ...at, ...(before && { before }), ...DIALOG },
          { ...at, do: "late" },
        ],
      },
    });
    expect(code, whole).toBe(1);
    expect(about(out, nameOf(number))).toContain("Cannot update links");
    expect(out.split("Cannot update links").length).toBe(2);
    expect(about(out, nameOf("27")).includes("It wasn't opened")).toBe(
      before === true,
    );
  });

test("a dialog beside the offer is a fault of its own when Windows is slow", async () => {
  const at = { at: "click", deck: "Damaged" } as const;
  const { code, out } = await open({
    numbers: ["24"],
    plan: {
      mishaps: [
        { ...at, ...DIALOG },
        { ...at, do: "late" },
      ],
    },
  });
  expect(code).toBe(1);
  expect(about(out, "Damaged")).toContain("noticed the damage");
  expect(about(out, "The run")).toContain("Cannot update links");
});

for (const [what, mishaps] of [
  [
    "while a dialog is open",
    [
      { at: "cells", nth: 1, ...DIALOG },
      { at: "cells", nth: 1, do: "hang" },
    ],
  ],
  ["without a dialog", [{ at: "cells", nth: 1, do: "hang" }]],
] satisfies ReadonlyArray<readonly [string, Plan["mishaps"]]>)
  test(`"Edit Data" that hangs ${what} ends the run, and the report says so`, async () => {
    const { code, out, whole } = await open({
      numbers: ["06", "24"],
      plan: { mishaps },
    });
    expect(code, whole).toBe(1);
    expect(about(out, nameOf("06"))).toContain(
      mishaps.length > 1 ? "Cannot update links" : "no answer within",
    );
    expect(out).toContain("- Excel (process 8)");
  }, 60_000);

test("a hang after which Windows lists nothing any more is in the report too", async () => {
  const { code, out } = await open({
    numbers: ["06"],
    plan: {
      mishaps: [
        { at: "state", do: "blind" },
        { at: "state", do: "hang" },
      ],
    },
  });
  expect(code).toBe(1);
  expect(about(out, nameOf("06"))).toContain("Access is denied");
  expect(out).toContain(
    "Windows didn't say which programs and windows are open",
  );
}, 60_000);

test("a dialog that somebody closes while PowerPoint works is a fault all the same", async () => {
  const { code, out, whole } = await open({
    numbers: ["06"],
    plan: {
      mishaps: [
        { at: "cells", nth: 1, ...DIALOG, for: 1500 },
        { at: "cells", nth: 1, do: "hang" },
      ],
    },
  });
  expect(code, whole).toBe(1);
  expect(out).toContain("Cannot update links");
}, 60_000);

test("a dialog that goes away before PowerPoint answers ends the run too", async () => {
  const { code, out, whole } = await open({
    numbers: ["24", "27"],
    plan: {
      mishaps: [
        { at: "picture", nth: 1, ...DIALOG, for: 700 },
        { at: "picture", nth: 1, do: "slow", for: 1500 },
      ],
    },
    look: ({ clicks }) => {
      expect(clicks.length).toBe(1);
    },
  });
  expect(code, whole).toBe(1);
  expect(about(out, nameOf("24"))).toContain("Cannot update links");
});

test("PowerPoint is asked for nothing more while a dialog is open", async () => {
  await open({
    numbers: ["24"],
    plan: { mishaps: [{ at: "picture", nth: 1, ...DIALOG }] },
    look: ({ files }) => {
      expect(files).toContain("24-slide-01.png");
      expect(files).not.toContain("24-slide-02.png");
    },
  });
});

// ---- The offer to repair

const bare = (words: string) =>
  ({ do: "window", program: "POWERPNT", kind: "bare", words }) as const;

test("a deck that PowerPoint wants to repair is a fault, and ends the run", async () => {
  const { code, out } = await open({
    numbers: ["06", "24"],
    plan: {
      mishaps: [
        {
          at: "click",
          deck: "06",
          ...bare("PowerPoint can attempt to repair the presentation."),
        },
      ],
    },
  });
  expect(code).toBe(1);
  expect(about(out, nameOf("06"))).toContain("attempt to repair");
  expect(about(out, nameOf("24"))).toContain("It wasn't opened");
});

test("an offer that keeps PowerPoint from answering ends the run", async () => {
  const { code, out, whole } = await open({
    numbers: ["24"],
    plan: {
      mishaps: [
        { at: "state", ...bare("PowerPoint can attempt to repair NAME") },
        { at: "state", do: "hang" },
      ],
    },
  });
  expect(code, whole).toBe(1);
  expect(about(out, nameOf("24"))).toContain("attempt to repair 24-");
}, 60_000);

test("what PowerPoint shows while a deck opens is no fault", async () => {
  const { code, whole } = await open({
    numbers: ["06", "24"],
    plan: {
      mishaps: [
        { at: "click", deck: "06", ...bare("Opening 06-charts"), for: 400 },
      ],
    },
  });
  expect(code, whole).toBe(0);
});

for (const [what, plan, words] of [
  ["it opens the damaged deck", { offer: null }, "opened it without a word"],
  [
    "the offer is for the damaged deck of another run",
    {
      offer:
        "PowerPoint can attempt to repair Damaged walnut winter wizard.pptx",
    },
    "didn't offer to repair it",
  ],
  [
    "another PowerPoint makes an offer",
    {
      offer: "Opening NAME",
      mishaps: [
        {
          at: "click",
          deck: "Damaged",
          ...bare("PowerPoint can attempt to repair NAME"),
          elsewhere: true,
        },
      ],
    },
    "didn't offer to repair it",
  ],
  [
    "it only says that it opens the file",
    { offer: "Opening NAME" },
    "didn't offer to repair it",
  ],
  [
    "it is only preparing",
    { offer: "Preparing NAME.pptx for opening." },
    "didn't offer to repair it",
  ],
  [
    "it can't repair the file",
    { offer: "PowerPoint cannot repair NAME.pptx." },
    "didn't offer to repair it",
  ],
  [
    "it can't even try to",
    { offer: "PowerPoint cannot attempt to repair NAME.pptx." },
    "didn't offer to repair it",
  ],
  [
    "another PowerPoint gets its number while the words are read",
    { mishaps: [{ at: "words", before: true, do: "replace" }] },
    "has ended",
  ],
] satisfies ReadonlyArray<readonly [string, Plan, string]>)
  test(`the damage doesn't count as noticed when ${what}`, async () => {
    const { code, out, whole } = await open({ numbers: ["24"], plan });
    expect(code, whole).toBe(1);
    expect(about(out, "Damaged")).toContain("a fault");
    expect(about(out, "Damaged")).toContain(words);
  }, 60_000);

test("a dialog of Excel beside the offer is a fault of its own", async () => {
  const { code, out } = await open({
    numbers: ["24"],
    plan: { mishaps: [{ at: "click", deck: "Damaged", ...DIALOG }] },
  });
  expect(code).toBe(1);
  expect(about(out, "Damaged")).toContain("noticed the damage");
  expect(about(out, "The run")).toContain("Cannot update links");
});

for (const [what, mishaps, name] of [
  [
    "while the words of the offer are read",
    [{ at: "words", nth: 1, ...DIALOG, looks: 1 }],
    "The run",
  ],
  [
    "right after the offer",
    [{ at: "click", deck: "Damaged", ...DIALOG, looks: 1 }],
    "The run",
  ],
  [
    "while the start of PowerPoint is asked again",
    [
      { at: "picture", nth: 1, do: "hide" },
      { at: "picture", nth: 1, ...DIALOG, looks: 1 },
    ],
    nameOf("24"),
  ],
  [
    "only in the list that comes with the deck",
    [
      {
        at: "state",
        nth: 1,
        do: "change",
        from: '"windows":[',
        to: '"windows":[{"handle":"5","process":8,"kind":"dialog","title":"Excel","class":"NUIDialog"},',
      },
    ],
    nameOf("24"),
  ],
] satisfies ReadonlyArray<readonly [string, Plan["mishaps"], string]>)
  test(`a dialog that is seen ${what} and goes away is a fault`, async () => {
    const { code, out, whole } = await open({
      numbers: ["24"],
      plan: { mishaps },
    });
    expect(code, whole).toBe(1);
    expect(about(out, name)).toContain("(process 8) shows a window");
  });

test("an offer to repair a deck that goes away before the next double-click is a fault", async () => {
  const { code, out, whole } = await open({
    numbers: ["24"],
    plan: {
      mishaps: [
        {
          at: "click",
          deck: "Damaged",
          nth: 1,
          before: true,
          ...bare("PowerPoint can attempt to repair 24-deck-from-nothing.pptx"),
          onlyInAnswer: true,
        },
      ],
    },
  });
  expect(code, whole).toBe(1);
  expect(about(out, nameOf("24"))).toContain("attempt to repair");
});

test("two dialogs around a double-click that answers late are both kept", async () => {
  const at = { at: "click", deck: "27", nth: 1 } as const;
  const { code, out, whole } = await open({
    numbers: ["24", "27"],
    plan: {
      mishaps: [
        { ...at, before: true, ...DIALOG, onlyInAnswer: true },
        { ...at, ...DIALOG, program: "POWERPNT", words: "Second dialog" },
        { ...at, do: "late" },
      ],
    },
  });
  expect(code, whole).toBe(1);
  expect(about(out, nameOf("24"))).toContain("Cannot update links");
  expect(about(out, nameOf("24"))).toContain("Second dialog");
});

// ---- Which PowerPoint it is

test("another PowerPoint with the same number isn't the same one", async () => {
  const { code, out } = await open({
    numbers: ["24", "27"],
    plan: { mishaps: [{ at: "picture", deck: "24", nth: 2, do: "replace" }] },
  });
  expect(code).toBe(1);
  expect(about(out, nameOf("24"))).toContain("has ended");
  expect(about(out, nameOf("27"))).toContain("It wasn't opened");
});

test("a start that Windows hides leaves the deck and the damage not checked", async () => {
  const { code, out, whole } = await open({
    numbers: ["24"],
    plan: { mishaps: [{ at: "click", do: "hide" }] },
  });
  expect(code, whole).toBe(3);
  expect(about(out, nameOf("24"))).toContain("Not checked");
  expect(about(out, "Damaged")).toContain("Not checked");
});

test("a start that Windows hides only at the damaged deck leaves it not checked", async () => {
  const { code, out, whole } = await open({
    numbers: ["24"],
    plan: { mishaps: [{ at: "click", deck: "Damaged", do: "hide" }] },
  });
  expect(code, whole).toBe(3);
  expect(about(out, nameOf("24"))).toContain("good");
  expect(about(out, "Damaged")).toContain("Not checked: Windows hides");
  expect(about(out, "Damaged")).toContain("noticed the damage");
});

test("a window that gets its title later is asked for again", async () => {
  const { code, whole } = await open({
    numbers: ["24"],
    plan: {
      mishaps: [
        {
          at: "state",
          nth: 1,
          do: "change",
          from: '"process":{"name":"POWERPNT","id":7,"start":"start of 7"}',
          to: '"process":null',
        },
      ],
    },
  });
  expect(code, whole).toBe(0);
});

test("a deck that PowerPoint opens read-only is a fault", async () => {
  const { code, out } = await open({
    numbers: ["24"],
    plan: {
      mishaps: [
        {
          at: "state",
          deck: "24",
          do: "change",
          from: '"readonly":false',
          to: '"readonly":true',
        },
      ],
    },
  });
  expect(code).toBe(1);
  expect(about(out, nameOf("24"))).toContain("read-only");
});

test("the other decks are opened when Windows hides that start in between", async () => {
  const { code, out, whole } = await open({
    numbers: ["24", "27"],
    plan: { mishaps: [{ at: "picture", deck: "24", nth: 1, do: "hide" }] },
  });
  expect(code, whole).toBe(3);
  expect(about(out, nameOf("27"))).toContain("2 of 2 slides have a picture");
  expect(about(out, nameOf("27"))).toContain("Not checked: Windows hides");
});

// ---- Charts

const number = (to: string) => ({
  do: "change" as const,
  from: '["number","3.5"]',
  to,
});
for (const [what, mishap, words] of [
  [
    "PowerPoint shows another number",
    { at: "series", nth: 2, ...number('["number","3.6"]') },
    'the file has 3.5, PowerPoint has 3.6, and "Edit Data" has 3.5',
  ],
  [
    "a cell has another number",
    { at: "cells", nth: 2, ...number('["number","3.6"]') },
    'the file has 3.5, PowerPoint has 3.5, and "Edit Data" has 3.6',
  ],
  [
    "a cell has the number as a text",
    { at: "cells", nth: 2, ...number('["text","3.5"]') },
    '"Edit Data" has "3.5"',
  ],
  [
    "a cell has an error",
    { at: "cells", nth: 2, ...number('["error","-2146826246"]') },
    '"Edit Data" has the error',
  ],
  [
    "an empty cell became 0",
    {
      at: "series",
      nth: 2,
      do: "change",
      from: '["none",""]',
      to: '["number","0"]',
    },
    "the file has nothing, PowerPoint has 0",
  ],
  [
    "PowerPoint has a point more",
    { at: "series", nth: 2, ...number('["number","3.5"],["number","3.5"]') },
    "no such point",
  ],
  [
    "a category has another name",
    { at: "series", nth: 2, do: "change", from: "Feb", to: "Apr" },
    'PowerPoint has "Apr"',
  ],
  [
    "a series has another name",
    { at: "cells", nth: 2, do: "change", from: "North", to: "West" },
    '"Edit Data" has "West"',
  ],
  [
    '"Edit Data" fails',
    { at: "cells", nth: 2, do: "fail", said: "No", code: "0xB0D7019E" },
    "failed with 0xB0D7019E",
  ],
  [
    "the series can't be read",
    { at: "series", nth: 2, do: "fail", said: "No", code: "0x80004005" },
    "didn't give its series",
  ],
] satisfies ReadonlyArray<
  readonly [string, NonNullable<Plan["mishaps"]>[number], string]
>)
  test(`it is a fault of the second chart when ${what}`, async () => {
    const { code, out, whole } = await open({
      numbers: ["27"],
      plan: { mishaps: [mishap] },
    });
    expect(code, whole).toBe(1);
    expect(about(out, nameOf("27"))).toContain('"Chart 2" on slide 2');
    expect(about(out, nameOf("27"))).not.toContain('"Chart 1"');
    expect(about(out, nameOf("27"))).toContain(words);
    expect(about(out, nameOf("27"))).toContain("1 of 2 charts are the same");
  });

test("a chart without series is asked again, and the report says so", async () => {
  const none = { at: "series", do: "answer", value: { series: [] } } as const;
  const once = await open({
    numbers: ["27"],
    plan: { mishaps: [{ ...none, nth: 1 }] },
  });
  expect(once.code, once.whole).toBe(0);
  expect(about(once.out, nameOf("27"))).toContain(
    '"Chart 1" on slide 2 came back without any series, and was asked again',
  );
  const always = await open({ numbers: ["27"], plan: { mishaps: [none] } });
  expect(always.code).toBe(1);
  expect(about(always.out, nameOf("27"))).toContain("0 series in PowerPoint");
});

test("each chart of deck 01 that can't be compared is named, and the run ends with 3", async () => {
  const { code, out, whole } = await open({
    numbers: ["01", "24"],
    plan: {
      mishaps: [
        {
          at: "cells",
          deck: "01",
          do: "fail",
          said: "No",
          code: "0xB0D7019E",
        },
      ],
    },
  });
  expect(code, whole).toBe(3);
  for (const n of ["1", "2", "3"])
    expect(about(out, nameOf("01"))).toContain(
      `Not checked: "Chart ${n}" on slide 2 wasn't compared`,
    );
  expect(about(out, nameOf("24"))).toContain("good");
});

test("another count of slides or charts is a fault", async () => {
  const change = (from: string, to: string) => ({
    plan: {
      mishaps: [{ at: "state" as const, do: "change" as const, from, to }],
    },
    numbers: ["27"],
  });
  const slides = await open(change('"slides":2', '"slides":1'));
  expect(about(slides.out, nameOf("27"))).toContain("shows 1 slides");
  const charts = await open(change("[2,1],", ""));
  expect(about(charts.out, nameOf("27"))).toContain("other charts");
  expect([slides.code, charts.code]).toEqual([1, 1]);
});

// ---- Pictures

function pngOf(colour: number, points: Buffer, colours?: Buffer) {
  const chunk = (kind: string, data: Buffer) => {
    const body = Buffer.concat([Buffer.from(kind, "latin1"), data]);
    const [size, sum] = [Buffer.alloc(4), Buffer.alloc(4)];
    size.writeUInt32BE(data.length);
    sum.writeUInt32BE(crc32(body));
    return Buffer.concat([size, body, sum]);
  };
  const head = Buffer.from([0, 0, 0, 4, 0, 0, 0, 4, 8, colour, 0, 0, 0]);
  return Buffer.concat([
    Buffer.from("\x89PNG\r\n\x1a\n", "latin1"),
    chunk("IHDR", head),
    ...(colours === undefined ? [] : [chunk("PLTE", colours)]),
    chunk("IDAT", deflateSync(points)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}
function png(line: number, change?: (file: Buffer) => Buffer) {
  const points = Buffer.alloc(4 * 13);
  points[13] = line;
  const file = pngOf(2, points);
  return change?.(file) ?? file;
}
test("only a whole picture counts", async () => {
  expect(await pictureFault(png(4), 4, 4)).toBeUndefined();
  expect(await pictureFault(png(5), 4, 4)).toContain("nobody can read");
  expect(await pictureFault(png(0), 4, 5)).toContain("4 by 4");
  expect(await pictureFault(Buffer.alloc(0), 4, 4)).toContain("isn't a PNG");
  const cut = png(0, (x) => x.subarray(0, x.length - 5));
  expect(await pictureFault(cut, 4, 4)).toContain("too early");
  const wrong = png(0, (x) => {
    x[45] = (x[45] ?? 0) ^ 1;
    return x;
  });
  expect(await pictureFault(wrong, 4, 4)).toContain("checksum");
  const colours = (count: number) =>
    pngOf(3, Buffer.alloc(4 * 5), Buffer.alloc(count * 3, 9));
  expect(await pictureFault(colours(1), 4, 4)).toBeUndefined();
  expect(await pictureFault(colours(0), 4, 4)).toContain("can't be shown");
});

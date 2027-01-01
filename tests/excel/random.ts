/**
 * Asks real Excel about random number formats, names of sheets and texts that the package takes:
 * `bun tests/excel/random.ts FOLDER [SEED [KIND]...]`. `typed.ts` asks about formulas. Excel repairs a file with a bad one and leaves
 * that one out, so one file answers for hundreds. Every line that starts with `BAD` is something that the package has to refuse
 * or to write another way.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";
import { ask } from "../checks.ts";
import { dice } from "../dice.ts";
import { excel } from "./excel.ts";
import { SHEETS, writeWorkbook } from "./workbook.ts";

const [folder, seed = "1", ...chosen] = process.argv.slice(2);
if (folder === undefined) throw new Error("Name a folder for the files.");
fs.mkdirSync(folder, { recursive: true });

const roll = dice(Number(seed));
const pick = (words: ReadonlyArray<string>) => words[roll(words.length)] ?? "";
const jumble = (words: ReadonlyArray<string>, most: number) =>
  Array.from({ length: 1 + roll(most) }, () => pick(words)).join("");

const base = path.join(folder, "base.xlsx");
writeWorkbook(base, false);

// ---- What is asked

const FORMAT =
  '0¦0¦#¦?¦.¦,¦%¦"¦\\¦_¦*¦@¦/¦E+¦E-¦[¦]¦[h]¦[Red]¦[Color5]¦[<1]¦[>=2]¦[$€-409]¦[$-409]¦[$¦[=¦y¦yyyy¦m¦mm¦d¦h¦s¦ss.00¦General¦AM/PM¦A/P¦;¦ ¦a¦é¦-¦(¦)¦b¦e¦g¦n¦N¦[ss]¦[DBNum1]¦x¦$¦!'.split(
    "¦",
  );
const SHEET =
  "A¦1¦XFD1¦R1C1¦RC¦ ¦'¦!¦-¦.¦_¦é¦😀¦TRUE¦History¦$¦(¦#¦&¦<¦\"¦=¦;¦,¦+¦%¦@¦{¦~¦|¦\u00a0¦0¦x¦\t¦\n¦\u0001¦\ufffe¦_x0041_".split(
    "¦",
  );
const TEXT =
  "_x0041_¦_x005F_¦_x¦0041_¦ ¦\n¦\t¦\r¦é¦😀¦&¦<¦>¦]]>¦\u0001¦\u001f¦\u007f¦\ufffe¦'¦=¦1¦\"¦a¦_¦x000D_¦\u200b¦\u2028".split(
    "¦",
  );

interface Kind {
  readonly count: number;
  readonly make: () => string;
  /** How many go into one workbook. Excel has room for 206 number formats, and shows many sheets slowly. */
  readonly together: number;
  readonly steps: (
    text: string,
    place: string,
  ) => ReadonlyArray<{
    kind: string;
    sheet: string;
    place: string;
    text: string;
  }>;
  /** PowerShell for what Excel shows of the one in row `$r`, which is the `$i`th. */
  readonly look: string;
  readonly isLost: (text: string, shown: string) => boolean;
}
const step = (kind: string) => (text: string, place: string) => [
  { kind, sheet: "Calc", place, text },
];
const KINDS: Readonly<Record<string, Kind>> = {
  formats: {
    count: 5000,
    make: () => jumble(FORMAT, 6),
    together: 190,
    steps: step("format"),
    look: "[string]$c.NumberFormat",
    isLost: (text, shown) =>
      shown === "General" && text.toLowerCase() !== "general",
  },
  names: {
    count: 2500,
    make: () => jumble(SHEET, 5),
    together: 200,
    steps: (text, place) => [
      { kind: "sheet", sheet: text, place: "", text: "" },
      {
        kind: "formula",
        sheet: "Calc",
        place,
        text: `'${text.replaceAll("'", "''")}'!A1+1`,
      },
    ],
    look: `if ($c.HasFormula) { [string]$wb.Worksheets.Item($i + ${String(SHEETS.length)}).Name } else { '' }`,
    isLost: (text, shown) => text !== shown,
  },
  texts: {
    count: 2500,
    make: () => jumble(TEXT, 6),
    together: 1000,
    steps: step("text"),
    look: "[string]$c.Value2",
    isLost: (text, shown) => text !== shown,
  },
};

const FIRST = 10;
const job = (steps: ReturnType<Kind["steps"]>) => ({
  file: base,
  leave: false,
  protected: false,
  steps,
});
const Shown = Schema.decodeUnknownSync(
  Schema.fromJsonString(Schema.Array(Schema.String)),
  { onExcessProperty: "error" },
);
for (const [name, kind] of Object.entries(KINDS)) {
  if (chosen.length > 0 && !chosen.includes(name)) continue;
  const made = [...new Set(Array.from({ length: kind.count }, kind.make))];
  const taken: Array<string> = [];
  const seen = new Set<string>();
  for (let i = 0; i < made.length; i += 500) {
    const some = made.slice(i, i + 500);
    const answers = await ask.edit(
      folder,
      some.map((text) => job(kind.steps(text, `Z${String(FIRST)}`))),
    );
    for (const [k, text] of some.entries()) {
      if (answers[k]?.refused !== "") continue;
      // Two sheets can't have one name in large and small letters.
      const key = name === "names" ? text.toLowerCase() : text;
      if (!seen.has(key)) taken.push(text);
      seen.add(key);
    }
  }
  const files: Array<{ readonly file: string; readonly texts: Array<string> }> =
    [];
  for (let i = 0; i < taken.length; i += kind.together) {
    const texts = taken.slice(i, i + kind.together);
    const [answer] = await ask.edit(folder, [
      job(
        texts.flatMap((text, k) => kind.steps(text, `Z${String(FIRST + k)}`)),
      ),
    ]);
    if (answer?.refused !== "")
      console.log(`BAD ${name} together: ${String(answer?.refused)}`);
    const file = path.join(folder, `${name}-${String(files.length)}.xlsx`);
    fs.renameSync(path.join(folder, "0"), file);
    files.push({ file, texts });
  }
  const looked = await excel(
    files.map(({ file, texts }) => ({
      open: file,
      do: `$ws = $wb.Worksheets.Item('Calc'); $all = @(); for ($i = 1; $i -le ${String(texts.length)}; $i++) { $c = $ws.Cells.Item($i + ${String(FIRST - 1)}, 26); $all += $(${kind.look}) }; ConvertTo-Json -Compress -InputObject $all`,
    })),
    { limit: 900 },
  );
  let bad = 0;
  for (const [k, { file, texts }] of files.entries()) {
    const answer = looked[k];
    if (answer?.did === undefined) {
      console.log(
        `BAD ${name}: ${path.basename(file)}: ${String(answer?.load)} ${String(answer?.why)}`,
      );
      bad++;
      continue;
    }
    const shown = Shown(answer.did[0]);
    for (const [i, text] of texts.entries()) {
      const one = shown[i] ?? "";
      if (kind.isLost(text, one)) {
        bad++;
        console.log(
          `BAD ${name}: ${JSON.stringify(text)} became ${JSON.stringify(one)}`,
        );
      }
    }
  }
  console.log(
    `${name}: ${String(made.length)} made, ${String(taken.length)} taken, ${String(files.length)} files, ${String(bad)} bad`,
  );
}

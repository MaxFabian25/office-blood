/**
 * Asks Excel and the package about the same formulas, both ways: `bun tests/excel/typed.ts FOLDER [WHAT]...`. `list` stands for
 * the list in `formulas.ts`, `crowded` for the same list in a workbook with more tables and names, a number for random formulas,
 * `misplaced` for hundreds of thousands of references in which something stands where another part belongs, `arguments` for each
 * function with something calculated in one argument at a time, `places` for each function in every
 * place of `places.ts`, `names` for pairs of names that two sheets may or may not have together,
 * and `=A1¦=B1` for these formulas. Without any of them, it asks all but the random ones.
 *
 * Excel gets every formula typed. The package puts each one that it takes into a file, and Excel opens that. A line with
 * `BAD` is a formula that Excel takes and the package refuses without a reason in `KEPT`, that Excel throws out of the
 * package's file, or that means something else or gives another value there. `SHOW=1` lists the others where the two don't agree.
 */
import * as fs from "node:fs";
import * as path from "node:path";
import { Schema } from "effect";
import { ask } from "../checks.ts";
import type { Job } from "../checks.ts";
import { dice } from "../dice.ts";
import { readZip } from "../zip.ts";
import { asked, functions } from "./arguments.ts";
import { excel } from "./excel.ts";
import { LIST, MISPLACED, SPELLED, randomFormulas } from "./formulas.ts";
import type { Formula } from "./formulas.ts";
import { placed } from "./places.ts";
import { WIDE_NAMES, partOf, writeWorkbook } from "./workbook.ts";

const [folder, ...chosen] = process.argv.slice(2);
if (folder === undefined) throw new Error("Name a folder for the files.");
fs.mkdirSync(folder, { recursive: true });

/** What the package refuses although Excel takes it: the formula, the words of the refusal, and why it stays so. */
const KEPT: ReadonlyArray<
  readonly [formula: RegExp, refusal: RegExp, reason: string]
> = [
  [
    /!/,
    /names the (sheet|table) ".*", which this workbook doesn't have/,
    "the sheet doesn't exist, and Excel looks for a workbook to link to",
  ],
  [
    /\d\.:\d+!/,
    /no sheet stands before "!"/,
    "there is no sheet 1., and Excel looks for a workbook to link to",
  ],
  [
    /:[^!]*!#REF!/,
    /"#REF!" can't stand after "!" there/,
    "it's an error in every cell, and Excel looks for a workbook to link to when it stands in quotes",
  ],
  [
    /./,
    /because a bracket isn't closed/,
    "Excel closes the last bracket, but the end of the formula can be missing too",
  ],
  [
    /_xl/i,
    /is how a file writes a sign/,
    "it's how a file writes a sign, and Excel shows the sign",
  ],
  [
    /!r?c?:|!.*[:.](r|c|rc)\b|\b(r\d*c?\d*|c\d*)\s*:/i,
    /reads like a row or a column in another way/,
    "no name can be called so, so it can only be a mistake",
  ],
  [
    /\b(r|c|rc)\.\[/i,
    /reads like a row or a column in another way/,
    "Excel loses the formula when it opens its own file again",
  ],
  [
    /\d\.?:\.?\$?\d+\.[A-Z[]|[A-Z]\.?:\.?(\$[A-Z]+\.[A-Z[]|[A-Z]+\.\[)/i,
    /./,
    "a field of whole rows or columns is an error in every cell",
  ],
  [
    /\d:\$?\d+:\d+[A-Z]\w*(:\w+)?!/i,
    /nothing that has cells stands after ":"/,
    "a sheet whose name starts with a digit needs quotes behind rows",
  ],
  [
    /\S\s+\.\d/,
    /no sign stands before "\./,
    "Excel takes the number for the name of a field, and most often a sign is missing",
  ],
  [
    /[\d.]E[-+]?\d+\.\p{L}|\d\.\[/iu,
    /no sign stands before "\.|is no number/,
    "a field of a number is an error in every cell",
  ],
  [
    /\.(\[|[\p{L}\p{N}_])[^()]*\(/u,
    /no sign stands before "\("|no bracket can follow it/,
    "a field that is called is an error in every cell",
  ],
  [
    /\d\.\./,
    /is no number/,
    "a number with two points is a mistake, and Excel takes the end for a field",
  ],
  [
    /\][\p{L}_\\]/iu,
    /no sign stands before/,
    "a workbook in brackets needs a sheet or a !",
  ],
  [
    /\b(N|DAY)\s*\(/i,
    /nothing that has cells stands after|one of Excel's own|no sign stands before "(\(|N"|DAY")/i,
    "a table has the name of the function, and Excel calls the table, which gives an error",
  ],
  [
    /:\s*Q1\.Sales/i,
    /reads like a field of an area/,
    "Excel takes the field Sales, though a name is called Q1.Sales",
  ],
  [
    /:/,
    /is a sheet and also a table or a name/,
    "Excel takes the table or the name, and a file has the sheets",
  ],
  [
    /\b(LET|LAMBDA)\s+\(/i,
    /a space stands between/,
    "Excel makes a name of LET or LAMBDA there, which nobody can have",
  ],
  [
    /:/,
    /reads like whole columns, and nothing in square brackets can follow those/,
    "Excel loses the formula when it opens its own file again",
  ],
  [
    /[\w.]:[^!]*!/,
    /sheets from one to another/,
    "Excel takes the first sheet for a name, and the formula gives an error",
  ],
  [
    /\([^]*:[^]*!/,
    /stands in brackets that belong to no function/,
    "Excel loses it from the file, and reads it without the brackets",
  ],
  [
    /[×÷]\s*$/,
    /something is missing at its end/,
    "nothing stands behind the sign, and Excel makes a name of it that nobody has",
  ],
  [
    /\b(R|C|RC)\d*[×÷]/i,
    /starts like a cell, a row or a column/,
    "Excel makes one name of it with the sign, which nobody has",
  ],
  [
    /\.\.\./,
    /has two points where one area can't go on/,
    "Excel makes a name of it that nobody has",
  ],
];

/** Excel would look for another workbook, ask the web or start a program. */
const OUTSIDE = /\.xl|\][^[\],;()+*/=<>&^ ]*!|DDE|CALL\(|PY\(/i;

let bad = 0;
const complain = (text: string) => {
  bad++;
  console.log(`BAD ${text}`);
};
const show = (text: string) => {
  if (process.env["SHOW"] !== undefined) console.log(`    ${text}`);
};

/** How Excel shows the formula of each cell, or nothing when it didn't take it, and what it gives. */
const Answers = Schema.decodeUnknownSync(
  Schema.fromJsonString(
    Schema.Array(Schema.Tuple([Schema.String, Schema.String])),
  ),
  { onExcessProperty: "error" },
);
const Shown = Schema.decodeUnknownSync(
  Schema.fromJsonString(Schema.Array(Schema.String)),
  { onExcessProperty: "error" },
);
/** What isn't the same twice. */
const CHANGES = /RAND|NOW\(|TODAY/i;
/** PowerShell that says how each cell of `$all` shows its formula, and what it gives if somebody asks for that. */
const look = (
  withResults: boolean,
) => `$out = foreach ($x in $all) { $c = $wb.Worksheets.Item($x[0]).Range($x[1]); $v = ''
  ${withResults ? "[void]$c.Calculate(); $v = $c.Value2; if ($v -is [double]) { $v = $v.ToString('G12', [Globalization.CultureInfo]::InvariantCulture) }" : ""}
  , @($(if ($c.HasFormula) { [string]$c.Formula2 } else { '' }), [string]$v) }
$xl.CalculateBeforeSave = $false
ConvertTo-Json -Compress -InputObject @($out)`;
/** PowerShell that has `value` in `$name`. No quote or line break can end it. */
const given = (name: string, value: unknown) =>
  `$${name} = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('${Buffer.from(JSON.stringify(value)).toString("base64")}')) | ConvertFrom-Json;`;

const unescaped = (xml: string) =>
  xml
    .replace(/&#(x?)([0-9a-f]+);/gi, (_, x: string, digits: string) =>
      String.fromCodePoint(Number.parseInt(digits, x === "" ? 10 : 16)),
    )
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&amp;", "&");
const numberOf = (column: string) =>
  column
    .replace("$", "")
    .toUpperCase()
    .split("")
    .reduce((n, letter) => 26 * n + letter.charCodeAt(0) - 64, 0);
/** Where each `@` of a stored formula starts, and where the value ends that it takes. */
function singles(stored: string) {
  const start = "_xlfn.SINGLE(";
  const found: Array<readonly [from: number, to: number]> = [];
  for (let from = stored.indexOf(start); from >= 0;) {
    let [at, depth, isText] = [from + start.length, 1, false];
    for (; at < stored.length && depth > 0; at++) {
      if (stored[at] === '"') isText = !isText;
      if (!isText)
        depth += Number(stored[at] === "(") - Number(stored[at] === ")");
    }
    found.push([from, at]);
    from = stored.indexOf(start, from + 1);
  }
  return found;
}
/** How often an `@` ends before a sign that Excel has it take in, as in `_xlfn.SINGLE(A1) : B2`. */
const cutShort = (stored: string) =>
  singles(stored).filter(([, to]) => /^\s*[:#]/.test(stored.slice(to))).length;
/** A stored formula without any `@`, because Excel leaves out those that mean nothing. */
function withoutAt(stored: string) {
  const [first] = singles(stored);
  if (first === undefined) return stored;
  const [from, to] = first;
  const inside = stored.slice(from + "_xlfn.SINGLE(".length, to - 1);
  return withoutAt(stored.slice(0, from) + inside + stored.slice(to));
}
/** `Data!TaxRate` is `[0]!TaxRate` for a name of the whole workbook. */
const OWN_NAME = new RegExp(
  `(?:'(?:[^']|'')+'|[\\p{L}\\p{N}_.]+)!(?=(?:${WIDE_NAMES.map((name) => name.replace(/[\\?.]/g, "\\$&")).join("|")})(?![\\p{L}\\p{N}_.!([]))`,
  "giu",
);
/** What the package writes in other words than Excel, though both show the same, and why it does. */
const OTHERWISE: ReadonlyArray<readonly [formula: RegExp, reason: string]> = [
  [
    /\b(N|DAY|Orders)\s*\(/i,
    "a table has the name of a function: the package calls the function, and Excel gives an error",
  ],
  [
    /\bQ1\.Sales\./i,
    "behind a name such as Q1.Sales, Excel makes one unknown name of what else is a field",
  ],
];
/** What the package reads in another way than Excel's editor, which shows in the formula bar too: how its form follows from Excel's, and why. */
const ELSE: ReadonlyArray<
  readonly [formula: RegExp, ours: (theirs: string) => string, reason: string]
> = [
  [
    /\p{L}:\d\w*!/u,
    (theirs) => theirs.replace(/(\p{L}\w*):'(\d\w*)'!/gu, "'$1:$2'!"),
    "Excel takes the first sheet of Data:2024!A1 for a name, which nobody has, and the package takes the row of sheets",
  ],
  [
    /\[\s*[\t\r\n]\s*\[\w+\]/,
    (theirs) => theirs.replace(/\[ (\w+) \]/g, "[$1]"),
    "Excel keeps blanks beside the name of the column, for a tab or a line break that stood there",
  ],
];
/** A text or the name of a sheet in quotes, what stands in square brackets, or all between two of these. */
function* partsOf(formula: string) {
  for (let at = 0; at < formula.length;) {
    const first = formula[at] ?? "";
    let to = at + 1;
    if (first === "[")
      // In the name of a column, an apostrophe says that the next sign means nothing.
      for (let depth = 1; to < formula.length && depth > 0; to++)
        if (formula[to] === "'") to++;
        else depth += Number(formula[to] === "[") - Number(formula[to] === "]");
    else if (/["']/.test(first)) {
      const end = new RegExp(
        `(?:[^${first}]|${first}${first})*(?:${first}|$)`,
        "y",
      );
      end.lastIndex = to;
      end.exec(formula);
      to = Math.max(end.lastIndex, to);
    } else while (to < formula.length && !/["'[]/.test(formula[to] ?? "")) to++;
    yield formula.slice(at, to);
    at = to;
  }
}
/** What stands in square brackets without the blanks between its own brackets. A name keeps each of its characters. */
const plainBrackets = (text: string) => {
  const inside = [...partsOf(text.slice(1, -1))];
  return inside.some((part) => part.startsWith("["))
    ? `[${inside.map((part) => (part.startsWith("[") ? part : part.replace(/\s/g, ""))).join("")}]`
    : text;
};
/**
 * A formula without the blanks that mean nothing and without the characters that Excel ignores in names. Texts, sheets in quotes and names
 * in square brackets stay as they are, because each character counts there.
 */
const plain = (formula: string) => {
  const kept: Array<string> = [];
  // One character stands for each of them, with those in square brackets in front of the others.
  const keep = (text: string, from: number) =>
    String.fromCharCode(from + kept.push(text) - 1);
  const text = [...partsOf(formula)]
    .map((part, i, all) => {
      if (part.startsWith("[")) return keep(plainBrackets(part), 0xe000);
      if (part.startsWith('"')) return keep(part, 0xec00);
      // Each of the workbooks has its own file name, which Excel shows before a name.
      if (/^'\d+\.xlsx'$/.test(part)) return keep("[0]", 0xe000);
      // Excel also shows quotes around a name that reads like a cell without its soft hyphen.
      if (part.startsWith("'"))
        return all[i + 1]?.startsWith("!") === true
          ? keep(part, 0xec00)
          : part.slice(1, -1);
      return part;
    })
    .join("")
    // Excel writes `007` as `7`, `5.` as `5`, and `1E3` as `1000`.
    .replace(/(?<![\w.])0+(?=\d)/g, "")
    .replace(/(?<![\w.])(\d+)\.(?![\w.\ue000-\uebff])/g, "$1")
    .replace(/(?<![\w.])[\d.]+E[-+]?\d+/gi, (number) => String(Number(number)))
    .replace(/\r|\u00ad|\u200c|\u200d|\u2060|\ufeff|_xlnm\./g, "")
    // Excel writes the first column first.
    .replace(
      /(?<![\w.$])(\$?[A-Z]{1,3}):(\$?[A-Z]{1,3})(?![\w.$(!\ue000-\uebff])/gi,
      (area, a: string, b: string) =>
        numberOf(a) > numberOf(b) ? `${b}:${a}` : area,
    )
    // A blank between two references means the cells that both have, and several mean the same.
    .replace(/(^|[-+*/^&=<>,:({;])\s+/g, "$1")
    .replace(/\s+(?=$|[-+*/^&=<>%,:){};#\ue000-\uebff])/g, "")
    .replace(/\s+/g, " ")
    // Excel writes a name that nobody has as it saw it first.
    .toLowerCase();
  return text.replace(
    /[\ue000-\uf7ff]/g,
    (one) =>
      kept[one.charCodeAt(0) - (one < "\uec00" ? 0xe000 : 0xec00)] ?? one,
  );
};
/** The formulas of a file as it holds them, by sheet and cell. */
function storedIn(file: string): ReadonlyMap<string, string> {
  const found = new Map<string, string>();
  const parts = new Map(
    readZip(fs.readFileSync(file)).map((entry) => [entry.name, entry]),
  );
  for (const sheet of ["Calc", "Own"])
    for (const [, place, formula] of (
      parts.get(partOf(sheet))?.bytes().toString() ?? ""
    ).matchAll(/<c r="([A-Z]+\d+)"[^>]*><f[^>]*>([^<]*)<\/f>/g))
      found.set(`${sheet}!${String(place)}`, unescaped(String(formula)));
  return found;
}

const FIRST = 21;
interface Asked extends Formula {
  readonly sheet: string;
  readonly place: string;
  /** Both together. */
  readonly at: string;
}
/** One file of the package, with `kind` as what a formula is there. */
const put = async (
  base: string,
  kind: string,
  formulas: ReadonlyArray<Asked>,
) => {
  const [answer] = await ask.edit(folder, [
    {
      file: base,
      leave: false,
      protected: false,
      steps: formulas.map(({ text, sheet, place, own }) => ({
        // Nothing spills in a table.
        kind: own ? "formula" : kind,
        sheet,
        place,
        text,
      })),
    },
  ]);
  if (answer?.refused !== "")
    throw new Error(`Together: ${String(answer?.refused)}`);
  const file = path.join(folder, `${kind}.xlsx`);
  fs.renameSync(path.join(folder, "0"), file);
  return file;
};

/**
 * What has a function of its own. The package marks each one that calls it as a formula that can fill several cells, though nobody asked for that.
 * In a file without the mark, some of them show nothing.
 */
const MARKED = /\bLAMBDA\s*\(|\b(MyFn|Scale|FormatOf)\b/i;
/** When what the formulas give is compared, each has so many rows of its own, in a column that none of them reads. */
const ROOM = 40;
const FAR = "ZZ";
/**
 * Compares them all. Formulas fill cells of one another, and each file has others, so what they give is compared `withResults` in files
 * that hold the same ones: those that the package writes in other words than Excel, and those that it marks.
 */
async function compare(
  formulas: ReadonlyArray<Formula>,
  crowded: boolean,
  withResults = false,
) {
  const again = new Set<Formula>();
  const base = path.join(folder ?? "", "base.xlsx");
  writeWorkbook(base, crowded);
  let own = 0;
  const all = formulas.map((one, i): Asked => {
    const free = withResults
      ? `${FAR}${String(FIRST + i * ROOM)}`
      : `K${String(FIRST + i)}`;
    const place = one.own ? `H${String(++own + 1)}` : free;
    const sheet = one.own ? "Own" : "Calc";
    return { ...one, sheet, place, at: `${sheet}!${place}` };
  });
  const job = ({ text, sheet, place }: Asked): Job => ({
    file: base,
    leave: false,
    protected: false,
    steps: [{ kind: "formula", sheet, place, text }],
  });
  const refused: Array<string> = [];
  for (let i = 0; i < all.length; i += 500)
    refused.push(
      ...(await ask.edit(folder ?? "", all.slice(i, i + 500).map(job))).map(
        (answer) => answer.refused,
      ),
    );
  for (let i = 0; i < 500; i++)
    fs.rmSync(path.join(folder ?? "", String(i)), { force: true });
  const taken = all.filter((_, i) => refused[i] === "");
  const files = [
    await put(base, "formula", taken),
    await put(base, "spill", taken),
  ];
  const typed = all.filter(({ text }) => !OUTSIDE.test(text));

  const [typing, ...reading] = await excel(
    [
      {
        open: base,
        // Excel reads a formula in its other notation, R1C1, when it can't read it in this one. Nothing can be read there
        // that has `$A$1` in it.
        do: `${given(
          "all",
          typed.map(({ text, sheet, place }) => [
            sheet,
            place,
            text.replace(/^\s*=/, ""),
          ]),
        )}
foreach ($x in $all) {
  $c = $wb.Worksheets.Item($x[0]).Range($x[1]); $n = 0
  try { $c.Formula2 = '=' + $x[2] + '+$A$1'; $n = 1 } catch { try { $c.Formula2 = '=$A$1+' + $x[2]; $n = 1 } catch { } }
  try { $c.Formula2 = '=' + $x[2]; $n += [int]$c.HasFormula * 2 } catch { }
  if ($n -ne 3) { [void]$c.ClearContents() }
}
${look(withResults)}`,
        save: path.join(folder ?? "", "typed.xlsx"),
      },
      ...files.map((file) => ({
        open: file,
        do: `${given(
          "all",
          taken.map(({ sheet, place }) => [sheet, place]),
        )}
${look(withResults)}`,
        save: file.replace(".xlsx", "-saved.xlsx"),
      })),
    ],
    { limit: 1500, keep: true },
  );
  if (typing?.did === undefined || reading.some((one) => one.did === undefined))
    throw new Error(
      `Excel says ${JSON.stringify([typing, ...reading].map((one) => [one?.load, one?.why]))}`,
    );
  // The formulas that are lost say why.
  for (const [i, { load }] of reading.entries())
    if (load !== "normal")
      complain(`Excel had to repair ${path.basename(files[i] ?? "")}.`);
  const answers = new Map(
    Answers(typing.did[0]).map((answer, i) => [typed[i]?.at, answer]),
  );
  const [single, spilled] = reading.map((one) => {
    const texts = Answers(one.did?.[0]);
    return new Map(taken.map(({ at }, i) => [at, texts[i] ?? ["", ""]]));
  });
  const [theirs, ours, ...others] = [
    "typed.xlsx",
    "spill.xlsx",
    "formula.xlsx",
    "spill-saved.xlsx",
  ].map((name) => storedIn(path.join(folder ?? "", name)));

  const count: Record<string, number> = {};
  const add = (what: string) => {
    count[what] = (count[what] ?? 0) + 1;
  };
  for (const [i, entry] of all.entries()) {
    const { text, at, own: isOwn } = entry;
    const name = JSON.stringify(text);
    const why = refused[i] ?? "";
    const [typedAs, typedGives] = answers.get(at) ?? ["", ""];
    const taking = answers.has(at) ? typedAs !== "" : "nobody asked Excel";
    if (why !== "") {
      if (taking === true) {
        const reason = KEPT.find(
          ([formula, refusal]) => formula.test(text) && refusal.test(why),
        )?.[2];
        const says = `${name}, which Excel stores as ${JSON.stringify(theirs?.get(at))}: ${why}`;
        if (reason === undefined) complain(`refused ${says}`);
        else show(`refused ${says}`);
        add(
          reason === undefined
            ? "refused, taken by Excel, without a reason"
            : `refused, taken by Excel: ${reason}`,
        );
      } else
        add(taking === false ? "refused by both" : "refused, not asked Excel");
      continue;
    }
    const [alone, [shows, gives]] = [
      single?.get(at) ?? ["", ""],
      spilled?.get(at) ?? ["", ""],
    ];
    const lost = [alone[0], shows].find(
      (shown) =>
        shown === "" ||
        // A prefix of the file shows where Excel doesn't know a variable or a function by it.
        (!/_xl/i.test(text) && /_xl[a-z]+\./i.test(shown)),
    );
    if (lost !== undefined) {
      complain(
        `lost from the file: ${name}, stored as ${JSON.stringify(ours?.get(at))}, became ${JSON.stringify(lost)}`,
      );
      add("lost from the file");
    }
    if (taking !== true) {
      add(
        taking === false
          ? "taken, refused by Excel's editor"
          : "taken, not asked Excel",
      );
      if (taking === false)
        show(
          `not typed in Excel ${name}, which shows ${JSON.stringify(shows)}`,
        );
      continue;
    }
    if (MARKED.test(text) && !CHANGES.test(text)) {
      if (!withResults) again.add(entry);
      else if (alone[1] === typedGives && gives === typedGives)
        add(
          "with a function of its own, gives the same with and without `fills`",
        );
      else {
        complain(
          `other value: ${name} gives ${JSON.stringify(alone[1])}, with \`fills\` ${JSON.stringify(gives)}, and typed ${JSON.stringify(typedGives)}`,
        );
        add("with a function of its own, gives another value");
      }
    }
    const isStored = [ours, ...others].some(
      (one) => plain(one?.get(at) ?? "") === plain(theirs?.get(at) ?? ""),
    );
    if (isStored) {
      add("taken by both, stored the same");
      continue;
    }
    const [mine = "", other = ""] = [ours?.get(at), theirs?.get(at)];
    const says = `${name}, stored as ${JSON.stringify(mine)}, by Excel as ${JSON.stringify(other)}, shows ${JSON.stringify(shows)}, and typed ${JSON.stringify(typedAs)}, gives ${JSON.stringify([gives, typedGives])}`;
    const seen = [plain(shows), plain(typedAs)];
    const isShown =
      seen[0] === seen[1] ||
      // Nothing spills in a table, so Excel shows an `@` there for each area that is not one cell.
      (isOwn && seen[0]?.replaceAll("@", "") === seen[1]?.replaceAll("@", ""));
    const isSame =
      cutShort(mine) <= cutShort(other) &&
      [withoutAt(mine), withoutAt(mine).replace(OWN_NAME, "[0]!")].some(
        (one) => plain(one) === plain(withoutAt(other)),
      );
    // Excel reads the package's file as the same formula, so these brackets change nothing.
    const isInBrackets =
      plain(withoutAt(mine)) ===
      plain(withoutAt(other).replace(/:\((\$?[A-Z]{1,3})\)/gi, ":$1"));
    const reason = isSame
      ? "Excel leaves out an @ that means nothing"
      : isInBrackets
        ? "Excel puts brackets around a name behind a colon that reads like a column"
        : OTHERWISE.find(([formula]) => formula.test(text))?.[1];
    const otherWay = ELSE.find(
      ([formula, form]) =>
        formula.test(text) && plain(form(other)) === plain(mine),
    )?.[2];
    const isAlike = gives === typedGives || CHANGES.test(text);
    if (isShown && isAlike && reason !== undefined) {
      if (isSame || isInBrackets) again.add(entry);
      show(`other words in the file: ${says}`);
      add(`taken by both, stored in other words: ${reason}`);
    } else if (otherWay !== undefined) {
      show(`read in another way: ${says}`);
      add(`taken by both, read in another way: ${otherWay}`);
    } else {
      complain(`other text: ${says}`);
      add("taken by both, stored as something else");
    }
  }
  console.log(
    `${String(all.length)} formulas${crowded ? " in the crowded workbook" : ""}${withResults ? ", with what they give" : ""}`,
  );
  for (const [what, n] of Object.entries(count).toSorted(([a], [b]) =>
    a < b ? -1 : 1,
  ))
    console.log(`  ${String(n)} ${what}`);
  if (!withResults && again.size > 0) await compare([...again], crowded, true);
}

/** So many formulas stand in one file. */
const TOGETHER = 60_000;
/** Whether Excel opens a file with all of these that the package takes, and keeps each of them. Nobody types them, because there are too many. */
async function keeps(formulas: ReadonlyArray<string>, crowded: boolean) {
  const base = path.join(folder ?? "", "base.xlsx");
  writeWorkbook(base, crowded);
  const groups = Array.from(
    { length: Math.ceil(formulas.length / TOGETHER) },
    (_, i) => formulas.slice(i * TOGETHER, (i + 1) * TOGETHER),
  );
  const files: Array<{
    readonly file: string;
    readonly texts: ReadonlyArray<string>;
    readonly refused: ReadonlyArray<string>;
  }> = [];
  for (const [i, texts] of groups.entries())
    for (const fills of [false, true]) {
      const file = path.join(
        folder ?? "",
        `misplaced-${String(i)}-${fills ? "spill" : "formula"}.xlsx`,
      );
      const refused = await ask.formulas(file, {
        file: base,
        sheet: "Calc",
        column: "K",
        first: FIRST,
        fills,
        formulas: texts,
      });
      files.push({ file, texts, refused });
    }
  const seen = await excel(
    files.map(({ file, texts }) => ({
      open: file,
      do: `$a = $wb.Worksheets.Item('Calc').Range('K${String(FIRST)}:K${String(FIRST + texts.length)}').Formula2
$out = foreach ($i in 1..${String(texts.length)}) { [string]$a[$i, 1] }
ConvertTo-Json -Compress -InputObject @($out)`,
    })),
    { limit: 1500, keep: true },
  );
  let taken = 0;
  let lost = 0;
  for (const [i, { file, texts, refused }] of files.entries()) {
    const one = seen[i];
    if (one?.did === undefined)
      throw new Error(`Excel says ${JSON.stringify([one?.load, one?.why])}`);
    if (one.load !== "normal")
      complain(`Excel had to repair ${path.basename(file)}.`);
    const shown = Shown(one.did[0]);
    for (const [k, text] of texts.entries()) {
      if (refused[k] !== "") continue;
      taken++;
      if (shown[k]?.startsWith("=") === true) continue;
      lost++;
      complain(`lost from the file: ${JSON.stringify(text)}`);
    }
  }
  console.log(
    `${String(formulas.length)} formulas${crowded ? " in the crowded workbook" : ""}, each in two files: ${String(taken)} taken, of which Excel lost ${String(lost)}`,
  );
}

/**
 * Whether Excel opens a workbook with both names. It lets somebody call two sheets `Straße` and `Strasse`, and repairs the file
 * later, so only files tell.
 */
async function comparePairs(names: ReadonlyArray<string>) {
  const at = (name: string) => path.join(folder ?? "", name);
  writeWorkbook(at("base.xlsx"), false);
  const sheets = (...all: ReadonlyArray<string>): Job => ({
    file: at("base.xlsx"),
    leave: false,
    protected: false,
    steps: all.map((sheet) => ({ kind: "sheet", sheet, place: "", text: "" })),
  });
  const pairs = names.flatMap((one, i) =>
    names.slice(i + 1).map((other) => [one, other] as const),
  );
  const answers = await ask.edit(
    folder ?? "",
    pairs.map((pair) => sheets(...pair)),
  );
  for (const [i] of pairs.entries()) fs.rmSync(at(String(i)), { force: true });
  const refused = pairs.filter((_, i) => answers[i]?.refused !== "");
  const alike = new Set(
    refused.flatMap(([a, b]) => [`${a} ${b}`, `${b} ${a}`]),
  );

  // Each pair that the package takes stands in one of these, with all others that fit.
  const left = new Set(pairs.filter((_, i) => answers[i]?.refused === ""));
  const together: Array<ReadonlyArray<string>> = [];
  for (const pair of left) {
    const group: Array<string> = [...pair];
    const wanted = (name: string) =>
      [...left].filter(
        ([a, b]) =>
          (a === name && group.includes(b)) ||
          (b === name && group.includes(a)),
      ).length;
    for (const [name] of names
      .map((one) => [one, wanted(one)] as const)
      .toSorted(([, a], [, b]) => b - a))
      if (
        !group.includes(name) &&
        !group.some((one) => alike.has(`${one} ${name}`))
      )
        group.push(name);
    for (const one of left)
      if (group.includes(one[0]) && group.includes(one[1])) left.delete(one);
    together.push(group);
  }
  const made = await ask.edit(
    folder ?? "",
    together.map((group) => sheets(...group)),
  );
  for (const [i, { refused: why }] of made.entries()) {
    if (why !== "") throw new Error(why);
    fs.renameSync(at(String(i)), at(`together-${String(i)}.xlsx`));
  }
  for (const [i, [one, other]] of refused.entries())
    writeWorkbook(at(`pair-${String(i)}.xlsx`), false, {
      Jan: one,
      Feb: other,
    });
  const seen = await excel([
    ...together.map((_, i) => ({ open: at(`together-${String(i)}.xlsx`) })),
    ...refused.map((_, i) => ({ open: at(`pair-${String(i)}.xlsx`) })),
  ]);
  for (const [i, group] of together.entries())
    if (seen[i]?.load !== "normal")
      complain(
        `names of sheets: Excel had to repair ${JSON.stringify(group)}, which the package takes`,
      );
  let kept = 0;
  for (const [i, pair] of refused.entries())
    if (seen[together.length + i]?.load === "normal") {
      kept++;
      complain(
        `names of sheets: Excel opens ${JSON.stringify(pair)}, which the package refuses`,
      );
    }
  console.log(
    `${String(pairs.length)} pairs of names for sheets: ${String(pairs.length - refused.length)} taken, in ${String(together.length)} workbooks, and ${String(refused.length)} refused, of which Excel opens ${String(kept)}`,
  );
}

for (const what of chosen.length > 0
  ? chosen
  : ["list", "crowded", "misplaced", "arguments", "places", "names"])
  if (what === "names") await comparePairs(SPELLED);
  else if (what === "misplaced")
    for (const crowded of [false, true]) await keeps(MISPLACED, crowded);
  else if (what === "arguments")
    await keeps(
      asked(functions()).map(({ text }) => text),
      false,
    );
  else if (what === "places")
    await keeps(
      placed().map(({ typed }) => typed),
      false,
    );
  else if (what === "list" || what === "crowded")
    await compare(LIST, what === "crowded");
  else if (what.startsWith("="))
    await compare(
      what.split("¦").map((text) => ({ text, own: false })),
      true,
    );
  else await compare(randomFormulas(dice(Number(what)), 2000), true);
process.exit(bad > 0 ? 1 : 0);

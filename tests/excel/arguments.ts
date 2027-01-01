/**
 * What Excel said on 26 December 2026 about functions that read some of their arguments only as cells, such as `COUNTIFS`. An Excel of
 * its own opened a file with each formula of `asked`, and either kept the formula or repaired the file and lost it. The package has a
 * table of its own for this, `CELLS_ALONE`, and `arguments.test.ts` holds the two against each other. `typed.ts` with `arguments`
 * asks Excel again about everything that the package takes of these.
 */

import * as fs from "node:fs";
import * as path from "node:path";

const CELLS = "A1:A9";

/** The arguments among the first nine, counted from 1, in which Excel lost every calculation, number and result of `YEAR`. */
const ALONE: Readonly<Record<string, ReadonlyArray<number>>> = {
  AGGREGATE: [5, 6, 7],
  AREAS: [1],
  AVERAGEIF: [1, 3],
  AVERAGEIFS: [1, 2, 4],
  CELL: [2],
  COLUMN: [1],
  COUNTBLANK: [1],
  COUNTIF: [1],
  COUNTIFS: [1, 3],
  DAVERAGE: [1],
  DCOUNT: [1],
  DCOUNTA: [1],
  DGET: [1],
  DMAX: [1],
  DMIN: [1],
  DPRODUCT: [1],
  DSTDEV: [1],
  DSTDEVP: [1],
  DSUM: [1],
  DVAR: [1],
  DVARP: [1],
  FORMULATEXT: [1],
  ISFORMULA: [1],
  MAXIFS: [1, 2, 4],
  MINIFS: [1, 2, 4],
  OFFSET: [1],
  PHONETIC: [1],
  RANK: [2],
  "RANK.AVG": [2],
  "RANK.EQ": [2],
  ROW: [1],
  SUBTOTAL: [2, 3, 4, 5, 6],
  SUMIF: [1, 3],
  SUMIFS: [1, 2, 4],
};

/** The functions that can stand in such an argument. Excel lost the formula with each of the others. */
const GIVE_CELLS =
  "CHOOSE DROP IF IFS INDEX INDIRECT LAMBDA LET OFFSET REDUCE SINGLE SWITCH TAKE TRIMRANGE XLOOKUP".split(
    " ",
  );

/** What Excel kept in each of these arguments. */
const KEPT =
  `#REF!¦(A1:A9)¦IF(TRUE,A1:A9)¦IF(TRUE,A1:A9*1)¦INDEX(A1:B9,0,1)¦OFFSET(A1,0,0,9,1)¦INDIRECT("A1:A9")¦CHOOSE(1,A1:A9,B1:B9)¦XLOOKUP(1,A1:A9,B1:B9)¦TaxRate¦MyFn(1)¦Orders[Qty]¦@A1:A9¦A1#¦(A1:A2,B1:B2)¦A1:.A9¦Data!A1:A9¦Jan:Feb!A1:A9¦LET(x,A1:A9,x)¦LET(x,A1:A9*1,x)¦LAMBDA(x,x)(A1:A9)`.split(
    "¦",
  );
/** What it lost in each of them. */
const LOST =
  `A1:A9*1¦1¦"x"¦{1,2}¦TRUE¦#N/A¦YEAR(A1:A9)¦FILTER(A1:A9,A1:A9>1)¦(A1:A9*1)¦TaxRate*2¦Orders[Qty]*1¦-A1:A9¦A1:A9%¦A1.Price¦+A1:A9¦A1:A9&""`.split(
    "¦",
  );

/** More that it kept, in the arguments of `PLACES`. A sign behind an `@` belongs to the `@`. */
const KEPT_TOO =
  `@1¦@YEAR(A1)¦@(A1:A9*1)¦@(A1:A9)¦@-A1¦@Orders[Qty]¦@IF(TRUE,A1:A9)¦@TRUE¦@"x"¦@{1,2}¦@#N/A¦@SUM¦(@-A1)¦@--A1¦@+A1:A9¦@-YEAR(A1)¦@(-A1)¦@@A1¦@-@A1¦@ -A1¦@(A1%)¦(@1)¦(@A1)¦((@-A1))¦@(A1.Price)¦Orders[@Qty]¦TaxRate.Price¦LAMBDA(x,x)¦LAMBDA(x,x+1)(1)¦LAMBDA(x,A1:A9)¦LAMBDA(x,x)(A1)(1)¦A1:A9 A3:B4¦A1:A9 ¦ A1:A9¦(A1:A9 A3:B4)¦((A1:A9))¦(A1,B1)¦(#REF!)¦Data!#REF!¦A1:INDEX(A1:A9,3)¦INDEX(A1:A9,1):A9¦A1#:A9¦A1:A9#¦1:1¦A:A¦$A$1¦TaxRate:A9¦Unknown¦Unknown.Name¦Unknown(1)¦Data!TaxRate¦[Prices.xlsx]Data!A1¦'[Prices.xlsx]Data'!A1:A9¦IF(TRUE,1)¦IF(TRUE,A1.Price)¦IF(TRUE,A1) A1:A9¦IF(TRUE,A1)#¦INDEX({1,2},1)¦CHOOSE(1,1)¦LET(x,1,x)¦LET(x,A1:A9,x*1)¦LET(x,A1,x.Price)¦A.:.A¦Orders¦Orders[]¦Orders[#All]¦Orders[[#This Row],[Qty]]¦Orders[Qty]:Orders[Qty]`.split(
    "¦",
  );
const LOST_TOO =
  `@A1:A9*1¦-@A1¦@-A1%¦@-A1*1¦@-A1&A2¦@A1%¦@1%¦@1*1¦@{1,2}*1¦(@A1*1)¦(@A1)*1¦@A1.Price¦(@A1.Price)¦@IF(TRUE,A1).Price¦(A1.Price)¦((A1.Price))¦(A1).Price¦A1.[Unit price]¦A1#.Price¦A1.Price.Name¦Data!A1.Price¦(A1:A9.Price)¦Orders[@Qty].Price¦(Orders[Qty].Price)¦TaxRate.[a b]¦(TaxRate).Price¦IF(TRUE,A1).Price¦(IF(TRUE,A1)).Price¦LET(x,A1:A9,x).Price¦LAMBDA(x,x)(A1).Price¦Unknown(1).Price¦SUM¦(SUM)¦((A1:A9)*1)¦(-A1)¦-(A1:A9)¦(A1:A9)%¦#REF!*1¦IF(TRUE,1)*1¦IF(TRUE,A1)%¦LAMBDA(x,x)(A1)*1¦Unknown(1)*1¦Unknown*1¦Data!TaxRate*1¦Jan:Feb!A1:A9*1¦A1#*1¦1:1*1¦A1=1¦A1<>1¦A1^2¦A1&A2¦NOT(A1)¦(YEAR(A1))¦(A1:A9,B1:B9*1)¦-1¦+1¦1%¦""¦{1;2}¦#VALUE!¦("x")¦(1)¦((1))¦(TRUE)¦(#N/A)¦({1,2})¦A1:.A9.Price¦A1.:A9.Price¦A1.:.A9.Price¦Data!A1:.A9.Price¦@A1:.A9.Price¦(A1:.A9.Price)¦(A1:.A9).Price¦A1:.A9.[a b]¦A1:.A9.Price.Name`.split(
    "¦",
  );
/** `_` is where the value goes. The last one has it in its argument 121. */
const PLACES = [
  "COUNTIF(_,1)",
  "ROW(_)",
  "SUMIFS(A1:A9,_,1)",
  "SUBTOTAL(9,A1:A9,_)",
  "RANK(1,_)",
  "LET(x,A1:A9,COUNTIF(_,1))",
  `COUNTIFS(${"A1:A9,1,".repeat(60)}_,1)`,
];

/** Whole formulas that it kept, and others that it lost. */
const WHOLE_KEPT =
  `ROW()¦ROW( )¦COLUMN()¦AGGREGATE(9,4,A1:A9*1)¦AGGREGATE(14,6,A1:A9/B1:B9,1)¦AGGREGATE(9,4,A1,A2*1)¦AGGREGATE(9,4,A1,,A3)¦COUNTIF(A1:A9,YEAR(B1))¦COUNTIF(A1:A9,-1)¦COUNTIF(A1:A9,)¦COUNTIFS(A1:A9,)¦COUNTIFS(A1:A9,,B1:B9,)¦SUMIFS(A1:A9,B1:B9,)¦AVERAGEIF(A1:A9,,B1:B9)¦OFFSET(A1,1*2,YEAR(A1))¦OFFSET(A1,,1)¦OFFSET(IF(A1,B1,C1),1,1)¦RANK(A1*1,A1:A9)¦RANK(A1,A1:A9,1*1)¦CELL("row")¦DSUM(A1:B9,1,1)¦DSUM(A1:B9,1,{1,2})¦GETPIVOTDATA("x",1)¦LET(x,A1:A9,COUNTIF(@x,1))¦LET(x,A1:A9,COUNTIF(x:A9,1))¦LET(x,1,ROW(x))¦LET(ROW,A1*1,ROW(ROW))¦LET(f,LAMBDA(x,x),COUNTIF(f(A1:A9),1))¦LET(f,LAMBDA(x,x),COUNTIF(f,1))¦LAMBDA(x,COUNTIF(x,1))(A1)¦MAP(A1:A9,ROW)¦MAP(A1:A9,LAMBDA(x,ROW(x)))¦-ROW(A1)¦ROW(A1)+ROW(1:1)¦SUMPRODUCT((YEAR(A1:A9)=2024)*1)¦SUMPRODUCT((YEAR(A1:A9)=2024)*B1:B9)`.split(
    "¦",
  );
const WHOLE_LOST =
  `COUNTIFS(YEAR(A1:A9),2024)¦countifs(year(a1:a9),2024)¦SUMIF(YEAR(A1:A9),2024,B1:B9)¦SUMIF(A1:A9,2024,B1:B9*2)¦AVERAGEIF(A1:A9,1,)¦SUMIF(A1:A9,1,)¦SUMIF(,1)¦COUNTIFS(,1)¦COUNTIFS(A1:A9,1,,1)¦SUBTOTAL(9,)¦SUBTOTAL(9,A1,)¦SUBTOTAL(9,,A1)¦SUBTOTAL(9,A1,B1,C1*1)¦AGGREGATE(9,4,A1,A2,A3*1)¦AGGREGATE(9,4,A1,A2,)¦AGGREGATE(9,4,A1,A2,A3,A4*1)¦RANK(1,)¦RANK(1,,1)¦CELL("row",)¦OFFSET(,1,1)¦SUM(COUNTIF(A1*1,1))¦IF(COUNTIF(YEAR(A1),1),1,2)¦PHONETIC(A1&A2)¦ISFORMULA(1)¦DSUM(A1:B9*1,1,A1:B9)¦LET(x,A1,COUNTIF(x.Price,1))¦LET(x,A1,COUNTIF((x.Price),1))¦LET(x,A1:A9,COUNTIF(x*1,1))¦LET(f,LAMBDA(x,x),COUNTIF(f(A1)*1,1))¦LAMBDA(x,COUNTIF(x*1,1))(A1)¦MAP(A1:A9,LAMBDA(x,ROW(x*1)))¦_xlfn.COUNTIFS(YEAR(A1:A9),2024)¦_XLFN.COUNTIF(1,1)¦_xlfn._xlws.COUNTIF(1,1)`.split(
    "¦",
  );

/** A function as the package's own list has it. */
export interface Counted {
  readonly name: string;
  readonly least: number;
  readonly most: number;
  /** How many arguments come together. */
  readonly step: number;
  /** Whether Excel got it after 2007, so that a file has a prefix before its name. */
  readonly isNewer: boolean;
}
export interface Asked {
  readonly text: string;
  readonly isKept: boolean;
}

/** Excel's functions, from the package's own list. */
export const functions = (): ReadonlyArray<Counted> => {
  const source = fs.readFileSync(
    path.resolve(
      import.meta.dirname,
      "../../packages/xlsx/src/functions.blood",
    ),
    "utf8",
  );
  return [
    ...source.matchAll(
      /\("([A-Z0-9._]+)", (\d+), (\d+), (\d+), (true|false)\)/g,
    ),
  ].map(([, name = "", least, most, step, isNewer]) => ({
    name,
    least: Number(least),
    most: Number(most),
    step: Number(step),
    isNewer: isNewer === "true",
  }));
};

/** The functions that need a variable, or another function, in their arguments. */
const NEEDS_MORE = new Set(["LET", "LAMBDA"]);
const call = (name: string, count: number, at = 0, value = CELLS) =>
  `${name}(${Array.from({ length: count }, (_, i) => (i + 1 === at ? value : CELLS)).join(",")})`;
/** The fewest arguments, and up to four more. */
const countsOf = ({ least, most, step }: Counted) =>
  [...new Set([least, Math.min(most, least + (step === 2 ? 2 : 4))])].filter(
    (count) => count > 0,
  );

/** Every formula that Excel was asked about. */
export const asked = (
  functions: ReadonlyArray<Counted>,
): ReadonlyArray<Asked> => {
  const out: Array<Asked> = [];
  const add = (isKept: boolean, texts: ReadonlyArray<string>) => {
    for (const text of texts) out.push({ text, isKept });
  };
  for (const one of functions) {
    if (NEEDS_MORE.has(one.name)) continue;
    const alone = ALONE[one.name] ?? [];
    for (const count of countsOf(one)) {
      add(true, [call(one.name, count)]);
      for (let at = 1; at <= Math.min(count, 9); at += 1)
        add(
          !alone.includes(at),
          ["A1:A9*1", "1", "YEAR(A1:A9)"].map((value) =>
            call(one.name, count, at, value),
          ),
        );
    }
    // Each function inside such an argument.
    const inner = call(one.name, one.least);
    add(GIVE_CELLS.includes(one.name), [
      `COUNTIF(${inner},1)`,
      `SUBTOTAL(9,A1:A9,${inner})`,
    ]);
    for (const at of alone) {
      const count = countsOf(one).find((x) => x >= at) ?? at;
      add(
        true,
        KEPT.map((value) => call(one.name, count, at, value)),
      );
      // Excel reads `_xlfn.` before an older function as nothing.
      add(true, [`_xlfn.${call(one.name, count)}`]);
      add(
        false,
        ["A1:A9*1", "1", "YEAR(A1:A9)"].map(
          (value) => `_xlfn.${call(one.name, count, at, value)}`,
        ),
      );
      // A single argument that is empty is none, as in `ROW()`.
      add(
        false,
        [...LOST, ...(count > 1 ? [""] : [])].map((value) =>
          call(one.name, count, at, value),
        ),
      );
    }
  }
  for (const place of PLACES) {
    const put = (value: string) => place.replace("_", () => value);
    add(true, KEPT_TOO.map(put));
    add(false, LOST_TOO.map(put));
  }
  add(true, WHOLE_KEPT);
  add(false, WHOLE_LOST);
  return out;
};

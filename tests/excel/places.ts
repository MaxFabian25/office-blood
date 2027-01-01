/**
 * Every function of Excel in every place of a formula where its name can stand, also behind a sheet and behind another workbook, and
 * what Excel said about each on 26 December 2026. An Excel of its own opened files that no line of the package wrote, and either kept
 * a formula or repaired the file and lost it. `places.test.ts` holds the package against these answers, and `placed.ts` asks Excel again.
 */
import { functions } from "./arguments.ts";
import type { Counted } from "./arguments.ts";

/**
 * A place, as somebody types it and as a file holds it. In both, `_F` is the function, `_B` its bare name, and `~` as many arguments as
 * it needs. `~-` is one too few and `~+` one too many. In a file, `_F` has the prefix that Excel writes, and `_H` is a function that is
 * handed over to another one.
 */
interface Place {
  readonly typed: string;
  /** Nothing when it is the same as `typed`. */
  readonly stored?: string;
  /** The same when somebody typed `_xlfn.` before the name, if the file isn't the same then. */
  readonly prefixed?: string;
  /** The functions with which Excel lost the formula, as `namesIn` reads them. */
  readonly lost: string;
  readonly lostPrefixed?: string;
}

export const PLACES: ReadonlyArray<Place> = [
  { typed: "_F(~)", lost: "none" },
  { typed: "_F(~-)", lost: "all -SORTBY" },
  { typed: "_F(~+)", lost: "all" },
  {
    typed: "_F()",
    lost: "all -COLUMN -FALSE -NA -NOW -PI -RAND -RANDARRAY -ROW -SHEET -SHEETS -TODAY -TRUE",
  },
  { typed: "_F(~,)", lost: "notLonger" },
  { typed: "_F(,~)", lost: "notLonger +OFFSET -CELL -SUBTOTAL" },
  {
    typed: "_F({1,2})",
    lost: "notSingle +AREAS +COLUMN +COUNTBLANK +FORMULATEXT +ISFORMULA +PHONETIC +ROW",
  },
  {
    typed: "_F(1)",
    lost: "notSingle +AREAS +COLUMN +COUNTBLANK +FORMULATEXT +ISFORMULA +PHONETIC +ROW",
  },
  { typed: "_F(\n~)", lost: "none" },
  { typed: "_F( ~ )", lost: "none" },
  { typed: "(_F(~))", lost: "none" },
  { typed: "_F(~)+1", lost: "none" },
  { typed: "-_F(~)%", lost: "none" },
  { typed: '1+_F(~)&"a"', lost: "none" },
  { typed: "SUM(_F(~),1)", lost: "none" },
  {
    typed: "_F(_F(~))",
    lost: "notSingle +AREAS +COLUMN +COUNTBLANK +FORMULATEXT +ISFORMULA +PHONETIC +ROW",
  },
  { typed: "IF(TRUE,_F(~),_F(~))", lost: "none" },
  { typed: "MyFn(_F(~))", lost: "none" },
  { typed: '"_B("&_F(~)', lost: "none" },
  { typed: "COUNTIF(_F(~),1)", lost: "values" },
  { typed: "COUNTIF(A1:A9,_F(~))", lost: "none" },
  { typed: "ROW(_F(~))", lost: "values" },
  { typed: "_F(~):A9", lost: "values" },
  { typed: "A1:_F(~)", lost: "values" },
  { typed: "_F(~):_F(~)", lost: "values" },
  { typed: "_F(~) A1:B9", lost: "values" },
  { typed: "A1:B9 _F(~)", lost: "values" },
  { typed: "(_F(~),A1)", lost: "values" },
  { typed: "_F(~)(1)", lost: "values" },
  { typed: "(_F(~))(1)", lost: "values" },
  { typed: "_F(~)A1", lost: "all" },
  { typed: "_F(~)_F(~)", lost: "all" },
  { typed: "{_F(~)}", lost: "all" },
  { typed: "_xlfn._xlws._B(~)", stored: "_F(~)", lost: "none" },
  { typed: "_XLFN._B(~)", stored: "_F(~)", lost: "none" },
  { typed: "_F(~)#", stored: "_xlfn.ANCHORARRAY(_F(~))", lost: "values" },
  { typed: "_F(~).Price", stored: '_FV(_F(~),"Price")', lost: "none" },
  { typed: "(_F(~)).Price", stored: '_FV((_F(~)),"Price")', lost: "none" },
  { typed: "_F(~).Price+1", stored: '_FV(_F(~),"Price")+1', lost: "none" },
  {
    typed: "COUNTIF(_F(~).Price,1)",
    stored: 'COUNTIF(_FV(_F(~),"Price"),1)',
    lost: "all",
  },
  { typed: "@_F(~)", stored: "_xlfn.SINGLE(_F(~))", lost: "none" },
  {
    typed: "COUNTIF(@_F(~),1)",
    stored: "COUNTIF(_xlfn.SINGLE(_F(~)),1)",
    lost: "none",
  },
  { typed: "@-_F(~)", stored: "_xlfn.SINGLE(-_F(~))", lost: "none" },
  { typed: "_F(@A1:A9)", stored: "_F(_xlfn.SINGLE(A1:A9))", lost: "notSingle" },
  {
    typed: "_F(A1:.A9)",
    stored: "_F(_xlfn._TRO_TRAILING(A1:A9))",
    lost: "notSingle",
  },
  {
    typed: "LET(x,_F(~),x)",
    stored: "_xlfn.LET(_xlpm.x,_F(~),_xlpm.x)",
    lost: "none",
  },
  {
    typed: "LET(SUM,1,_F(~)+SUM)",
    stored: "_xlfn.LET(_xlpm.SUM,1,_F(~)+_xlpm.SUM)",
    lost: "none",
  },
  {
    typed: "LET(_B,1,_B+_F(~))",
    stored: "_xlfn.LET(_xlpm._B,1,_xlpm._B+_F(~))",
    lost: "none",
  },
  {
    typed: "LET(f,_B,f(~))",
    stored: "_xlfn.LET(_xlpm.f,_H,_xlpm.f(~))",
    lost: "none",
  },
  {
    typed: "LET(f,LAMBDA(x,_F(x)),f(1))",
    stored: "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_F(_xlpm.x)),_xlpm.f(1))",
    lost: "notSingle",
  },
  {
    typed: "LAMBDA(_B,_B)(1)",
    stored: "_xlfn.LAMBDA(_xlpm._B,_xlpm._B)(1)",
    lost: "none",
  },
  {
    typed: "MAP(A1:A9,LAMBDA(x,_F(x)))",
    stored: "_xlfn.MAP(A1:A9,_xlfn.LAMBDA(_xlpm.x,_F(_xlpm.x)))",
    lost: "notSingle",
  },
  {
    typed: "MAP(A1:A9,_F)",
    stored: "_xlfn.MAP(A1:A9,_H)",
    prefixed: "_xlfn.MAP(A1:A9,_xlfn._B)",
    lost: "none",
  },
  {
    typed: "MAP(A1:A9,_xleta._B)",
    stored: "_xlfn.MAP(A1:A9,_xleta._B)",
    lost: "none",
  },
  { typed: "_F", stored: "_H", prefixed: "_xlfn._B", lost: "none" },
  { typed: "_F+1", stored: "_H+1", prefixed: "_xlfn._B+1", lost: "none" },
  {
    typed: "(_F)(~)",
    stored: "(_H)(~)",
    prefixed: "(_xlfn._B)(~)",
    lost: "all -ECMA.CEILING -ISO.CEILING -LAMBDA -LET -LOG10 -NETWORKDAYS.INTL -WORKDAY.INTL",
    lostPrefixed: "none",
  },
  {
    typed: "COUNTIF(_F,1)",
    stored: "COUNTIF(_H,1)",
    prefixed: "COUNTIF(_xlfn._B,1)",
    lost: "all -ECMA.CEILING -ISO.CEILING -LAMBDA -LET -LOG10 -NETWORKDAYS.INTL -WORKDAY.INTL",
    lostPrefixed: "none",
  },
  {
    typed: "_F.Price",
    stored: "_B.Price",
    prefixed: "_xlfn._B.Price",
    lost: "none",
  },
  {
    typed: "_F (~)",
    stored: "_B (~)",
    prefixed: "_xlfn._B (~)",
    lost: "tight",
  },
  {
    typed: "_F ( ~ )",
    stored: "_B ( ~ )",
    prefixed: "_xlfn._B ( ~ )",
    lost: "tight",
  },
  {
    typed: "Data!_F(~)",
    stored: "Data!_B(~)",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "SUM(Data!_F(~))",
    stored: "SUM(Data!_B(~))",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "Data!_F",
    stored: "Data!_B",
    prefixed: "Data!_xlfn._B",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "Data!_F+1",
    stored: "Data!_B+1",
    prefixed: "Data!_xlfn._B+1",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "'My sheet'!_F(~)",
    stored: "'My sheet'!_B(~)",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "SUM('My sheet'!_F(~))",
    stored: "SUM('My sheet'!_B(~))",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "'My sheet'!_F",
    stored: "'My sheet'!_B",
    prefixed: "'My sheet'!_xlfn._B",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "'My sheet'!_F+1",
    stored: "'My sheet'!_B+1",
    prefixed: "'My sheet'!_xlfn._B+1",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "Jan:Feb!_F(~)",
    stored: "Jan:Feb!_B(~)",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "SUM(Jan:Feb!_F(~))",
    stored: "SUM(Jan:Feb!_B(~))",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "Jan:Feb!_F",
    stored: "Jan:Feb!_B",
    prefixed: "Jan:Feb!_xlfn._B",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "Jan:Feb!_F+1",
    stored: "Jan:Feb!_B+1",
    prefixed: "Jan:Feb!_xlfn._B+1",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "[Prices.xlsx]!_F(~)",
    stored: "[Prices.xlsx]!_B(~)",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "SUM([Prices.xlsx]!_F(~))",
    stored: "SUM([Prices.xlsx]!_B(~))",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "[Prices.xlsx]!_F",
    stored: "[Prices.xlsx]!_B",
    prefixed: "[Prices.xlsx]!_xlfn._B",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "[Prices.xlsx]!_F+1",
    stored: "[Prices.xlsx]!_B+1",
    prefixed: "[Prices.xlsx]!_xlfn._B+1",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "[Prices.xlsx]Data!_F(~)",
    stored: "[Prices.xlsx]Data!_B(~)",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "SUM([Prices.xlsx]Data!_F(~))",
    stored: "SUM([Prices.xlsx]Data!_B(~))",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "[Prices.xlsx]Data!_F",
    stored: "[Prices.xlsx]Data!_B",
    prefixed: "[Prices.xlsx]Data!_xlfn._B",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "[Prices.xlsx]Data!_F+1",
    stored: "[Prices.xlsx]Data!_B+1",
    prefixed: "[Prices.xlsx]Data!_xlfn._B+1",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "COUNTIF(Data!_F(~),1)",
    stored: "COUNTIF(Data!_B(~),1)",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "Data!_F(~):A9",
    stored: "Data!_B(~):A9",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "A1:Data!_F(~)",
    stored: "A1:Data!_B(~)",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "@Data!_F(~)",
    stored: "_xlfn.SINGLE(Data!_B(~))",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "Data!_F()",
    stored: "Data!_B()",
    lost: "older +FILTER +SORT -LOG10",
  },
  {
    typed: "Data!_F (~)",
    stored: "Data!_B (~)",
    prefixed: "Data!_xlfn._B (~)",
    lost: "tight",
  },
  {
    typed: "MAP(A1:A9,Data!_F)",
    stored: "_xlfn.MAP(A1:A9,Data!_B)",
    prefixed: "_xlfn.MAP(A1:A9,Data!_xlfn._B)",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  { typed: "Data!_xleta._B", lost: "all -LAMBDA -LET" },
  { typed: "_xleta._B", lost: "none" },
  { typed: "_xleta._B(~)", lost: "all -LAMBDA -LET" },
  { typed: "_xlws._B(~)", lost: "none" },
  { typed: "_xludf._B(~)", lost: "none" },
  { typed: "_xll._B(~)", lost: "none" },
  { typed: "_xlfn._xlfn._B(~)", lost: "none" },
  { typed: "_F(Data!A1)", lost: "notSingle" },
  { typed: "_F([Prices.xlsx]Data!A1)", lost: "notSingle" },
  { typed: "_F(Orders[Qty])", lost: "notSingle" },
  { typed: "_F(#REF!)", lost: "notSingle" },
  { typed: "_F(TaxRate)", lost: "notSingle" },
  {
    typed: "_F!A1",
    stored: "_B!A1",
    prefixed: "_xlfn._B!A1",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "_F[Qty]",
    stored: "_B[Qty]",
    prefixed: "_xlfn._B[Qty]",
    lost: "none +FALSE +LOG10 +TRUE",
    lostPrefixed: "none",
  },
  { typed: "Orders[_F]", lost: "none" },
  {
    typed: "_F:_F",
    stored: "_B:_B",
    prefixed: "_xlfn._B:_xlfn._B",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "_F:A9",
    stored: "_B:A9",
    prefixed: "_xlfn._B:A9",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  {
    typed: "_F A1",
    stored: "_B A1",
    prefixed: "_xlfn._B A1",
    lost: "none +FALSE +TRUE",
    lostPrefixed: "none",
  },
  { typed: "_F1", stored: "_B1", prefixed: "_xlfn._B1", lost: "none" },
  {
    typed: "_F.1(~)",
    stored: "_B.1(~)",
    prefixed: "_xlfn._B.1(~)",
    lost: "none",
  },
  { typed: "_F_(~)", stored: "_B_(~)", prefixed: "_xlfn._B_(~)", lost: "none" },
];

const ALL = functions();
/** What can give cells, or a function of its own. */
const GIVERS =
  "CHOOSE DROP IF IFS INDEX INDIRECT LAMBDA LET OFFSET REDUCE SINGLE SWITCH TAKE TRIMRANGE XLOOKUP".split(
    " ",
  );
/** What Excel lets have a single argument, when that is a cell. */
const SINGLE =
  "ABS ACOS ACOSH ACOT ACOTH AND ARABIC AREAS ARRAYTOTEXT ASC ASIN ASINH ATAN ATANH AVEDEV AVERAGE AVERAGEA BAHTTEXT BIN2DEC BIN2HEX BIN2OCT BYCOL BYROW CEILING.MATH CEILING.PRECISE CELL CHAR CLEAN CODE COLUMN COLUMNS CONCAT CONCATENATE COS COSH COT COTH COUNT COUNTA COUNTBLANK CSC CSCH CUBESETCOUNT CUBEVALUE DATEVALUE DAY DBCS DEC2BIN DEC2HEX DEC2OCT DEGREES DELTA DETECTLANGUAGE DEVSQ DOLLAR ENCODEURL ERF ERF.PRECISE ERFC ERFC.PRECISE ERROR.TYPE EVEN EXP FACT FACTDOUBLE FISHER FISHERINV FIXED FLOOR.MATH FLOOR.PRECISE FORMULATEXT GAMMA GAMMALN GAMMALN.PRECISE GAUSS GCD GEOMEAN GESTEP GROWTH HARMEAN HEX2BIN HEX2DEC HEX2OCT HOUR HSTACK HYPERLINK IMABS IMAGE IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMEXP IMLN IMLOG10 IMLOG2 IMPORTCSV IMPORTTEXT IMPRODUCT IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUM IMTAN INDIRECT INFO INT IRR ISBLANK ISERR ISERROR ISEVEN ISFORMULA ISLOGICAL ISNA ISNONTEXT ISNUMBER ISO.CEILING ISODD ISOMITTED ISOWEEKNUM ISREF ISTEXT KURT LAMBDA LCM LEFT LEFTB LEN LENB LINEST LN LOG LOG10 LOGEST LOWER MAX MAXA MDETERM MEDIAN MIN MINA MINUTE MINVERSE MODE MODE.MULT MODE.SNGL MONTH MULTINOMIAL MUNIT N NORM.S.INV NORMSDIST NORMSINV NOT NUMBERVALUE OCT2BIN OCT2DEC OCT2HEX ODD OR PHI PHONETIC PRODUCT PROPER RADIANS RANDARRAY RIGHT RIGHTB ROMAN ROW ROWS SEC SECH SECOND SEQUENCE SHEET SHEETS SIGN SIN SINGLE SINH SKEW SKEW.P SORT SQRT SQRTPI STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA SUM SUMPRODUCT SUMSQ T TAN TANH THAIDAYOFWEEK THAIDIGIT THAIMONTHOFYEAR THAINUMSOUND THAINUMSTRING THAISTRINGLENGTH THAIYEAR TIMEVALUE TOCOL TOROW TRANSLATE TRANSPOSE TREND TRIM TRIMRANGE TRUNC TYPE UNICHAR UNICODE UNIQUE UPPER USDOLLAR VALUE VALUETOTEXT VAR VAR.P VAR.S VARA VARP VARPA VSTACK WEBSERVICE WEEKDAY WEEKNUM XOR YEAR".split(
    " ",
  );
/** What can have one argument more than it needs. */
const LONGER =
  "ACCRINT ACCRINTM ADDRESS AGGREGATE AMORDEGRC AMORLINC AND ARRAYTOTEXT AVEDEV AVERAGE AVERAGEA BASE BETA.DIST BETA.INV BETADIST BETAINV BIN2HEX BIN2OCT BINOM.DIST.RANGE BYCOL BYROW CEILING.MATH CEILING.PRECISE CHOOSE CHOOSECOLS CHOOSEROWS COMPLEX CONCAT CONCATENATE COUNT COUNTA COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUBEKPIMEMBER CUBEMEMBER CUBERANKEDMEMBER CUBESET CUBEVALUE DAYS360 DB DDB DEC2BIN DEC2HEX DEC2OCT DELTA DEVSQ DISC DOLLAR DROP DURATION ERF EXPAND FILTER FIND FINDB FIXED FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FV GCD GEOMEAN GESTEP GETPIVOTDATA GROUPBY GROWTH HARMEAN HEX2BIN HEX2OCT HLOOKUP HSTACK HYPERLINK IF IMAGE IMPORTCSV IMPORTTEXT IMPRODUCT IMSUM INDEX INDIRECT INTRATE IPMT IRR ISO.CEILING KURT LCM LEFT LEFTB LINEST LOG LOGEST LOOKUP MAP MATCH MAX MAXA MDURATION MEDIAN MIN MINA MODE MODE.MULT MODE.SNGL MULTINOMIAL NETWORKDAYS NETWORKDAYS.INTL NPER NPV NUMBERVALUE OCT2BIN OCT2HEX ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD OFFSET OR PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC PIVOTBY PMT PPMT PRICE PRICEDISC PRICEMAT PROB PRODUCT PV RANDARRAY RANK RANK.AVG RANK.EQ RATE RECEIVED REGEXEXTRACT REGEXREPLACE REGEXTEST RIGHT RIGHTB ROMAN RTD SEARCH SEARCHB SEQUENCE SKEW SKEW.P SORT STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA STOCKHISTORY SUBSTITUTE SUM SUMPRODUCT SUMSQ SWITCH TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW TRANSLATE TREND TRIMRANGE TRUNC UNIQUE USDOLLAR VALUETOTEXT VAR VAR.P VAR.S VARA VARP VARPA VDB VLOOKUP VSTACK WEEKDAY WEEKNUM WORKDAY WORKDAY.INTL WRAPCOLS WRAPROWS XIRR XLOOKUP XMATCH XOR YEARFRAC YIELD YIELDDISC YIELDMAT Z.TEST ZTEST".split(
    " ",
  );
/** What Excel can't read when a blank stands before the bracket. */
const TIGHT =
  "COLUMN FALSE LET NA NOW PI RAND RANDARRAY ROW SHEET SHEETS TODAY TRUE".split(
    " ",
  );
const allBut = (names: ReadonlyArray<string>) =>
  ALL.map(({ name }) => name).filter((name) => !names.includes(name));
const GROUPS: Readonly<Record<string, ReadonlyArray<string>>> = {
  none: [],
  all: allBut([]),
  values: allBut(GIVERS),
  notSingle: allBut(SINGLE),
  notLonger: allBut(LONGER),
  tight: TIGHT,
  older: ALL.filter(({ isNewer }) => !isNewer).map(({ name }) => name),
  newer: ALL.filter(({ isNewer }) => isNewer).map(({ name }) => name),
};

/**
 * The functions that a few words name. `values` can't give cells, `notSingle` can't have a single argument, `notLonger` not one more
 * than they need, and `tight` no blank before the bracket. `older +SORT +FILTER` are those from before 2010 and these two, and `all -IF` all but one.
 */
export function namesIn(words: string): ReadonlySet<string> {
  const [group = "", ...others] = words.split(" ");
  const names = new Set(GROUPS[group]);
  for (const other of others)
    if (other.startsWith("+")) names.add(other.slice(1));
    else names.delete(other.slice(1));
  return names;
}
/** The shortest words that name these functions among those that were asked about. */
export const wordsFor = (
  names: ReadonlySet<string>,
  asked: ReadonlySet<string>,
) =>
  Object.entries(GROUPS)
    .map(([group, all]) =>
      [
        group,
        ...[...names].filter((name) => !all.includes(name)).map((x) => `+${x}`),
        ...all
          .filter((name) => asked.has(name) && !names.has(name))
          .map((x) => `-${x}`),
      ].join(" "),
    )
    .reduce((a, b) => (b.length < a.length ? b : a));

/** The two that a file calls `_xlfn._xlws.SORT` and `_xlfn._xlws.FILTER`. */
const OF_SHEETS = new Set(["SORT", "FILTER"]);
const inFile = ({ name, isNewer }: Counted) =>
  `${OF_SHEETS.has(name) ? "_xlfn._xlws." : isNewer ? "_xlfn." : ""}${name}`;
/** Excel hands these over as names, and all others with a prefix. */
const AS_NAMES = new Set(
  "TRUE FALSE LOG10 LET LAMBDA ECMA.CEILING ISO.CEILING NETWORKDAYS.INTL WORKDAY.INTL".split(
    " ",
  ),
);
const handedOver = ({ name }: Counted) =>
  AS_NAMES.has(name) ? name : `_xleta.${name}`;

const some = (count: number) => Array(count).fill("A1:A9").join(",");
/** The arguments, or nothing when the function can't have so many. These two make a name of their own. */
function argumentsOf(
  { name, least, most }: Counted,
  which: string,
  isVariable: boolean,
): string | undefined {
  const own = isVariable ? "_xlpm.x" : "x";
  if (name === "LET" || name === "LAMBDA")
    return which === "~"
      ? name === "LET"
        ? `${own},1,${own}`
        : `${own},${own}`
      : undefined;
  if (which === "~-") return least > 1 ? some(least - 1) : undefined;
  if (which === "~+") return most < 20 ? some(most + 1) : undefined;
  return some(least);
}
/** The package spells these as Excel does: `LOG10` is a cell there, and `Sum` a column. */
const SPELLED: Readonly<Record<string, string>> = {
  "Jan:Feb!LOG10": "'Jan:Feb'!LOG10",
  "Jan:Feb!LOG10+1": "'Jan:Feb'!LOG10+1",
  "LOG10.Price": '_FV(LOG10,"Price")',
  "Orders[SUM]": "Orders[Sum]",
};
/** `[Prices.xlsx]` is the first workbook that the test workbook has a link to. */
const LINK = "[Prices.xlsx]";

/** One function in one place, typed and in a file, or nothing when it can't have these arguments. */
function put(
  place: string,
  one: Counted,
  name: string,
  isTyped: boolean,
): string | undefined {
  const which = /~[-+]?(?=[,)])/.exec(place)?.[0] ?? "~";
  // Behind a sheet, `LET` is a name that nobody knows, and makes no variable.
  const all = argumentsOf(one, which, !isTyped && place.includes("_F"));
  if (all === undefined) return undefined;
  const text = place
    .replaceAll(/_F(?!V\()/g, () => name)
    .replaceAll("_B", () => one.name)
    .replaceAll("_H", () => handedOver(one))
    .replaceAll(which, () => all);
  if (isTyped) return text;
  const stored = text.replaceAll(LINK, "[1]");
  return SPELLED[stored] ?? stored;
}

export interface Placed {
  readonly place: Place;
  readonly name: string;
  readonly isPrefixed: boolean;
  readonly typed: string;
  readonly stored: string;
  readonly isLost: boolean;
}
/** Every formula, those with `_xlfn.` before the function too. */
export const placed = (): ReadonlyArray<Placed> =>
  PLACES.flatMap((place) =>
    [false, true].flatMap((isPrefixed) => {
      if (isPrefixed && !place.typed.includes("_F")) return [];
      const lost = namesIn(
        (isPrefixed ? place.lostPrefixed : undefined) ?? place.lost,
      );
      const form =
        (isPrefixed ? place.prefixed : undefined) ??
        place.stored ??
        place.typed;
      return ALL.flatMap((one) => {
        const typed = put(
          place.typed,
          one,
          `${isPrefixed ? "_xlfn." : ""}${one.name}`,
          true,
        );
        const stored = put(form, one, inFile(one), false);
        return typed === undefined || stored === undefined
          ? []
          : [
              {
                place,
                name: one.name,
                isPrefixed,
                typed,
                stored,
                isLost: lost.has(one.name),
              },
            ];
      });
    }),
  );

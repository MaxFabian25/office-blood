/** Finds what takes four times as long when there is twice as much of it. */

export interface Measured {
  readonly milliseconds: number;
  /** Why the file was refused, or nothing. */
  readonly refused: string;
}

/** What is measured, and which refusals are fine. */
export interface Measuring {
  readonly measure: (times: number) => Promise<Measured>;
  /** Whether more of these can't be asked for, because a file can have only one, for example. */
  readonly isRefused: (refused: string) => boolean;
  /** Whether half as many may pass. */
  readonly isLimit: (refused: string) => boolean;
  readonly note: (line: string) => void;
  /** What takes less isn't measured again. */
  readonly few: number;
}

const FEWEST = 1000;
/** Enough for `few` with 16,000 of a thing. The workbook as it is takes 2 ms. */
export const FEW_MILLISECONDS = 60;
/**
 * Four times as many take about four times as long, and sixteen times when the time grows with the square. Half as many would say less:
 * one core of a processor can be three times as slow as another one, and a busy computer uses all of them.
 */
const GROWTH = 7;
/** What takes this long and still grows too fast is a mistake. The time alone says nothing, for the same reason. */
const MANY_MILLISECONDS = 4000;
/** Other programs only ever make a measurement longer, so the shortest one of these counts. */
export const MEASUREMENTS = 3;

/**
 * What is wrong with this list, or nothing. `first` is what the file with `most` of them took. When a quarter of them take less than a
 * seventh of the time, twice as many follow, until the limits refuse the file or it takes seconds, which is the mistake.
 */
export async function wrongWith(
  { measure, isRefused, isLimit, note, few }: Measuring,
  most: number,
  first: Measured,
): Promise<string> {
  const show = (times: number, cost: Measured) => {
    note(
      `${String(times)} take ${String(cost.milliseconds)} ms ${cost.refused}`,
    );
  };
  const again = async (times: number): Promise<Measured> => {
    const cost = await measure(times);
    show(times, cost);
    return cost;
  };
  /** The shortest of all measurements, but no more of them once it is short enough. */
  const shortest = async (times: number, known: Measured, enough: number) => {
    let best = known;
    for (let i = 1; i < MEASUREMENTS && best.milliseconds > enough; i += 1) {
      const cost = await again(times);
      if (cost.milliseconds < best.milliseconds) best = cost;
    }
    return best;
  };
  let [times, last] = [most, first];
  let quarter = first;
  /** Whether so many take much more than four times as long as a quarter of them. */
  const isTooMuch = async () => {
    last = await shortest(times, last, MANY_MILLISECONDS);
    quarter = await again(times / 4);
    quarter = await shortest(times / 4, quarter, last.milliseconds / GROWTH);
    last = await shortest(times, last, GROWTH * quarter.milliseconds);
    return last.milliseconds >= GROWTH * quarter.milliseconds;
  };
  const mistake = () =>
    `${String(times)} take ${String(last.milliseconds)} ms, and a quarter of them ${String(quarter.milliseconds)} ms ${last.refused}`.trim();
  if (last.refused !== "" || last.milliseconds > few) show(times, last);
  while (last.refused !== "") {
    if (last.milliseconds > MANY_MILLISECONDS && (await isTooMuch()))
      return mistake();
    if (isRefused(last.refused)) return "";
    if (!isLimit(last.refused) || times / 2 < FEWEST)
      return `${String(times)} are refused, so nothing is measured: ${last.refused}`;
    times /= 2;
    last = await again(times);
  }
  if (last.milliseconds <= few) return "";
  while (await isTooMuch()) {
    if (last.milliseconds > MANY_MILLISECONDS) return mistake();
    if (last.refused !== "") break;
    times *= 2;
    last = await again(times);
  }
  // Twice as many can be more than the limits allow.
  return last.refused === "" || isLimit(last.refused)
    ? ""
    : `${String(times)}: ${last.refused}`;
}

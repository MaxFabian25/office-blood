/**
 * How large the slow tests are, and how many programs they start at once. A pull request looks at smaller decks and allows them less, and
 * `bun run test:full` at the full ones, which the daily run does.
 */
import { availableParallelism } from "node:os";

export const FULL = process.env["FULL"] === "1";

/** Two on a computer with few processors, and at most four, because a computer may have other work to do. */
export const PROGRAMS = Math.min(
  4,
  Math.max(2, Math.floor(availableParallelism() / 3)),
);

/** Does something with each of them, with as many at once as there may be programs. The answers have the order of `all`. */
export async function sideBySide<A, B>(
  all: ReadonlyArray<A>,
  work: (one: A, place: number) => Promise<B>,
): Promise<ReadonlyArray<B>> {
  const out: Array<B> = [];
  const waiting = all.entries();
  const worker = async () => {
    for (const [i, one] of waiting) out[i] = await work(one, i);
  };
  await Promise.all(Array.from({ length: PROGRAMS }, worker));
  return out;
}

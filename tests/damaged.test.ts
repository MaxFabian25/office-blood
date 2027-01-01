/** Public files that are damaged at random, the same way in every run. Each one ends in an answer or a refusal. */
import { afterAll, beforeAll, expect, test } from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { publicFiles } from "../scripts/files.ts";
import { ask } from "./checks.ts";
import { dice } from "./dice.ts";
import { plainName } from "./zip.ts";

const COUNT = 2500;
const LARGEST = 20_000;

let root = "";
beforeAll(() => {
  root = fs.mkdtempSync(path.join(tmpdir(), "office-blood-"));
});
afterAll(() => {
  fs.rmSync(root, { recursive: true, force: true });
});

function damage(whole: Buffer, roll: (below: number) => number): Buffer {
  let out = Buffer.from(whole);
  for (let n = 1 + roll(3); n > 0; n--) {
    const at = roll(out.length);
    const to = Math.min(at + roll(300), out.length);
    const kind = roll(8);
    if (kind < 3) out[at] = roll(256);
    else if (kind === 3) out.fill(0xff, at, Math.min(at + 4, out.length));
    else if (kind === 4) out = out.subarray(0, at);
    else if (kind === 5)
      out = Buffer.concat([out.subarray(0, at), out.subarray(to)]);
    else if (kind === 6)
      out = Buffer.concat([out.subarray(0, to), out.subarray(at)]);
    else {
      // The end of the file holds the directory, where every number counts.
      const near = Math.max(0, out.length - 1 - roll(600));
      out[near] = [0, 1, 0x7f, 0xff][roll(4)] ?? 0;
    }
    if (out.length === 0) return out;
  }
  return out;
}

test("2,500 damaged files end in an answer or a refusal", async () => {
  const roll = dice(24);
  const small = publicFiles().filter((f) => fs.statSync(f).size <= LARGEST);
  const files = Array.from({ length: COUNT }, (_, i) => {
    const file = path.join(root, `damaged-${String(i)}`);
    const whole = fs.readFileSync(small[roll(small.length)] ?? "");
    fs.writeFileSync(file, damage(whole, roll));
    return file;
  });
  // Each of these fails when the program stops before the last file.
  const [ours, theirs] = await Promise.all([ask.parts(files), ask.zip(files)]);
  const [same] = await Promise.all([ask.same(files), ask.xml(files)]);
  await Promise.all([ask.relations(files), ask.change(files, root)]);
  // The Excel package, on the same files.
  await Promise.all([ask.book(files, root), ask.edited(files, root)]);
  let read = 0;
  for (const [i, mine] of ours.entries()) {
    const opens = same[i]?.refused === "";
    expect([mine.file, same[i]?.same]).toEqual([mine.file, opens]);
    if (mine.refused !== "") {
      expect(mine.refused).toMatch(/^Why\.\w+: .{20,}\.$/s);
      continue;
    }
    read += 1;
    const other = theirs[i];
    if (other?.refused !== "") continue;
    const key = (part: { name: string; crc: number }) =>
      `${plainName(part.name)} ${String(part.crc)}`;
    expect([mine.file, ...mine.parts.map(key)]).toEqual([
      mine.file,
      ...other.parts
        .filter(
          ({ name }) =>
            !name.endsWith("/") && plainName(name) !== "[content_types].xml",
        )
        .map(key),
    ]);
  }
  expect(read).toBeGreaterThan(50);
  expect(read).toBeLessThan(COUNT / 2);
}, 180_000);

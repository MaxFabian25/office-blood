/** Whether a file is a whole picture, down to each of its lines. A program that only looks at its head misses half a picture. */
import { crc32, inflateSync } from "node:zlib";

const HEAD = Buffer.from("\x89PNG\r\n\x1a\n", "latin1");
/** How many numbers a point has in each kind of colour, and how many bits each of them may have. */
const KINDS = new Map([
  [0, { numbers: 1, bits: [1, 2, 4, 8, 16] }],
  [2, { numbers: 3, bits: [8, 16] }],
  [3, { numbers: 1, bits: [1, 2, 4, 8] }],
  [4, { numbers: 2, bits: [8, 16] }],
  [6, { numbers: 4, bits: [8, 16] }],
]);

/** What is wrong with a PNG that should have this size, or nothing. */
export async function pictureFault(
  file: Buffer,
  width: number,
  height: number,
): Promise<string | undefined> {
  const fault = formFault(file, width, height);
  if (fault !== undefined) return fault;
  try {
    // Only making another picture of it reads each point.
    await new Bun.Image(file).resize(1, 1).png().bytes();
    return undefined;
  } catch {
    return "It can't be shown";
  }
}

/** A decoder takes a file without its end, and one with a wrong checksum. So this looks at the form first. */
function formFault(
  file: Buffer,
  width: number,
  height: number,
): string | undefined {
  if (!file.subarray(0, 8).equals(HEAD)) return "It isn't a PNG";
  const chunks: Array<{ readonly kind: string; readonly data: Buffer }> = [];
  for (let at = 8; at < file.length;) {
    if (at + 12 > file.length) return "It stops too early";
    const end = at + 8 + file.readUInt32BE(at);
    if (end + 4 > file.length) return "It stops too early";
    if (crc32(file.subarray(at + 4, end)) !== file.readUInt32BE(end))
      return "It has a wrong checksum";
    chunks.push({
      kind: file.toString("latin1", at + 4, at + 8),
      data: file.subarray(at + 8, end),
    });
    at = end + 4;
  }
  const [head] = chunks;
  if (
    head?.kind !== "IHDR" ||
    head.data.length !== 13 ||
    chunks.findIndex(({ kind }) => kind === "IEND") !== chunks.length - 1
  )
    return "Its parts aren't in order";
  const size = [head.data.readUInt32BE(0), head.data.readUInt32BE(4)];
  if (size[0] !== width || size[1] !== height)
    return `It has ${size.join(" by ")} points in place of ${String(width)} by ${String(height)}`;
  const [bits = 0, colour = 0, packing, filter, interlace] =
    head.data.subarray(8);
  const kind = KINDS.get(colour);
  if (
    kind?.bits.includes(bits) !== true ||
    packing !== 0 ||
    filter !== 0 ||
    interlace !== 0
  )
    return "It has a form that this reader doesn't know";
  if (colour === 3 && !chunks.some((chunk) => chunk.kind === "PLTE"))
    return "It has no list of colours";
  const line = 1 + Math.ceil((width * kind.numbers * bits) / 8);
  let points: Buffer;
  try {
    points = inflateSync(
      Buffer.concat(
        chunks.filter((x) => x.kind === "IDAT").map(({ data }) => data),
      ),
      { maxOutputLength: line * height + 1 },
    );
  } catch {
    return "Its points can't be unpacked";
  }
  if (points.length !== line * height) return "It has too few or many points";
  for (let at = 0; at < points.length; at += line)
    if ((points[at] ?? 0) > 4) return "It has a line that nobody can read";
  return undefined;
}

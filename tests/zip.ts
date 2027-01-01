/**
 * A second reader and writer of ZIP archives, for the tests. It shares nothing with the package, so that both can't have
 * the same mistake. The writer can lie about everything.
 */
import { crc32, deflateRawSync, inflateRawSync } from "node:zlib";

export interface Entry {
  readonly name: string;
  /** From the start of its header to the next record or to the directory. */
  readonly record: Buffer;
  /** Its entry in the directory, without the four bytes that hold its place. */
  readonly entry: Buffer;
  readonly from: number;
  readonly bytes: () => Buffer;
}

/** The entries in the order of the directory. Only for archives below 4 GB that another reader took already. */
export function readZip(file: Buffer): ReadonlyArray<Entry> {
  // Some programs leave line ends, spaces or zeros behind the archive.
  let least = file.length;
  while (
    file.length - least < 21 &&
    [0, 10, 13, 32].includes(file[least - 1] ?? 1)
  )
    least--;
  let end = file.length - 22;
  for (; ; end--) {
    if (file.readUInt32LE(end) !== 0x06054b50) continue;
    const stop = end + 22 + file.readUInt16LE(end + 20);
    if (stop >= least && stop <= file.length) break;
  }
  let at = file.readUInt32LE(end + 16);
  let count = file.readUInt16LE(end + 10);
  if (at === 0xffffffff || count === 0xffff) {
    const end64 = Number(file.readBigUInt64LE(end - 12));
    at = Number(file.readBigUInt64LE(end64 + 48));
    count = Number(file.readBigUInt64LE(end64 + 32));
  }
  const directory = at;
  const found = Array.from({ length: count }, () => {
    const nameEnd = at + 46 + file.readUInt16LE(at + 28);
    const extraEnd = nameEnd + file.readUInt16LE(at + 30);
    const to = extraEnd + file.readUInt16LE(at + 32);
    const wide: Array<number> = [];
    for (let e = nameEnd; e + 4 <= extraEnd; e += 4 + file.readUInt16LE(e + 2))
      if (file.readUInt16LE(e) === 1)
        for (let v = e + 4; v + 8 <= e + 4 + file.readUInt16LE(e + 2); v += 8)
          wide.push(Number(file.readBigUInt64LE(v)));
    const field = (place: number) => {
      const value = file.readUInt32LE(place);
      return value === 0xffffffff ? (wide.shift() ?? value) : value;
    };
    const start = at;
    const size = field(at + 24);
    const packed = field(at + 20);
    const from = field(at + 42);
    at = to;
    return { start, nameEnd, to, size, packed, from };
  });
  const places = [...found.map(({ from }) => from), directory].toSorted(
    (a, b) => a - b,
  );
  return found.map(({ start, nameEnd, to, size, packed, from }) => ({
    name: file.toString("utf8", start + 46, nameEnd),
    record: file.subarray(from, places[places.lastIndexOf(from) + 1]),
    entry: Buffer.concat([
      file.subarray(start, start + 42),
      file.subarray(start + 46, to),
    ]),
    from,
    bytes: () => {
      const data =
        from + 30 + file.readUInt16LE(from + 26) + file.readUInt16LE(from + 28);
      const raw = file.subarray(data, data + packed);
      const out =
        file.readUInt16LE(start + 10) === 0
          ? raw
          : inflateRawSync(raw, { maxOutputLength: size + 1 });
      if (out.length !== size || crc32(out) !== file.readUInt32LE(start + 16))
        throw new Error(`${String(from)}: wrong size or checksum`);
      return out;
    },
  }));
}

/** A name as Office compares it. */
export const plainName = (name: string) =>
  name.replaceAll("\\", "/").replace(/^\//, "").toLowerCase();

export interface Part {
  readonly name: string;
  readonly data: string | Buffer;
  /** What the headers say instead of the truth. */
  readonly claims?: number;
  /** The packed bytes and the checksum, when `data` would be too long to pack each time. */
  readonly packed?: { readonly raw: Buffer; readonly crc: number };
  readonly size?: number;
}

const field = (bytes: 2 | 4 | 8, value: number) => {
  const out = Buffer.alloc(bytes);
  if (bytes === 8) out.writeBigUInt64LE(BigInt(value));
  else out.writeUIntLE(value, 0, bytes);
  return out;
};

export function writeZip(parts: ReadonlyArray<Part>): Buffer {
  const records: Array<Buffer> = [];
  const directory: Array<Buffer> = [];
  let at = 0;
  for (const part of parts) {
    const data = Buffer.from(part.data);
    const raw = part.packed?.raw ?? deflateRawSync(data);
    const size = part.claims ?? part.size ?? data.length;
    const name = Buffer.from(part.name);
    const shared = Buffer.concat([
      field(2, 20),
      field(2, 0x0800),
      field(2, 8),
      field(4, 0x21_0000),
      field(4, part.packed?.crc ?? crc32(data)),
      field(4, raw.length),
      field(4, size),
      field(2, name.length),
      field(2, 0),
    ]);
    records.push(field(4, 0x04034b50), shared, name, raw);
    directory.push(
      field(4, 0x02014b50),
      field(2, 20),
      shared,
      Buffer.alloc(10),
      field(4, at),
      name,
    );
    at += 4 + shared.length + name.length + raw.length;
  }
  const list = Buffer.concat(directory);
  const wide = parts.length > 0xfffe;
  const end64 = Buffer.concat([
    field(4, 0x06064b50),
    field(8, 44),
    field(4, 0x2d_002d),
    field(8, 0),
    field(8, parts.length),
    field(8, parts.length),
    field(8, list.length),
    field(8, at),
    field(4, 0x07064b50),
    field(4, 0),
    field(8, at + list.length),
    field(4, 1),
  ]);
  const count = field(2, wide ? 0xffff : parts.length);
  return Buffer.concat([
    ...records,
    list,
    ...(wide ? [end64] : []),
    field(4, 0x06054b50),
    field(4, 0),
    count,
    count,
    field(4, list.length),
    field(4, wide ? 0xffffffff : at),
    field(2, 0),
  ]);
}

// Single-disk ZIP32 packages. Parts never become filesystem paths.
import { deflateSync, inflateSync } from './_deps.js';
import { finish, SLICE_BYTES, type Job } from './_job.ts';
import { decode, encode, parse } from './_xml.ts';

const MAX_ZIP = 10 << 20;
const MAX_EXPANDED = 16 << 20;
// The relationship and content type lists of a real file are a few KiB; they are parsed in full to look for macros.
const MAX_METADATA = 8 << 20;
const MAX_PARTS = 1024;
const LARGE_PART = 512 << 10;
const LOCAL = 0x04034b50, CENTRAL = 0x02014b50, END = 0x06054b50;

export function check(ok: boolean): asserts ok {
  if (!ok) throw Error('This is not a readable Office file, or it is damaged. Open it in Excel, Word or PowerPoint to check it, or ask for the file again.');
}

// Excel, Word and PowerPoint store a password-protected file in this container, as they do an old .xls, .doc or .ppt.
const OLE_HEADER = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

function limit(total: number) {
  if (total > MAX_EXPANDED) throw Error('This file expands beyond 16 MiB. Try a smaller copy.');
}

// Four tables for the checksum, which takes four bytes per step.
const crcTables = [Uint32Array.from({ length: 256 }, (_, i) => {
  for (let n = 0; n < 8; n++) i = (i >>> 1) ^ (i & 1 ? 0xedb88320 : 0);
  return i;
})];
for (let k = 1; k < 4; k++) crcTables.push(Uint32Array.from(crcTables[k - 1], v => (v >>> 8) ^ crcTables[0][v & 255]));
const [crc0, crc1, crc2, crc3] = crcTables;

function checksum(data: Uint8Array) {
  let crc = -1, i = 0;
  for (const end = data.length - 3; i < end; i += 4) {
    crc ^= data[i] | (data[i + 1] << 8) | (data[i + 2] << 16) | (data[i + 3] << 24);
    crc = crc3[crc & 255] ^ crc2[(crc >>> 8) & 255] ^ crc1[(crc >>> 16) & 255] ^ crc0[crc >>> 24];
  }
  for (; i < data.length; i++) crc = (crc >>> 8) ^ crc0[(crc ^ data[i]) & 255];
  return ~crc >>> 0;
}

function macro(): never {
  throw Error('Macro-enabled files are not supported. Save a macro-free copy first.');
}

function validateName(name: string, seen: Set<string>) {
  check(name.length <= 1024 && !/[%:\\?#\x00-\x1f]/.test(name));
  const key = name.replace(/\/$/, '').normalize('NFC').toLowerCase();
  check(!seen.has(key) && key.split('/').every(segment => !!segment && !/[. ]$/.test(segment)));
  if (/(^|\/)(vba[^/]*|macrosheets|activex)(\/|$)/.test(key)) macro();
  seen.add(key);
}

function validateMetadata(name: string, data: Uint8Array) {
  if (!/^(?:\[content_types\]\.xml|.*\.rels)$/i.test(name)) return;
  check(data.length <= MAX_METADATA);
  parse(decode(data), {
    open(_, attrs) {
      if (/macroenabled|vbaproject|vbadata|macrosheet|activex/i.test(`${attrs.ContentType} ${attrs.Type}`)) macro();
    },
  });
}

export const unpack = (bytes: Uint8Array): Map<string, Uint8Array> => finish(unpackSteps(bytes));

// Both as jobs that yield after each part (see _job.ts).
export function* unpackSteps(bytes: Uint8Array): Job<Map<string, Uint8Array>> {
  if (bytes.length > MAX_ZIP) throw Error('Choose an Office file up to 10 MiB.');
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  if (OLE_HEADER.every((byte, i) => bytes[i] === byte)) {
    throw Error('This file is password-protected, or it is an old-format file renamed. Open it in Excel, Word or PowerPoint, remove the password or save it as .xlsx, .docx or .pptx, and choose the new copy.');
  }
  let end = bytes.length - 22, sawEnd = false;
  const earliest = Math.max(0, end - 65535);
  for (; end >= earliest; end--) {
    if (u32(end) !== END) continue;
    sawEnd = true;
    if (end + 22 + u16(end + 20) === bytes.length) break;
  }
  // A ZIP with no end record at all lost its tail.
  if (!sawEnd && bytes.length >= 4 && u32(0) === LOCAL) {
    throw Error('This file is incomplete: it looks cut off, for example by an interrupted download or copy. Ask for the file again.');
  }
  check(end >= earliest && u32(end + 4) === 0);
  const count = u16(end + 10), directory = u32(end + 16);
  check(count > 0 && count <= MAX_PARTS && u16(end + 8) === count && directory + u32(end + 12) === end);

  // Validate both sets of headers, part names, ranges and total allocation before inflating anything.
  const seen = new Set<string>();
  const entries = [];
  let total = 0, p = directory;
  for (let i = 0; i < count; i++) {
    check(p + 46 <= end && u32(p) === CENTRAL && u16(p + 34) === 0);
    const flags = u16(p + 8), method = u16(p + 10), crc = u32(p + 16);
    const length = u32(p + 20), size = u32(p + 24), nameLength = u16(p + 28), local = u32(p + 42);
    check((flags & ~0x080e) === 0 && (method === 0 ? length === size : method === 8 && length > 0));
    limit(total += size);
    const next = p + 46 + nameLength + u16(p + 30) + u16(p + 32);
    check(next <= end && nameLength <= 4096 && local + 30 <= directory && u32(local) === LOCAL);
    check(u16(local + 6) === flags && u16(local + 8) === method && u16(local + 26) === nameLength);
    const start = local + 30 + nameLength + u16(local + 28);
    let stop = start + length;
    check(stop <= directory);
    const filename = bytes.subarray(p + 46, p + 46 + nameLength);
    check(filename.every((byte, j) => bytes[local + 30 + j] === byte));
    const name = decode(filename);
    validateName(name, seen);
    check(!name.endsWith('/') || size === 0);
    let fields = local + 14;
    if (flags & 8) {
      check(stop + 12 <= directory);
      fields = stop + (u32(stop) === 0x08074b50 ? 4 : 0);
      stop = fields + 12;
      check(stop <= directory);
    }
    check(u32(fields) === crc && u32(fields + 4) === length && u32(fields + 8) === size);
    entries.push({ name, local, start, stop, method, length, size, crc });
    p = next;
  }
  check(p === end);
  entries.sort((a, b) => a.local - b.local);
  for (let i = 0; i < entries.length; i++) check(entries[i].local === (i ? entries[i - 1].stop : 0));
  check(entries[count - 1].stop === directory);

  const parts = new Map<string, Uint8Array>();
  let pending = 0;
  for (const { name, start, length, method, size, crc } of entries) {
    const payload = bytes.subarray(start, start + length);
    let data = payload;
    if (method === 8) {
      try {
        // One extra byte distinguishes overflow from an exact fit.
        data = inflateSync(payload, { out: new Uint8Array(size + 1) });
      } catch {
        throw Error('Damaged compressed Office data. Save a new copy and try again.');
      }
    }
    check(data.length === size && checksum(data) === crc);
    validateMetadata(name, data);
    parts.set(name, data);
    if ((pending += size) >= SLICE_BYTES) { pending = 0; yield; }
  }
  return parts;
}

export const pack = (parts: Map<string, Uint8Array>): Uint8Array => finish(packSteps(parts));

export function* packSteps(parts: Map<string, Uint8Array>): Job<Uint8Array> {
  check(parts.size > 0 && parts.size <= MAX_PARTS);
  const seen = new Set<string>();
  let total = 0;
  for (const [name, data] of parts) {
    validateName(name, seen);
    check(!name.endsWith('/') || data.length === 0);
    limit(total += data.length);
  }
  const blocks: Uint8Array[] = [], directory: Uint8Array[] = [];
  let offset = 0, centralSize = 0, pending = 0;
  for (const [name, data] of parts) {
    validateMetadata(name, data);
    const filename = encode(name);
    // A large part (a worksheet of thousands of rows) takes twice as long at level 6 for about 10% less size.
    const compressed = deflateSync(data, { level: data.length > LARGE_PART ? 3 : 6 });
    const payload = compressed.length < data.length ? compressed : data;
    const header = new Uint8Array(30), central = new Uint8Array(46);
    const local = new DataView(header.buffer), record = new DataView(central.buffer);
    local.setUint32(0, LOCAL, true);
    local.setUint16(4, 20, true);
    local.setUint16(6, 0x800, true); // UTF-8
    local.setUint16(8, payload === data ? 0 : 8, true);
    local.setUint16(12, 33, true); // 1980-01-01, earliest DOS date
    local.setUint32(14, checksum(data), true);
    local.setUint32(18, payload.length, true);
    local.setUint32(22, data.length, true);
    local.setUint16(26, filename.length, true);
    record.setUint32(0, CENTRAL, true);
    record.setUint16(4, 20, true);
    central.set(header.subarray(4), 6);
    record.setUint32(42, offset, true);
    blocks.push(header, filename, payload);
    directory.push(central, filename);
    centralSize += central.length + filename.length;
    offset += header.length + filename.length + payload.length;
    if (offset + centralSize + 22 > MAX_ZIP) throw Error('The output exceeds 10 MiB. Try fewer rows or a smaller template.');
    if ((pending += data.length) >= SLICE_BYTES) { pending = 0; yield; }
  }
  const bytes = new Uint8Array(offset + centralSize + 22);
  let p = 0;
  for (const block of blocks.concat(directory)) {
    bytes.set(block, p);
    p += block.length;
  }
  const end = new DataView(bytes.buffer, p);
  end.setUint32(0, END, true);
  end.setUint16(8, parts.size, true);
  end.setUint16(10, parts.size, true);
  end.setUint32(12, centralSize, true);
  end.setUint32(16, offset, true);
  return bytes;
}

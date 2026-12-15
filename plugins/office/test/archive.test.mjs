import assert from 'node:assert/strict';
import test from 'node:test';
import { crc32, deflateRawSync, inflateRawSync } from 'node:zlib';
import { pack, unpack } from '../dev.openagentd/_archive.ts';
import { deflateSync, inflateSync } from '../dev.openagentd/_deps.js';

// Independent one-part ZIP, including streaming writers that use a data descriptor.
function archive(name, data, { method = 8, descriptor = false, size = data.length } = {}) {
  const payload = method === 8 ? deflateRawSync(data) : data;
  const local = Buffer.alloc(30);
  const central = Buffer.alloc(46);
  const end = Buffer.alloc(22);
  const fields = Buffer.alloc(12);
  fields.writeUInt32LE(crc32(data), 0);
  fields.writeUInt32LE(payload.length, 4);
  fields.writeUInt32LE(size, 8);
  local.writeUInt32LE(0x04034b50);
  local[4] = 20;
  local[6] = descriptor ? 8 : 0;
  local[8] = method;
  if (!descriptor) fields.copy(local, 14);
  local.writeUInt16LE(Buffer.byteLength(name), 26);
  central.writeUInt32LE(0x02014b50);
  local.copy(central, 6, 4, 30);
  fields.copy(central, 16);
  const filename = Buffer.from(name);
  const body = Buffer.concat([local, filename, payload, ...(descriptor ? [fields] : [])]);
  end.writeUInt32LE(0x06054b50);
  end[8] = end[10] = 1;
  end.writeUInt32LE(central.length + filename.length, 12);
  end.writeUInt32LE(body.length, 16);
  return Buffer.concat([body, central, filename, end]);
}

test('read stored, deflated and streamed parts; preserve text and binary bytes', () => {
  const data = Buffer.from('Quotation'.repeat(100));
  for (const options of [{ method: 0 }, {}, { descriptor: true }]) {
    const bytes = archive('word/price.xml', data, options);
    assert.deepEqual([...unpack(bytes).get('word/price.xml')], [...data]);
  }
  const parts = new Map([['word/price.xml', Uint8Array.from(data)], ['word/image.png', Uint8Array.of(255, 0, 128)]]);
  const zip = pack(parts);
  assert.deepEqual(unpack(zip), parts);
  const view = Buffer.from(zip);
  assert.equal(view.readUInt32LE(14), crc32(data));
  const start = 30 + view.readUInt16LE(26);
  assert.deepEqual(inflateRawSync(view.subarray(start, start + view.readUInt32LE(18))), data);
});

test('damaged, encrypted, ambiguous and macro-enabled packages are refused', () => {
  const data = Buffer.from('test');
  for (const name of ['../a', 'd/../a', '/a', 'C:/a', 'a\\b', '%2e%2e/a', 'a\x00b', 'xl/VbaProject.bin', 'xl/macrosheets/sheet1.xml']) {
    assert.throws(() => unpack(archive(name, data)));
    assert.throws(() => pack(new Map([[name, data]])));
  }
  assert.throws(() => unpack(archive('[Content_Types].xml', Buffer.from('<Types><Default ContentType="application/vnd.ms-word.document.macroEnabled.main+xml"/></Types>'))));
  assert.throws(() => pack(new Map([['a', data], ['A', data]])));
  const twins = Buffer.from(pack(new Map([['a', data], ['b', data]])));
  twins[twins.readUInt32LE(twins.length - 6) + 46] = twins[30] = 98;
  assert.throws(() => unpack(twins));
  const zip = archive('a', data, { method: 0 });
  for (const offset of [0, 6, 8, 30, 31, zip.length - 22, zip.length - 6]) {
    const broken = Buffer.from(zip);
    broken[offset] ^= 1;
    assert.throws(() => unpack(broken));
  }
  assert.throws(() => unpack(zip.subarray(0, -1)));
  assert.throws(() => unpack(archive('a', data, { method: 9 })));
});

test('stop expansion even when the size in both ZIP headers is forged', () => {
  const data = Buffer.alloc(1024 * 1024);
  assert.throws(() => unpack(archive('a', data, { size: 1 })));
  assert.throws(() => inflateSync(deflateRawSync(data), { out: new Uint8Array(2) }), /expansion/);
  assert.throws(() => unpack(archive('a', data, { size: 0xffffffff })), /large|limit|MiB/);
  assert.throws(() => unpack(new Uint8Array(10 * 1024 * 1024 + 1)), /10 MiB/);
  assert.throws(() => pack(new Map(Array.from({ length: 17 }, (_, i) => [String(i), data]))), /16 MiB/);
});

function split(zip) {
  const end = zip.length - 22;
  const directory = zip.readUInt32LE(end + 16);
  return { body: zip.subarray(0, directory), central: zip.subarray(directory, end) };
}

function assemble(body, central, count) {
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50);
  end.writeUInt16LE(count, 8);
  end.writeUInt16LE(count, 10);
  end.writeUInt32LE(central.length, 12);
  end.writeUInt32LE(body.length, 16);
  return Buffer.concat([body, central, end]);
}

test('refuses an entry whose local header sits inside another entry\'s stored data', () => {
  const inner = split(archive('b', Buffer.from('hidden'), { method: 0 }));
  // Entry "a" stores the complete bytes of entry "b" as its own data.
  const outer = split(archive('a', inner.body, { method: 0 }));
  const central = Buffer.from(inner.central);
  central.writeUInt32LE(30 + 1, 42); // entry "b" starts right after the header of "a"
  const zip = assemble(outer.body, Buffer.concat([outer.central, central]), 2);
  assert.throws(() => unpack(zip));
  // The same two entries laid out one after the other are accepted.
  const second = Buffer.from(inner.central);
  second.writeUInt32LE(outer.body.length, 42);
  const fine = assemble(Buffer.concat([outer.body, inner.body]), Buffer.concat([outer.central, second]), 2);
  assert.equal(unpack(fine).size, 2);
});

test('refuses a local header that disagrees with the central directory', () => {
  const zip = archive('a', Buffer.from('test'), { method: 0 });
  assert.equal(unpack(zip).size, 1);
  // flags, method, crc, compressed size, uncompressed size, name length
  for (const [offset, value] of [[6, 2], [8, 8], [14, 1], [18, 1], [22, 1], [26, 2]]) {
    const broken = Buffer.from(zip);
    broken[offset] ^= value;
    assert.throws(() => unpack(broken), undefined, `local header byte ${offset}`);
  }
});

test('refuses unaccounted bytes between the last entry and the central directory', () => {
  const { body, central } = split(archive('a', Buffer.from('test'), { method: 0 }));
  assert.equal(unpack(assemble(body, central, 1)).size, 1);
  assert.throws(() => unpack(assemble(Buffer.concat([body, Buffer.from('gap')]), central, 1)));
});

test('writes parts compressed well, not just fast: repeated words shrink below a fast deflate', () => {
  let seed = 1;
  const pick = n => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % n;
  const words = Array.from({ length: 300 }, (_, i) => 'w' + (i * 2654435761 % 100000).toString(36));
  let text = '';
  while (text.length < 200_000) text += words[pick(300)] + (pick(3) ? ' ' : '\n');
  const data = Buffer.from(text.slice(0, 200_000));
  const packed = pack(new Map([['a.xml', data]]));
  assert.ok(packed.length < deflateSync(data, { level: 1 }).length / 2, `${packed.length} bytes`);
  assert.deepEqual(Buffer.from(unpack(packed).get('a.xml')), data);
});

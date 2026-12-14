// Long work is written as jobs that yield, so the plugin runtime (which interrupts JavaScript that runs 5 s without
// yielding) gets control back. These tests count the yields; they never read a clock.
import assert from 'node:assert/strict'
import { test } from 'node:test'
import { crc32 } from 'node:zlib'
import { packSteps, unpack, unpackSteps } from '../dev.openagentd/_archive.ts'
import { everyMs, finish, finishLater } from '../dev.openagentd/_job.ts'
import { readRows, readRowsSteps, writeXlsx, writeXlsxSteps } from '../dev.openagentd/_sheet.ts'
import { decode, encode, parse, parseSteps } from '../dev.openagentd/_xml.ts'

// Runs a job to the end and returns its result and the number of times it yielded.
function drive(job) {
  let steps = 0
  for (let step = job.next(); ; step = job.next(), steps++) if (step.done) return { value: step.value, steps }
}

// 5,000 rows of 6 cells: text, numbers and a formula in each row.
const rows = [['Code', 'Qty', 'Price', 'Amount', 'Note', 'Total']]
for (let i = 2; i <= 5000; i++) rows.push([`C-${i}`, i % 7, 1000 + i, { formula: `B${i}*C${i}` }, `line ${i}`, { formula: `D${i}+1` }])
const sheets = [{ name: 'Data', rows, formats: ['text', 'integer', 'money', 'money'] }]

test('writeXlsx is its job run to the end, which yields every few thousand cells and between parts', () => {
  const { value, steps } = drive(writeXlsxSteps(sheets))
  assert.deepEqual(value, writeXlsx(sheets))
  // 30,000 cells: 3 yields while reading them, 3 while writing the sheet XML, and a few between parts.
  assert.ok(steps >= 8, `only ${steps} yields`)
})

test('readRows is its job run to the end, which yields while it expands and parses the sheet', () => {
  const bytes = writeXlsx(sheets)
  const { value, steps } = drive(readRowsSteps(bytes, 'xlsx'))
  assert.deepEqual(value, readRows(bytes, 'xlsx'))
  assert.equal(value.length, 5000)
  assert.ok(steps >= 5, `only ${steps} yields`) // about 1 MB of worksheet XML, 256 KiB at a time
})

test('pack and unpack yield after every 256 KiB of a part', () => {
  const parts = new Map([['a.xml', encode('<a>' + 'x'.repeat(300_000) + '</a>')], ['b.xml', encode('<b>' + 'y'.repeat(300_000) + '</b>')], ['c.xml', encode('<c/>')]])
  const packed = drive(packSteps(parts))
  assert.equal(packed.steps, 2)
  const unpacked = drive(unpackSteps(packed.value))
  assert.equal(unpacked.steps, 2)
  assert.deepEqual([...unpacked.value.keys()], ['a.xml', 'b.xml', 'c.xml'])
  assert.deepEqual(unpack(packed.value), unpacked.value)
})

test('a part over 512 KiB packs and unpacks to the same bytes and checksum', () => {
  const big = encode('<r>' + Array.from({ length: 60_000 }, (_, i) => `<c r="A${i}"><v>${i * 7919 % 1000}</v></c>`).join('') + '</r>')
  assert.ok(big.length > 512 * 1024)
  const out = unpack(drive(packSteps(new Map([['big.xml', big]]))).value)
  assert.deepEqual(out.get('big.xml'), big)
  assert.equal(crc32(out.get('big.xml')), crc32(big))
})

test('parsing a document slice by slice gives the same events as parsing it whole, even when a slice splits a character', () => {
  const xml = '<?xml version="1.0"?><root a="1 &amp; 2"><p>héllo 😀 wörld &lt;3</p><![CDATA[😀 <raw>]]><q b="é😀"/><p>last</p></root>'
  const events = parser => {
    const log = []
    parser(xml, {
      open: (name, attrs, end) => log.push(['open', name, attrs, end]),
      text: value => log.push(['text', value]),
      close: (name, end) => log.push(['close', name, end]),
    })
    return log.map(entry => JSON.stringify(entry))
  }
  const whole = events(parse)
  // Text events may be cut at a slice, so compare the tags, and the text once it is joined.
  const tags = list => list.filter(item => !item.startsWith('["text"'))
  const joined = list => list.filter(item => item.startsWith('["text"')).map(item => JSON.parse(item)[1]).join('')
  for (const size of [1, 2, 3, 7, 50]) {
    const sliced = events((text, handlers) => drive(parseSteps(text, handlers, size)))
    assert.deepEqual(tags(sliced), tags(whole), `slice ${size}`)
    assert.equal(joined(sliced), joined(whole), `slice ${size}`)
  }
  assert.ok(drive(parseSteps(xml, {}, 10)).steps >= 10)
})

test('an empty document is still an error when parsed in slices', () => {
  assert.throws(() => finish(parseSteps('', {}, 4)), /Damaged Office XML/)
  assert.throws(() => parse('', {}), /Damaged Office XML/)
})

test('encode and decode agree on text of every width, around the slice size of decode', () => {
  for (const unit of ['a', 'é', '€', '😀']) {
    for (const length of [0, 1, 8191, 8192, 8193, 20_000]) {
      const text = unit.repeat(length)
      const bytes = encode(text)
      assert.deepEqual(Buffer.from(bytes), Buffer.from(text, 'utf8'))
      assert.equal(decode(bytes), text)
    }
  }
  assert.equal(decode(encode('a' + '😀'.repeat(8191))), 'a' + '😀'.repeat(8191)) // a pair straddling a slice
})

test('encode and decode still refuse lone surrogates and malformed UTF-8', () => {
  for (const text of ['\ud800', 'a\udc00', '\ud800a', '\udc00\ud800']) assert.throws(() => encode(text), /Invalid Unicode/)
  for (const bytes of [[0x80], [0xc0, 0x80], [0xe0, 0x80, 0x80], [0xed, 0xa0, 0x80], [0xf4, 0x90, 0x80, 0x80], [0xc3], [0xc3, 0x28]]) {
    assert.throws(() => decode(Uint8Array.from(bytes)), /not valid UTF-8/)
  }
})

test('finishLater waits for pause between steps, and passes on an error', async () => {
  const log = []
  const job = (function* () { log.push('a'); yield; log.push('b'); yield; log.push('c'); return 7 })()
  assert.equal(await finishLater(job, async () => { log.push('pause') }), 7)
  assert.deepEqual(log, ['a', 'pause', 'b', 'pause', 'c'])
  await assert.rejects(finishLater((function* () { yield; throw Error('boom') })(), async () => {}), /boom/)
})

test('the checksum of a part is the CRC-32 of its bytes, whatever its length', () => {
  let seed = 7
  const bytes = length => Uint8Array.from({ length }, () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) >> 16 & 255)
  for (const length of [...Array.from({ length: 40 }, (_, i) => i), 255, 256, 1001, 65_537]) {
    const data = bytes(length)
    const zip = Buffer.from(finish(packSteps(new Map([['p.bin', data]]))))
    assert.equal(zip.readUInt32LE(14), crc32(data), `${length} bytes`)
  }
})

test('everyMs lets a pause through only when its interval has passed, counting from the last one', async () => {
  let clock = 0, pauses = 0
  const pause = everyMs(async () => { pauses++ }, 500, () => clock)
  for (const [at, expected] of [[100, 0], [499, 0], [500, 1], [900, 1], [1000, 2], [1001, 2], [1600, 3]]) {
    clock = at
    await pause()
    assert.equal(pauses, expected, `at ${at} ms`)
  }
})

import { test } from 'node:test'
import assert from 'node:assert/strict'
import { decode } from '../dev.openagentd/_xml.ts'

// The strict UTF-8 reader the plugin used before it relied on the host's: every byte checked in a loop.
function reference(bytes) {
  const invalid = () => new Error('invalid')
  const units = []
  for (let i = 0; i < bytes.length;) {
    let cp = bytes[i++]
    if (cp >= 128) {
      if (cp < 194 || cp > 244) throw invalid()
      const count = cp < 224 ? 1 : cp < 240 ? 2 : 3
      cp &= 63 >> count
      for (let k = 0; k < count; k++) {
        const next = bytes[i++]
        if ((next & 192) !== 128) throw invalid()
        cp = (cp << 6) | (next & 63)
      }
      if ((count === 2 && cp < 2048) || (count === 3 && cp < 65536) || (cp >= 0xd800 && cp <= 0xdfff) || cp > 0x10ffff) throw invalid()
    }
    if (cp >= 65536) units.push(0xd800 + ((cp - 65536) >> 10), 0xdc00 + ((cp - 65536) & 1023))
    else units.push(cp)
  }
  return String.fromCharCode(...units)
}

const outcome = (read, bytes) => { try { return read(bytes) } catch { return null } }

test('decode accepts and refuses the same bytes as a byte-by-byte strict UTF-8 reader', () => {
  assert.equal(decode(new Uint8Array()), '')
  assert.equal(decode(Buffer.from('Giá 100% — a%41 \u{1F600} \uFFFE\0')), 'Giá 100% — a%41 \u{1F600} \uFFFE\0')
  for (const bad of [[0xc0, 0x80], [0xe0, 0x80, 0x80], [0xed, 0xa0, 0x80], [0xf0, 0x80, 0x80, 0x80], [0xf4, 0x90, 0x80, 0x80], [0xff], [0x80], [0xc3], [0xe2, 0x82]]) {
    assert.throws(() => decode(new Uint8Array(bad)), /not valid UTF-8/)
  }
  // Seeded random bytes, mostly the ones that start or continue a sequence.
  let seed = 12345
  const random = () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff
  const pool = [0x41, 0x25, 0x7f, 0x80, 0xbf, 0xc0, 0xc2, 0xdf, 0xe0, 0xe1, 0xed, 0xef, 0xf0, 0xf4, 0xf5, 0xff, 0x9f, 0xa0, 0x8f, 0x90]
  for (let n = 0; n < 20000; n++) {
    const bytes = Uint8Array.from({ length: Math.floor(random() * 7) }, () => random() < 0.8 ? pool[Math.floor(random() * pool.length)] : Math.floor(random() * 256))
    assert.equal(outcome(decode, bytes), outcome(reference, bytes), [...bytes].map(b => b.toString(16)).join(' '))
  }
  // A text longer than one slice, with sequences across the slice edge.
  const long = Buffer.from('é€\u{1F600}x'.repeat(5000))
  assert.equal(decode(long), long.toString())
})

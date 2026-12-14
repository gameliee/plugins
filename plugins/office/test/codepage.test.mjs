import assert from 'node:assert/strict'
import { test } from 'node:test'
import { decodeCodePage } from '../dev.openagentd/_codepage.ts'

const bytes = Uint8Array.from({ length: 256 }, (_, i) => i)
const undefinedBytes = { 'windows-1252': [0x81, 0x8d, 0x8f, 0x90, 0x9d], 'windows-1258': [0x81, 0x8a, 0x8d, 0x8e, 0x8f, 0x90, 0x9a, 0x9d, 0x9e] }

for (const label of ['windows-1252', 'windows-1258']) {
  test(`${label}: every byte decodes as the platform's decoder does, except the undefined ones, which are refused`, () => {
    const reference = new TextDecoder(label)
    for (const byte of bytes) {
      const one = Uint8Array.of(byte)
      if (undefinedBytes[label].includes(byte)) assert.throws(() => decodeCodePage(one, label), new RegExp(`not in the ${label} encoding`))
      else assert.equal(decodeCodePage(one, label), reference.decode(one).normalize(label === 'windows-1258' ? 'NFC' : undefined), `byte ${byte.toString(16)}`)
    }
  })
}

test('windows-1258 text is composed (NFC) and a long text decodes in full', () => {
  // N g u y ê + combining tilde, then 20,000 more characters.
  const input = Uint8Array.from([0x4e, 0x67, 0x75, 0x79, 0xea, 0xde, 0x6e, ...new Uint8Array(20_000).fill(0xf4)])
  assert.equal(decodeCodePage(input, 'windows-1258'), 'Nguyễn' + 'ô'.repeat(20_000))
  assert.equal(decodeCodePage(Uint8Array.of(0x61, 0xf2), 'windows-1258').length, 1) // ạ
})

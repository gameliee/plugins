import assert from 'node:assert/strict'
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { test } from 'node:test'
import { makeTools } from '../dev.openagentd/_tools.ts'
import { unpack } from '../dev.openagentd/_archive.ts'
import { wordText } from './files.mjs'

const demo = new URL('../demo/', import.meta.url).pathname
const tool = makeTools(s => new Uint8Array(Buffer.from(s, 'base64'))).find(t => t.name === 'quotation')
const items = [{ sku: 'DEN-01', quantity: 12 }, { sku: 'DEN-02', quantity: 5 }, { sku: 'DEN-010', quantity: 1 }]

function workspace() {
  const root = mkdtempSync(join(tmpdir(), 'office-demo-'))
  cpSync(demo, join(root, 'demo'), { recursive: true })
  const files = {
    read: (path, { encoding }) => (assert.equal(encoding, 'base64'), readFileSync(join(root, path)).toString('base64')),
    write(path, data) {
      mkdirSync(dirname(join(root, path)), { recursive: true })
      writeFileSync(join(root, path), data)
      return { path }
    },
    exists: path => existsSync(join(root, path)),
  }
  return { root, run: args => tool.run({ customer: 'Sample Trading Ltd', items, template: 'demo/template.docx', reply_template: 'demo/reply-template.txt', currency: 'VND', output: 'out/quote.docx', reply: 'out/reply.txt', ...args }, { files }) }
}

test('the request-file format is gone from the demo', () => {
  assert.ok(!existsSync(join(demo, 'request.txt')))
})

for (const prices of ['demo/prices.csv', 'demo/prices.xlsx']) {
  test(`offline quotation of three items from ${prices}`, () => {
    const { root, run } = workspace()
    try {
      const result = JSON.parse(run({ prices }))
      assert.deepEqual(result, { output: 'out/quote.docx', reply: 'out/reply.txt' })
      const xml = Buffer.from(unpack(readFileSync(join(root, 'out/quote.docx'))).get('word/document.xml')).toString()
      const rows = [...xml.matchAll(/<w:tr>.*?<\/w:tr>/gs)].map(m => wordText(m[0]))
      assert.equal(rows.length, 4)
      assert.deepEqual(rows.slice(1), [
        'DEN-01Bamboo desk lamp12425,0005,100,000',
        'DEN-02Reading lamp5365,0001,825,000',
        'DEN-010Pendant lamp1795,000795,000',
      ])
      for (const text of ['Sample Trading Ltd', '7,720,000 VND']) assert.ok(xml.includes(text), text)
      assert.ok(!xml.includes('{{'))
      const reply = readFileSync(join(root, 'out/reply.txt'), 'utf8')
      assert.match(reply, /^Dear Sample Trading Ltd,/)
      assert.match(reply, /- Bamboo desk lamp \(SKU DEN-01\): 12 x 425,000 VND = 5,100,000 VND\n- Reading lamp \(SKU DEN-02\): 5 x 365,000 VND = 1,825,000 VND\n- Pendant lamp \(SKU DEN-010\): 1 x 795,000 VND = 795,000 VND\n/)
      assert.match(reply, /Total before tax: 7,720,000 VND/)
      assert.throws(() => run({ prices }), /already exists/)
    } finally { rmSync(root, { recursive: true }) }
  })
}

test('the demo names the currency only through {{currency}}', () => {
  const xml = Buffer.from(unpack(readFileSync(join(demo, 'template.docx'))).get('word/document.xml')).toString()
  assert.ok(!/VND/.test(xml) && !/VND/.test(readFileSync(join(demo, 'reply-template.txt'), 'utf8')))
  assert.ok(wordText(xml).includes('{{currency}}'))
  const { root, run } = workspace()
  try {
    run({ prices: 'demo/prices.csv', currency: 'USD' })
    const out = Buffer.from(unpack(readFileSync(join(root, 'out/quote.docx'))).get('word/document.xml')).toString()
    const reply = readFileSync(join(root, 'out/reply.txt'), 'utf8')
    assert.ok(out.includes('7,720,000 USD') && out.includes('Currency: USD') && !out.includes('VND'))
    assert.ok(reply.includes('12 x 425,000 USD = 5,100,000 USD') && reply.includes('Total before tax: 7,720,000 USD') && !reply.includes('VND'))
    // The demo templates need a currency.
    assert.throws(() => run({ prices: 'demo/prices.csv', currency: undefined, output: 'out/b.docx', reply: 'out/b.txt' }), /\{\{currency\}\}, but no currency was given/)
  } finally { rmSync(root, { recursive: true }) }
})

test('stops on a formula-priced row and writes nothing', () => {
  const { root, run } = workspace()
  try {
    assert.throws(() => run({ prices: 'demo/prices.xlsx', items: [items[0], { sku: 'DEN-03', quantity: 1 }] }), /DEN-03.*formula/)
    assert.ok(!existsSync(join(root, 'out')))
  } finally { rmSync(root, { recursive: true }) }
})

test('a bad reply template writes nothing', () => {
  const { root, run } = workspace()
  try {
    writeFileSync(join(root, 'demo/bad.txt'), 'Dear {{customer}}, {{missing}}')
    assert.throws(() => run({ prices: 'demo/prices.csv', reply_template: 'demo/bad.txt' }), /missing/)
    assert.ok(!existsSync(join(root, 'out')))
  } finally { rmSync(root, { recursive: true }) }
})

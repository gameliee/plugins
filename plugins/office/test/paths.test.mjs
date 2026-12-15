// Path rules and host errors in the tools.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { test } from 'node:test'
import { makeTools } from '../dev.openagentd/_tools.ts'
import { docx, workbook } from './files.mjs'

function workspace(initial = {}, hooks = {}) {
  const data = new Map(Object.entries(initial))
  const files = {
    exists: path => data.has(path),
    read: path => { assert.ok(data.has(path), `Unexpected read: ${JSON.stringify(path)}`); return Buffer.from(data.get(path)).toString('base64') },
    write: (path, value) => { hooks.write?.(path); data.set(path, value); return { path, bytes: value.length } },
  }
  const tools = makeTools(s => new Uint8Array(Buffer.from(s, 'base64')))
  return { data, call: (name, args) => tools.find(tool => tool.name === name).run(args, { files }) }
}
const sheets = [{ name: 'S', rows: [['a']] }]

test('paths with control or invisible characters, .git or .openagentd folders, or over 1,024 characters are refused', async () => {
  const { call, data } = workspace()
  const bad = ['a\u202e/x.xlsx', 'a\u200bb.xlsx', 'a\u2060.xlsx', 'a\x7f.xlsx', 'a\x85.xlsx', 'a\ufeff.xlsx', '.git/x.xlsx', 'a/.GIT/x.xlsx', '.openagentd/x.xlsx', 'a/.OpenAgentd/b/x.xlsx', 'x'.repeat(1020) + '.xlsx']
  for (const output of bad) await assert.rejects(() => call('write_xlsx', { output, sheets }), /Choose a path inside this workspace/, JSON.stringify(output.slice(0, 20)))
  for (const path of bad) await assert.rejects(() => call('read_rows', { path }), /Choose a path inside this workspace/)
  assert.equal(data.size, 0)
})

test('other dot folders, %, capital extensions and accented names are fine, and a name is kept in composed form', async () => {
  const { call, data } = workspace()
  for (const output of ['.hidden/x.xlsx', 'a%20b.xlsx', 'a/b%2Fc.xlsx', 'X.XLSX', '.github/x.xlsx', '.gitignore.d/x.xlsx']) {
    await call('write_xlsx', { output, sheets })
    assert.ok(data.has(output), output)
  }
  await call('write_xlsx', { output: 'e\u0301.xlsx', sheets }) // e + combining acute
  assert.ok(data.has('\u00e9.xlsx'))
  assert.deepEqual(JSON.parse(await call('read_rows', { path: 'e\u0301.xlsx' })).rows, [['a']])
})

test('a host error is not repeated, in a write or in the second file of a quotation', async () => {
  const secret = '/srv/example/folder'
  const failing = workspace({}, { write: () => { throw new Error(`EACCES: permission denied, open '${secret}/o.xlsx'`) } })
  await assert.rejects(() => failing.call('write_xlsx', { output: 'o.xlsx', sheets }), error => /Could not save o\.xlsx/.test(error.message) && !error.message.includes(secret))
  const prices = [['sku', 'product', 'price_vnd'], ['DEN-01', 'Lamp', 1000]]
  const files = { 'letter.txt': readFileSync(new URL('../demo/reply-template.txt', import.meta.url)), 'prices.xlsx': workbook([{ name: 'Prices', rows: prices }]), 't.docx': docx('{{customer}} {{total}}') }
  const args = { customer: 'Sample Trading Ltd', currency: 'VND', items: [{ sku: 'DEN-01', quantity: 12 }], prices: 'prices.xlsx', template: 't.docx', reply_template: 'letter.txt', output: 'o.docx', reply: 'r.txt' }
  const second = workspace(files, { write: path => { if (path === 'r.txt') throw new Error(`ENOSPC: no space left on device, write '${secret}/r.txt'`) } })
  assert.throws(() => second.call('quotation', args), error => /^Saved o\.docx, but could not save the draft reply: Could not save r\.txt/.test(error.message) && !error.message.includes(secret))
  assert.ok(second.data.has('o.docx'))
})

// What the plugin runtime needs from write_xlsx and read_rows: a turn between slices of work, and a calculation
// that gives up on its work budget instead of running to the end. Counts only; no test reads a clock.
import assert from 'node:assert/strict'
import { test } from 'node:test'
import { calculate } from '../dev.openagentd/_calc.ts'
import { parseFormula } from '../dev.openagentd/_formula.ts'
import { writeXlsx } from '../dev.openagentd/_sheet.ts'
import { makeTools } from '../dev.openagentd/_tools.ts'

const rows = [['Code', 'Qty', 'Price', 'Amount', 'Note', 'Total']]
for (let i = 2; i <= 5000; i++) rows.push([`C-${i}`, i % 7, 1000 + i, { formula: `B${i}*C${i}` }, `line ${i}`, { formula: `D${i}+1` }])
const sheets = [{ name: 'Data', rows, formats: ['text', 'integer', 'money', 'money'] }]

test('write_xlsx and read_rows give the runtime a turn between slices of a large workbook', async () => {
  const files = new Map()
  const api = {
    exists: path => files.has(path),
    read: path => Buffer.from(files.get(path)).toString('base64'),
    write: (path, value) => (files.set(path, value), { path, bytes: value.length }),
  }
  let pauses = 0
  const tools = makeTools(s => new Uint8Array(Buffer.from(s, 'base64')), () => async () => { pauses++ })
  const call = (name, args) => tools.find(tool => tool.name === name).run(args, { files: api })
  await call('write_xlsx', { output: 'big.xlsx', sheets })
  const afterWrite = pauses
  assert.ok(afterWrite >= 8, `only ${afterWrite} pauses`)
  assert.deepEqual(files.get('big.xlsx'), writeXlsx(sheets))
  const { rows: back } = JSON.parse(await call('read_rows', { path: 'big.xlsx' }))
  assert.ok(pauses - afterWrite >= 5)
  assert.equal(back.length, 5000)
  assert.deepEqual(back[4999].slice(0, 2), ['C-5000', 5000 % 7])
})

test('a tool error from a job reaches the caller as a rejection', async () => {
  const tools = makeTools(() => assert.fail(), () => async () => {})
  const write = tools.find(tool => tool.name === 'write_xlsx')
  const files = { exists: () => false, write: () => assert.fail() }
  await assert.rejects(write.run({ output: 'a.xlsx', sheets: [{ name: 'S', rows: [[{ formula: 'EVAL(1)' }]] }] }, { files }), /not allowed/)
})

// A column of keys and numbers with a SUMIF per row over the whole column: n rows cost 2 n^2 cell visits.
// reads counts how many cells the calculation looks at.
function perRowSumif(n) {
  const counter = { reads: 0 }
  const grid = []
  for (let i = 1; i <= n; i++) {
    const row = [`k${i % 20}`, i, { ast: parseFormula(`SUMIF(A$1:A$${n},A${i},B$1:B$${n})`, ['Data']).ast }]
    grid.push(new Proxy(row, { get: (target, key) => (typeof key === 'string' && /^\d+$/.test(key) && counter.reads++, target[key]) }))
  }
  return { counter, results: calculate([{ name: 'Data', rows: grid }]) }
}

test('a calculation too large for its work budget stops early and stores no results', () => {
  const { counter, results } = perRowSumif(3000) // 18 million visits if it ran to the end; the budget (2 million) reads about half as many cells
  assert.equal(results.size, 0)
  assert.ok(counter.reads < 1_500_000, `${counter.reads} cells read`)
})

test('a calculation within its work budget keeps every result', () => {
  const { results } = perRowSumif(500) // 0.5 million visits
  assert.equal(results.size, 500)
})

// summarize_rows: totals, counts and groups over a whole sheet, read as a job that gives the runtime turns.
import assert from 'node:assert/strict'
import { test } from 'node:test'
import { writeXlsx } from '../dev.openagentd/_sheet.ts'
import { makeTools } from '../dev.openagentd/_tools.ts'
import { workbook } from './files.mjs'

function setup(initial) {
  const data = new Map(Object.entries(initial))
  const files = {
    exists: path => data.has(path),
    read: path => Buffer.from(data.get(path)).toString('base64'),
    write: () => assert.fail('summarize_rows must not write'),
  }
  const counter = { pauses: 0 }
  const tools = makeTools(s => new Uint8Array(Buffer.from(s, 'base64')), () => async () => { counter.pauses++ })
  const tool = tools.find(t => t.name === 'summarize_rows')
  const call = async args => JSON.parse(await tool.run(args, { files }))
  return { call, tool, counter }
}

const sales = [
  'date,region,product,qty,amount',
  '2026-01-05,North,Lamp,2,100',
  '2026-01-20,South,Lamp,1,50.5',
  '2026-02-03,North,Desk,1,400',
  '2026-02-14,north,Lamp,3,150',
  '2026-03-01,South,Desk,2,800',
].join('\n')

test('is registered as a read-only tool', () => {
  const { tool } = setup({})
  assert.equal(tool.readOnly, true)
  assert.deepEqual(tool.input.required, ['path', 'values'])
  assert.match(tool.description, /read_rows/)
  assert.match(tool.description, /skipped/)
})

test('totals a CSV without grouping: one group with an empty key', async () => {
  const { call } = setup({ 's.csv': sales })
  const result = await call({ path: 's.csv', values: [{ op: 'count' }, { column: 'amount', op: 'sum' }, { column: 'amount', op: 'average' }, { column: 'qty', op: 'min' }, { column: 'qty', op: 'max' }] })
  assert.deepEqual(result, { header_row: 1, rows_read: 5, rows_matched: 5, groups: [{ key: [], values: [5, 1500.5, 300.1, 1, 3] }] })
})

test('groups by one column in order of first appearance, ignoring case, and by two columns', async () => {
  const { call } = setup({ 's.csv': sales })
  const one = await call({ path: 's.csv', group_by: ['region'], values: [{ op: 'count' }, { column: 'amount', op: 'sum' }] })
  assert.deepEqual(one.groups, [{ key: ['North'], values: [3, 650] }, { key: ['South'], values: [2, 850.5] }])
  const two = await call({ path: 's.csv', group_by: ['product', 'region'], values: [{ column: 'qty', op: 'sum' }] })
  assert.deepEqual(two.groups, [
    { key: ['Lamp', 'North'], values: [5] }, { key: ['Lamp', 'South'], values: [1] },
    { key: ['Desk', 'North'], values: [1] }, { key: ['Desk', 'South'], values: [2] },
  ])
})

test('where: dates compare as YYYY-MM-DD text, numbers numerically, and every condition must hold', async () => {
  const { call } = setup({ 's.csv': sales })
  const february = await call({ path: 's.csv', where: [{ column: 'date', op: '>=', value: '2026-02-01' }, { column: 'date', op: '<', value: '2026-03-01' }], values: [{ column: 'amount', op: 'sum' }] })
  assert.equal(february.rows_read, 5)
  assert.equal(february.rows_matched, 2)
  assert.deepEqual(february.groups, [{ key: [], values: [550] }])
  // "100" is smaller than "50.5" as text, larger as a number.
  const big = await call({ path: 's.csv', where: [{ column: 'amount', op: '>', value: 100 }], values: [{ op: 'count' }] })
  assert.equal(big.groups[0].values[0], 3)
  const bigText = await call({ path: 's.csv', where: [{ column: 'amount', op: '>=', value: '100' }], values: [{ op: 'count' }] })
  assert.equal(bigText.groups[0].values[0], 4)
  const equal = await call({ path: 's.csv', where: [{ column: 'region', op: '=', value: 'NORTH' }, { column: 'product', op: '<>', value: 'desk' }], values: [{ op: 'count' }] })
  assert.equal(equal.groups[0].values[0], 2)
  const none = await call({ path: 's.csv', where: [{ column: 'region', op: '=', value: 'East' }], group_by: ['region'], values: [{ op: 'count' }] })
  assert.deepEqual(none.groups, [])
  assert.equal(none.rows_matched, 0)
  const noneTotal = await call({ path: 's.csv', where: [{ column: 'region', op: '=', value: 'East' }], values: [{ op: 'count' }, { column: 'amount', op: 'sum' }, { column: 'amount', op: 'average' }, { column: 'amount', op: 'max' }] })
  assert.deepEqual(noneTotal.groups, [{ key: [], values: [0, 0, null, null] }])
})

test('where: contains and equality ignore case and compose Vietnamese text (NFC)', async () => {
  const text = 'thành phố,note,total\nHà Nội,Giao hàng nhanh,10\nHồ Chí Minh,giao HÀNG chậm,20\nĐà Nẵng,,30\n'
  const { call } = setup({ 'v.csv': text })
  const nfd = s => s.normalize('NFD')
  const contains = await call({ path: 'v.csv', where: [{ column: 'note', op: 'contains', value: nfd('Giao hàng') }], values: [{ column: 'total', op: 'sum' }] })
  assert.equal(contains.groups[0].values[0], 30)
  const equals = await call({ path: 'v.csv', where: [{ column: 'thành phố', op: '=', value: nfd('hà nội') }], values: [{ column: 'total', op: 'sum' }] })
  assert.equal(equals.groups[0].values[0], 10)
  const empty = await call({ path: 'v.csv', where: [{ column: 'note', op: 'empty' }], group_by: ['thành phố'], values: [{ op: 'count' }] })
  assert.deepEqual(empty.groups, [{ key: ['Đà Nẵng'], values: [1] }])
  const filled = await call({ path: 'v.csv', where: [{ column: 'note', op: 'not_empty' }], values: [{ op: 'count' }] })
  assert.equal(filled.groups[0].values[0], 2)
  // A heading and a group key with decomposed letters match composed ones.
  const heading = await call({ path: 'v.csv', group_by: [nfd('thành phố')], values: [{ op: 'count' }] })
  assert.deepEqual(heading.groups.map(g => g.key[0]), ['Hà Nội', 'Hồ Chí Minh', 'Đà Nẵng'])
})

test('header_row skips title rows, in a CSV and in a workbook', async () => {
  const rows = [['Sales report'], [], ['Exported 2026-04-01'], ['sku', 'qty', 'price'], ['A', 2, 10], ['B', 3, 20], ['A', 1, 10]]
  const csv = rows.map(r => r.join(',')).join('\n')
  const { call } = setup({ 't.csv': csv, 't.xlsx': workbook([{ name: 'S', rows }]) })
  const expected = { header_row: 4, rows_read: 3, rows_matched: 3, groups: [{ key: ['A'], values: [3, 20] }, { key: ['B'], values: [3, 20] }] }
  for (const path of ['t.csv', 't.xlsx']) {
    assert.deepEqual(await call({ path, header_row: 4, group_by: ['sku'], values: [{ column: 'qty', op: 'sum' }, { column: 'price', op: 'max' }] }), { ...expected, groups: [{ key: ['A'], values: [3, 10] }, { key: ['B'], values: [3, 20] }] })
  }
  await assert.rejects(call({ path: 't.csv', values: [{ op: 'count' }], group_by: ['sku'] }), /No column headed "sku"[^]*"Sales report"/)
  await assert.rejects(call({ path: 't.csv', header_row: 2, values: [{ op: 'count' }] }), /Row 2 is empty/)
  await assert.rejects(call({ path: 't.csv', header_row: 40, values: [{ op: 'count' }] }), /no row 40/)
})

test('text in a summed column is not added and is counted in skipped; plain number text counts', async () => {
  const text = 'item,amount,note\na,1250,x\nb,-3.5,x\nc,n/a,x\nd,"1,250",x\ne,,x\nf, 7 ,x\ng,1e3,x\n'
  const { call } = setup({ 'k.csv': text })
  const result = await call({ path: 'k.csv', values: [{ column: 'amount', op: 'sum' }, { column: 'amount', op: 'count' }, { column: 'note', op: 'sum' }, { op: 'count' }] })
  assert.deepEqual(result.groups[0].values, [1253.5, 6, 0, 7])
  assert.deepEqual(result.skipped, [3, 0, 7, 0])
  // A sum that skips nothing says nothing.
  const clean = await call({ path: 'k.csv', where: [{ column: 'item', op: '<=', value: 'b' }], values: [{ column: 'amount', op: 'sum' }] })
  assert.equal('skipped' in clean, false)
  assert.deepEqual(clean.groups[0].values, [1246.5])
})

test('workbook cells: numbers, dates, text, yes/no and formulas with a stored result', async () => {
  const bytes = writeXlsx([{
    name: 'Orders',
    rows: [
      ['day', 'who', 'qty', 'price', 'line', 'flag'],
      ['2026-05-01', 'An', 2, 10, { formula: 'C2*D2' }, true],
      ['2026-05-02', 'Bình', 3, 7.25, { formula: 'C3*D3' }, false],
      ['2026-05-03', 'An', 'two', 5, { formula: 'IF(C4>1,"big",1)' }, true],
    ],
    formats: ['date'],
  }, { name: 'Other', rows: [['who', 'qty'], ['Zed', 99]] }])
  const { call } = setup({ 'o.xlsx': bytes })
  const result = await call({ path: 'o.xlsx', group_by: ['who'], values: [{ column: 'qty', op: 'sum' }, { column: 'line', op: 'sum' }, { column: 'flag', op: 'sum' }] })
  assert.deepEqual(result.groups, [{ key: ['An'], values: [2, 20, 0] }, { key: ['Bình'], values: [3, 21.75, 0] }])
  // qty "two", the formula that gave text, and the yes/no cells are not added.
  assert.deepEqual(result.skipped, [1, 1, 3])
  const dated = await call({ path: 'o.xlsx', where: [{ column: 'day', op: '>=', value: '2026-05-02' }], values: [{ op: 'count' }] })
  assert.equal(dated.groups[0].values[0], 2)
  const other = await call({ path: 'o.xlsx', sheet: 'Other', values: [{ column: 'qty', op: 'sum' }] })
  assert.equal(other.groups[0].values[0], 99)
  await assert.rejects(call({ path: 'o.xlsx', sheet: 'Nope', values: [{ op: 'count' }] }), /No sheet named "Nope"/)
})

test('a formula with no stored result is not added and is counted in skipped', async () => {
  const bytes = workbook([{ name: 'S', rows: [['v'], [1], [2]] }])
  const { unpack, pack } = await import('../dev.openagentd/_archive.ts')
  const parts = unpack(bytes)
  const sheet = Buffer.from(parts.get('xl/worksheets/sheet1.xml')).toString().replace('</row></sheetData>', '</row><row r="4"><c r="A4"><f>A2+A3</f></c></row></sheetData>')
  parts.set('xl/worksheets/sheet1.xml', new Uint8Array(Buffer.from(sheet)))
  const { call } = setup({ 'f.xlsx': pack(parts) })
  const result = await call({ path: 'f.xlsx', values: [{ column: 'v', op: 'sum' }, { op: 'count' }] })
  assert.deepEqual(result.groups[0].values, [3, 3])
  assert.deepEqual(result.skipped, [1, 0])
  // count_distinct has no value to compare there either: it is skipped, not counted as a new value.
  const distinct = await call({ path: 'f.xlsx', values: [{ column: 'v', op: 'count_distinct' }] })
  assert.deepEqual(distinct.groups[0].values, [2])
  assert.deepEqual(distinct.skipped, [1])
})

test('refuses an unknown or repeated heading, listing the headings, and bad arguments', async () => {
  const { call } = setup({ 'd.csv': 'a,b,a, c \n1,2,3,4\n' })
  await assert.rejects(call({ path: 'd.csv', values: [{ column: 'z', op: 'sum' }] }), /No column headed "z" in row 1\. Headings: "a", "b", "a", "c"/)
  await assert.rejects(call({ path: 'd.csv', group_by: ['a'], values: [{ op: 'count' }] }), /"a" appears 2 times in row 1/)
  await assert.rejects(call({ path: 'd.csv', where: [{ column: 'B', op: '=', value: 1 }], values: [{ op: 'count' }] }), /No column headed "B"/)
  assert.equal((await call({ path: 'd.csv', values: [{ column: 'c', op: 'sum' }] })).groups[0].values[0], 4)
  const bad = [
    [{ values: [] }, /1 to 10/],
    [{ values: Array(11).fill({ op: 'count' }) }, /1 to 10/],
    [{ values: [{ op: 'median', column: 'b' }] }, /count, count_distinct, sum, average, min or max/],
    [{ values: [{ op: 'sum' }] }, /needs a column/],
    [{ values: [{ op: 'count' }], group_by: ['a', 'b', 'c', 'c'] }, /0 to 3/],
    [{ values: [{ op: 'count' }], where: Array(11).fill({ column: 'b', op: 'empty' }) }, /0 to 10/],
    [{ values: [{ op: 'count' }], where: [{ column: 'b', op: 'like', value: 'x' }] }, /op/],
    [{ values: [{ op: 'count' }], where: [{ column: 'b', op: '>' }] }, /needs a value/],
    [{ values: [{ op: 'count' }], header_row: 0 }, /header_row/],
    [{ values: [{ op: 'count' }], sheet: 'x' }, /no sheet names/],
    [{ values: [{ op: 'count' }], path: 'd.xls' }, /\.xlsx or \.csv/],
  ]
  for (const [extra, message] of bad) await assert.rejects(call({ path: 'd.csv', ...extra }), message)
})

test('rows that are completely empty are not counted', async () => {
  const { call } = setup({ 'e.csv': 'k,v\na,1\n,\n\nb,2\n,\n' })
  const result = await call({ path: 'e.csv', group_by: ['k'], values: [{ op: 'count' }, { column: 'v', op: 'sum' }] })
  assert.equal(result.rows_read, 2)
  assert.deepEqual(result.groups, [{ key: ['a'], values: [1, 1] }, { key: ['b'], values: [1, 2] }])
})

test('an empty or numeric group value is reported as read', async () => {
  const { call } = setup({ 'g.csv': 'k,v\n,1\n  ,2\n7,3\n' })
  const result = await call({ path: 'g.csv', group_by: ['k'], values: [{ column: 'v', op: 'sum' }] })
  assert.deepEqual(result.groups, [{ key: [null], values: [3] }, { key: ['7'], values: [3] }])
})

test('sums are exact for whole numbers and float noise is compensated', async () => {
  const rows = ['v']
  for (let i = 0; i < 1000; i++) rows.push('0.1', '0.2', '9007199254740')
  const { call } = setup({ 'x.csv': rows.join('\n') })
  const result = await call({ path: 'x.csv', values: [{ column: 'v', op: 'sum' }, { column: 'v', op: 'average' }] })
  assert.equal(result.groups[0].values[0], 9007199254740000 + 300)
  assert.equal(result.groups[0].values[1], (9007199254740000 + 300) / 3000)
  const small = setup({ 'y.csv': 'v\n0.1\n0.2\n' })
  assert.equal((await small.call({ path: 'y.csv', values: [{ column: 'v', op: 'sum' }] })).groups[0].values[0], 0.3)
})

test('stops at 5,000 groups and says so', async () => {
  const lines = ['k,v']
  for (let i = 0; i < 5100; i++) lines.push(`k${i},1`)
  const { call } = setup({ 'many.csv': lines.join('\n') })
  const result = await call({ path: 'many.csv', group_by: ['k'], values: [{ column: 'v', op: 'sum' }] })
  assert.equal(result.groups.length, 5000)
  assert.equal(result.truncated, true)
  assert.equal(result.rows_read, 5100)
  assert.equal(result.rows_matched, 5100)
  const fits = await call({ path: 'many.csv', where: [{ column: 'k', op: '=', value: 'k1' }], group_by: ['k'], values: [{ op: 'count' }] })
  assert.equal('truncated' in fits, false)
})

test('reads a CSV in a Windows code page when asked', async () => {
  const bytes = Buffer.concat([Buffer.from('city;total\n'), Buffer.from([0x43, 0x61, 0x66, 0xe9]), Buffer.from(';5\n')])
  const { call } = setup({ 'w.csv': bytes })
  await assert.rejects(call({ path: 'w.csv', values: [{ op: 'count' }] }), /not UTF-8/)
  const result = await call({ path: 'w.csv', encoding: 'windows-1252', group_by: ['city'], values: [{ column: 'total', op: 'sum' }] })
  assert.deepEqual(result.groups, [{ key: ['Café'], values: [5] }])
})

test('a 12,000-row workbook is summarised in slices, with turns for the runtime', async () => {
  const rows = [['id', 'region', 'category', 'day', 'qty', 'price', 'note']]
  const regions = ['North', 'South', 'East', 'West', 'Hà Nội']
  let seed = 7
  const next = () => (seed = (seed * 48271) % 2147483647)
  for (let i = 1; i <= 12000; i++) {
    const qty = next() % 20, price = 1000 + next() % 9000
    rows.push([i, regions[i % 5], `cat-${next() % 40}`, `2026-0${1 + (i % 9)}-1${i % 10}`, qty, price, `order ${next()} ${next()} ${next()}`])
  }
  const bytes = workbook([{ name: 'Orders', rows }])
  const { call, counter } = setup({ 'big.xlsx': bytes })
  const result = await call({ path: 'big.xlsx', where: [{ column: 'region', op: '=', value: 'north' }], group_by: ['region', 'category'], values: [{ op: 'count' }, { column: 'qty', op: 'sum' }] })
  assert.equal(result.rows_read, 12000)
  assert.equal(result.rows_matched, 2400)
  assert.equal(result.groups.length, 40)
  assert.equal(result.groups.reduce((n, g) => n + g.values[0], 0), 2400)
  assert.ok(counter.pauses >= 5, `only ${counter.pauses} pauses`)
  const all = await call({ path: 'big.xlsx', values: [{ op: 'count' }, { column: 'price', op: 'max' }] })
  assert.equal(all.groups[0].values[0], 12000)
  // Counting distinct IDs, dates and a free-text column over every row stays fast.
  const start = performance.now()
  const distinct = await call({ path: 'big.xlsx', group_by: ['region'], values: [{ column: 'id', op: 'count' }, { column: 'id', op: 'count_distinct' }, { column: 'note', op: 'count_distinct' }, { column: 'day', op: 'max' }] })
  const ms = performance.now() - start
  assert.deepEqual(distinct.groups.map(g => g.values.slice(0, 2)), regions.map(() => [2400, 2400]))
  assert.equal(distinct.groups[0].values[2], 2400)
  assert.equal(distinct.groups[0].values[3] > '2026', true)
  assert.ok(ms < 1000, `took ${Math.round(ms)} ms`)
})

const orders = [
  'id,region,day,qty,note',
  'A1,North,2026-01-03,2,x',
  'A2,North,2026-01-20T09:30:00,1,x',
  'A1,South,2025-12-31,5,x',
  'a1,South,2026-02-01,,x',
  ',South,,4,',
  '7,North,2026-01-04,3,x',
].join('\n')

test('min and max of a column of dates are the earliest and latest as text, and nothing is skipped', async () => {
  const { call } = setup({ 'o.csv': orders, 'n.csv': 'v\n3\n1\n2\n' })
  const all = await call({ path: 'o.csv', values: [{ column: 'day', op: 'min' }, { column: 'day', op: 'max' }, { column: 'day', op: 'count' }] })
  assert.deepEqual(all.groups[0].values, ['2025-12-31', '2026-02-01', 5])
  assert.equal('skipped' in all, false)
  // A date with a time sorts after the same day without one, and per group.
  const grouped = await call({ path: 'o.csv', group_by: ['region'], values: [{ column: 'day', op: 'max' }] })
  assert.deepEqual(grouped.groups, [{ key: ['North'], values: ['2026-01-20T09:30:00'] }, { key: ['South'], values: ['2026-02-01'] }])
  // Numbers keep working, and a group with no dates and no numbers is null.
  assert.deepEqual((await call({ path: 'n.csv', values: [{ column: 'v', op: 'min' }, { column: 'v', op: 'max' }] })).groups[0].values, [1, 3])
  const none = await call({ path: 'o.csv', where: [{ column: 'region', op: '=', value: 'East' }], values: [{ column: 'day', op: 'min' }] })
  assert.deepEqual(none.groups, [{ key: [], values: [null] }])
})

test('min and max of real Excel date cells give YYYY-MM-DD, or with the time when there is one', async () => {
  const bytes = writeXlsx([{ name: 'D', rows: [['day', 'qty'], ['2026-03-05', 1], ['2026-01-09', 2], ['2026-02-11', 3]], formats: ['date'] }])
  const { call } = setup({ 'd.xlsx': bytes })
  const result = await call({ path: 'd.xlsx', values: [{ column: 'day', op: 'min' }, { column: 'day', op: 'max' }] })
  assert.deepEqual(result.groups[0].values, ['2026-01-09', '2026-03-05'])
  assert.equal('skipped' in result, false)
})

test('min and max compare dates only when every non-empty cell of the column is a date; sum and average skip dates', async () => {
  const mixed = 'v\n2026-01-03\n5\n2026-01-01\n2\n\n'
  const words = 'v\n2026-01-03\nsoon\n2026-01-01\n'
  const badDates = 'v\n2026-01-03\n2026-13-01\n03/01/2026\n2026-1-3\n'
  const { call } = setup({ 'm.csv': mixed, 'w.csv': words, 'b.csv': badDates, 'o.csv': orders })
  // Numbers and dates: the numbers decide and the dates are skipped, as before.
  const m = await call({ path: 'm.csv', values: [{ column: 'v', op: 'min' }, { column: 'v', op: 'max' }, { column: 'v', op: 'sum' }] })
  assert.deepEqual(m.groups[0].values, [2, 5, 7])
  assert.deepEqual(m.skipped, [2, 2, 2])
  // Dates and words: not all dates, so the dates are skipped and nothing is left.
  const w = await call({ path: 'w.csv', values: [{ column: 'v', op: 'min' }] })
  assert.deepEqual(w.groups[0].values, [null])
  assert.deepEqual(w.skipped, [3])
  // Only exact ISO form is a date: no month 13, no 03/01/2026, no 2026-1-3.
  const b = await call({ path: 'b.csv', values: [{ column: 'v', op: 'max' }] })
  assert.deepEqual(b.groups[0].values, [null])
  assert.deepEqual(b.skipped, [4])
  // sum and average of a date column stay skipped.
  const s = await call({ path: 'o.csv', values: [{ column: 'day', op: 'sum' }, { column: 'day', op: 'average' }] })
  assert.deepEqual(s.groups[0].values, [0, null])
  assert.deepEqual(s.skipped, [5, 5])
  // The rule covers the matched rows: a where that leaves only dates makes it a date column.
  const only = await call({ path: 'm.csv', where: [{ column: 'v', op: 'contains', value: '-' }], values: [{ column: 'v', op: 'min' }] })
  assert.deepEqual(only.groups[0].values, ['2026-01-01'])
})

test('count_distinct counts distinct non-empty values per group: text exact, numbers by value', async () => {
  const { call } = setup({ 'o.csv': orders })
  const all = await call({ path: 'o.csv', values: [{ op: 'count' }, { column: 'id', op: 'count' }, { column: 'id', op: 'count_distinct' }, { column: 'note', op: 'count_distinct' }, { column: 'qty', op: 'count_distinct' }] })
  // A1 twice; "a1" is another value (case matters); "7" is text in a CSV; the empty id is not counted.
  assert.deepEqual(all.groups[0].values, [6, 5, 4, 1, 5])
  assert.equal('skipped' in all, false)
  const grouped = await call({ path: 'o.csv', group_by: ['region'], values: [{ column: 'id', op: 'count_distinct' }] })
  assert.deepEqual(grouped.groups, [{ key: ['North'], values: [3] }, { key: ['South'], values: [2] }])
  const none = await call({ path: 'o.csv', where: [{ column: 'region', op: '=', value: 'East' }], values: [{ column: 'id', op: 'count_distinct' }] })
  assert.deepEqual(none.groups, [{ key: [], values: [0] }])
})

test('count_distinct in a workbook: numbers by value, a number and the same text are different, formulas by result', async () => {
  const bytes = writeXlsx([{ name: 'S', rows: [['id', 'f'], [1001, { formula: 'A2*1' }], [1001, { formula: 'A3*1' }], ['1001', { formula: 'A4*2' }], [1002, { formula: 'A5*0' }], [1.5, { formula: 'A6*0' }]] }])
  const { call } = setup({ 's.xlsx': bytes })
  const result = await call({ path: 's.xlsx', values: [{ column: 'id', op: 'count_distinct' }, { column: 'id', op: 'count' }] })
  assert.deepEqual(result.groups[0].values, [4, 5])
})

test('count_distinct needs a column and is accepted in the schema and the message', async () => {
  const { call, tool } = setup({ 'o.csv': orders })
  assert.ok(tool.input.properties.values.items.properties.op.enum.includes('count_distinct'))
  assert.match(tool.description, /count_distinct/)
  assert.match(tool.description, /case/i)
  await assert.rejects(call({ path: 'o.csv', values: [{ op: 'count_distinct' }] }), /needs a column/)
  await assert.rejects(call({ path: 'o.csv', values: [{ op: 'median', column: 'id' }] }), /count, count_distinct, sum, average, min or max/)
})

test('count_distinct refuses, rather than give a wrong number, past 100,000 distinct values', async () => {
  const lines = ['id,g']
  for (let i = 0; i < 100001; i++) lines.push(`id${i},${i % 7}`)
  const { call } = setup({ 'u.csv': lines.join('\n') })
  await assert.rejects(call({ path: 'u.csv', group_by: ['g'], values: [{ column: 'id', op: 'count_distinct' }] }), /more than 100,000 distinct values/)
  // Exactly at the cap is fine, and repeats do not count against it.
  lines.pop(); lines.push('id0,0')
  const ok = await setup({ 'u.csv': lines.join('\n') }).call({ path: 'u.csv', values: [{ column: 'id', op: 'count_distinct' }] })
  assert.equal(ok.groups[0].values[0], 100000)
})

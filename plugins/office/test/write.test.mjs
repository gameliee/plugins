import { test } from 'node:test'
import assert from 'node:assert/strict'
import { readRows, writeXlsx } from '../dev.openagentd/_sheet.ts'
import { unpack } from '../dev.openagentd/_archive.ts'
import { makeTools } from '../dev.openagentd/_tools.ts'

const text = (parts, name) => Buffer.from(parts.get(name)).toString()
const one = (rows, formats) => writeXlsx([{ name: 'Data', rows, ...(formats ? { formats } : {}) }])
const orders = [
  ['Order', 'Date', 'Product', 'Qty', 'Unit price', 'VAT', 'Total'],
  ['A-1', '2026-12-01', 'Lamp', 2, 450000, { formula: 'D2*E2*0.1' }, { formula: 'D2*E2+F2' }],
  ['A-2', '2026-12-02', 'Desk', 1, 3200000, { formula: 'D3*E3*0.1' }, { formula: 'D3*E3+F3' }],
  ['A-3', '2026-12-02', 'Lamp', 3, 450000, { formula: 'D4*E4*0.1' }, { formula: 'D4*E4+F4' }],
  ['A-4', '2026-12-03', 'Chair', 4, 900000, { formula: 'D5*E5*0.1' }, { formula: 'D5*E5+F5' }],
  ['A-5', '2026-12-04', 'Desk', 1, 3200000, { formula: 'D6*E6*0.1' }, { formula: 'D6*E6+F6' }],
  ['A-6', '2026-12-05', 'Lamp', 1, 450000, { formula: 'D7*E7*0.1' }, { formula: 'D7*E7+F7' }],
]
const summary = [
  ['Product', 'Total'],
  ['Lamp', { formula: 'SUMIF(Orders!C2:C7,A2,Orders!G2:G7)' }],
  ['Desk', { formula: 'SUMIF(Orders!C2:C7,A3,Orders!G2:G7)' }],
  ['All', { formula: 'SUM(B2:B3)' }],
]
const formats = [null, 'date', 'text', 'integer', 'money', 'money', 'money']

test('writes several sheets with formulas that read back as formula text and result', () => {
  const bytes = writeXlsx([{ name: 'Orders', rows: orders, formats }, { name: 'Summary', rows: summary, formats: [null, 'money'] }])
  const parts = unpack(bytes)
  const book = text(parts, 'xl/workbook.xml')
  assert.match(book, /<sheet name="Orders" sheetId="1" r:id="rId1"\/><sheet name="Summary" sheetId="2" r:id="rId2"\/>/)
  assert.match(book, /<calcPr fullCalcOnLoad="1"\/>/)
  assert.match(text(parts, 'xl/_rels/workbook.xml.rels'), /Target="worksheets\/sheet2.xml"/)
  assert.match(text(parts, '[Content_Types].xml'), /\/xl\/worksheets\/sheet2.xml/)
  // The formula is stored with its result; Excel still calculates on open.
  assert.match(text(parts, 'xl/worksheets/sheet2.xml'), /<c r="B2" s="2"><f>SUMIF\(Orders!C2:C7,A2,Orders!G2:G7\)<\/f><v>2970000<\/v><\/c>/)
  const values = [undefined, 2970000, 7040000, 10010000]
  assert.deepEqual(readRows(bytes, 'xlsx', { sheet: 'Summary' }), summary.map((row, i) => row.map(cell => typeof cell === 'object' ? { formula: cell.formula, value: values[i] } : cell)))
  const back = readRows(bytes, 'xlsx', { sheet: 'Orders' })
  assert.equal(back[1][1], '2026-12-01')
  assert.deepEqual(back[1][5], { formula: 'D2*E2*0.1', value: 90000 })
  assert.deepEqual(back[1][6], { formula: 'D2*E2+F2', value: 990000 })
})

test('a workbook without formulas does not ask Excel to recalculate', () => {
  assert.doesNotMatch(text(unpack(one([['a', 1]])), 'xl/workbook.xml'), /calcPr/)
})

test('write_xlsx takes sheets, and read_rows shows the formulas it wrote', async () => {
  const files = new Map()
  const api = {
    exists: path => files.has(path),
    read: path => Buffer.from(files.get(path)).toString('base64'),
    write: (path, value) => (files.set(path, value), { path, bytes: value.length }),
  }
  const tools = makeTools(s => new Uint8Array(Buffer.from(s, 'base64')))
  const call = (name, args) => tools.find(tool => tool.name === name).run(args, { files: api })
  await call('write_xlsx', { output: 'r.xlsx', sheets: [{ name: 'Orders', rows: orders, formats }, { name: 'Summary', rows: summary }] })
  const result = JSON.parse(await call('read_rows', { path: 'r.xlsx', sheet: 'Summary' }))
  assert.deepEqual(result.rows[1][1], { formula: 'SUMIF(Orders!C2:C7,A2,Orders!G2:G7)', value: 2970000 })
  assert.deepEqual(result.sheets, [{ name: 'Orders' }, { name: 'Summary' }])
  const schema = tools.find(tool => tool.name === 'write_xlsx').input
  assert.deepEqual(schema.required, ['output', 'sheets'])
  assert.equal(schema.properties.sheets.maxItems, 20)
  const cell = schema.properties.sheets.items.properties.rows.items.items
  assert.ok(cell.oneOf.some(option => option.required?.includes('formula')))
})

test('refuses formulas outside the allowlist and names the cell', () => {
  const bad = [
    'HYPERLINK("http://x")', 'INDIRECT("A1")', '[ext]Sheet1!A1', "cmd|' /c calc'!A0", 'Missing!A1', "'No such'!A1",
    'WEBSERVICE("http://x")', 'Total*2', 'SUM(A1,Name)', '@A1', 'A1|B1', 'SUM(A1', 'SUM(A1))', 'A1 B1', '1+', '"open',
    'SUM()', 'ROUND(A1)', 'IF(A1)', 'A1:', 'XFE1', 'A0', 'A1048577', '{1,2}', 'A1#', 'SUM(A1:B)', 'LEN(A1)', 'Data!A1:Missing!A2',
    'x'.repeat(2001), `"${'a'.repeat(256)}"`, 'A1;B1', "'Data'A1", 'A1\nB1',
  ]
  for (const formula of bad) {
    assert.throws(() => one([['x', { formula }]]), /Cell B1 on sheet "Data".*formula/, formula)
  }
  assert.throws(() => one([['x'], [1, { formula: 'A1&A2' }, { formula: 'HYPERLINK("u")' }]]), /Cell C2 on sheet "Data"/)
  for (const cell of [{ formula: true }, { formula: '' }, { formula: ' ' }, { formula: 'A1', extra: 1 }, {}, []]) {
    assert.throws(() => one([[cell]]), /Cell A1/)
  }
})

test('accepts the allowed formula syntax, tidied: capitals, no spaces, no leading =', () => {
  const cases = {
    'SUM(A1:A9)': 'SUM(A1:A9)', '=SUM($A$1:B9)': 'SUM($A$1:B9)', 'sum(a:a)': 'SUM(A:A)', 'A1 + B1 * 2 ^ 2 - 3 / 4': 'A1+B1*2^2-3/4',
    "'Order list'!A1+Data!$B$2": "'Order list'!A1+Data!$B$2", "SUM('Order list'!A1:B2)": "SUM('Order list'!A1:B2)",
    'A1&" kg"&"say ""hi"""': 'A1&" kg"&"say ""hi"""', 'A1=B1': 'A1=B1', 'A1<>B1': 'A1<>B1', 'A1<=B1': 'A1<=B1', 'A1>=B1': 'A1>=B1', 'A1<B1': 'A1<B1', 'A1>B1': 'A1>B1',
    '10%*A1': '10%*A1', '-A1+(+2)': '-A1+(+2)', 'IF(true,1,FALSE)': 'IF(TRUE,1,FALSE)', '1.5e3+.5': '1.5e3+.5', "SUM('It''s'!A1)": "SUM('It''s'!A1)",
    'IFERROR(A1/B1,0)': 'IFERROR(A1/B1,0)', 'AND(A1>1,OR(B1<2,NOT(C1)))': 'AND(A1>1,OR(B1<2,NOT(C1)))',
    'SUMIFS(A:A,B:B,"x",C:C,">1")': 'SUMIFS(A:A,B:B,"x",C:C,">1")', 'COUNTIFS(A:A,"x",B:B,1)': 'COUNTIFS(A:A,"x",B:B,1)',
    'ROUND(A1,0)+ROUNDUP(A1,1)+ROUNDDOWN(A1,2)+ABS(A1)': 'ROUND(A1,0)+ROUNDUP(A1,1)+ROUNDDOWN(A1,2)+ABS(A1)',
    'COUNT(A1)+COUNTA(A1)+COUNTIF(A1,1)+AVERAGE(A1)+AVERAGEIF(A1,1)+MIN(A1)+MAX(A1)': 'COUNT(A1)+COUNTA(A1)+COUNTIF(A1,1)+AVERAGE(A1)+AVERAGEIF(A1,1)+MIN(A1)+MAX(A1)',
    'XFD1048576': 'XFD1048576', '"a|[b]@"': '"a|[b]@"',
  }
  const sheets = [{ name: 'Data', rows: [['x', ...Object.keys(cases).map(formula => ({ formula }))]] },
    { name: 'Order list', rows: [[1]] }, { name: "It's", rows: [[1]] }]
  const parts = unpack(writeXlsx(sheets))
  const entities = { amp: '&', quot: '"', gt: '>', lt: '<', apos: "'" }
  const written = [...text(parts, 'xl/worksheets/sheet1.xml').matchAll(/<f>(.*?)<\/f>/g)].map(m => m[1].replace(/&(amp|quot|gt|lt|apos);/g, (_, name) => entities[name]))
  assert.deepEqual(written, Object.values(cases))
})

test('date columns store real dates; invalid dates are refused with the cell', () => {
  const parts = unpack(one([['When', 'Rate', 'Code'], ['2026-12-01', 0.1, '007'], ['2024-02-29', 0.255, 12]], ['date', 'percent', 'text']))
  const sheet = text(parts, 'xl/worksheets/sheet1.xml'), styles = text(parts, 'xl/styles.xml')
  assert.match(sheet, /<c r="A2" s="(\d+)"><v>46357<\/v><\/c>/)
  assert.match(sheet, /<c r="A3" s="\d+"><v>45351<\/v><\/c>/)
  const dateStyle = /<c r="A2" s="(\d+)"/.exec(sheet)[1]
  const xfs = [...styles.match(/<cellXfs[^>]*>(.*)<\/cellXfs>/s)[1].matchAll(/<xf [^>]*>/g)].map(m => m[0])
  assert.match(xfs[dateStyle], /numFmtId="(\d+)"/)
  const id = /numFmtId="(\d+)"/.exec(xfs[dateStyle])[1]
  assert.match(styles, new RegExp(`<numFmt numFmtId="${id}" formatCode="yyyy-mm-dd"/>`))
  // Percent keeps the fraction; the column needs one decimal for 0.255. Text stays text, a number becomes its digits.
  const percent = /<c r="B2" s="(\d+)"><v>0.1<\/v>/.exec(sheet)[1]
  assert.match(xfs[percent], /numFmtId="166"/)
  assert.match(styles, /<numFmt numFmtId="166" formatCode="0\.0%"\/>/)
  assert.match(sheet, /<c r="C2" s="\d+" t="inlineStr"><is><t xml:space="preserve">007<\/t>/)
  assert.match(sheet, /<c r="C3" s="\d+" t="inlineStr"><is><t xml:space="preserve">12<\/t>/)
  assert.deepEqual(readRows(writeXlsx([{ name: 'D', rows: [['2026-12-01', '1900-03-01', '9999-12-31']], formats: ['date', 'date', 'date'] }]), 'xlsx'), [['2026-12-01', '1900-03-01', '9999-12-31']])
  for (const [value, cell] of [['2026-02-30', 'A2'], ['2026-13-01', 'A2'], ['01/12/2026', 'A2'], ['2026-1-1', 'A2'], ['tomorrow', 'A2'], [46000, 'A2'], ['1899-12-31', 'A2'], ['2026-12-01T10:00', 'A2']]) {
    assert.throws(() => one([['When'], [value]], ['date']), new RegExp(`Cell ${cell} on sheet "Data".*YYYY-MM-DD`), String(value))
  }
})

test('number, integer and money formats; whole-number columns refuse fractions', () => {
  const parts = unpack(one([['a', 'b', 'c', 'd'], [1, 1250000, 1250000, 2.5], [1.25, 3, 4, 'n/a'], [{ formula: 'A2+A3' }, { formula: 'B2+B3' }, { formula: 'C2/3' }, null]], ['number', 'integer', 'money', 'percent']))
  const sheet = text(parts, 'xl/worksheets/sheet1.xml'), styles = text(parts, 'xl/styles.xml')
  const xfs = [...styles.match(/<cellXfs[^>]*>(.*)<\/cellXfs>/s)[1].matchAll(/<xf [^>]*>/g)].map(m => m[0])
  const fmt = ref => { const s = new RegExp(`<c r="${ref}" s="(\\d+)"`).exec(sheet)?.[1]; return s === undefined ? 0 : /numFmtId="(\d+)"/.exec(xfs[s])[1] }
  assert.equal(fmt('B2'), '3'); assert.equal(fmt('C2'), '3'); assert.equal(fmt('B4'), '3')
  assert.equal(fmt('A2'), '3'); assert.notEqual(fmt('A3'), '3'); assert.equal(fmt('D2'), '9')
  assert.match(styles, /formatCode="#,##0\.00"/)
  assert.equal(fmt('D3'), 0)
  assert.throws(() => one([['m'], [2.5]], ['money']), /Cell A2 on sheet "Data".*whole/)
  assert.throws(() => one([['m'], [2.5]], ['integer']), /Cell A2 on sheet "Data".*whole/)
})

test('formats must match the columns and use the known names', () => {
  for (const formats of [['currency'], 'money', [1], ['money', 'money', 'money']]) {
    assert.throws(() => one([['a', 'b'], [1, 2]], formats), /format/i)
  }
  assert.doesNotThrow(() => one([['a', 'b'], [1, 2]], [null, 'money']))
  assert.doesNotThrow(() => one([['a', 'b'], [1, 2]], []))
})

test('sheet names and counts are checked', () => {
  const rows = [['a']]
  const make = (...names) => writeXlsx(names.map(name => ({ name, rows })))
  for (const name of ['', '  ', 'a'.repeat(32), 'a[b', 'a]b', 'a:b', 'a*b', 'a?b', 'a/b', 'a\\b', "'Quote", "Quote'", 5, undefined, 'tab\tname']) {
    assert.throws(() => make(name), /sheet name/i, String(name))
  }
  assert.throws(() => make('Data', 'data'), /twice|unique|already/i)
  assert.throws(() => writeXlsx([]), /1 to 20 sheets/)
  assert.throws(() => make(...Array.from({ length: 21 }, (_, i) => `S${i}`)), /1 to 20 sheets/)
  assert.doesNotThrow(() => make(...Array.from({ length: 20 }, (_, i) => `S${i}`), ))
  assert.doesNotThrow(() => make('a'.repeat(31), "Mario's & <Co> \"x\""))
  assert.deepEqual(readRows(make('Q & A "1"', 'b'), 'xlsx', { sheet: 'Q & A "1"' }), rows)
  assert.throws(() => writeXlsx([{ name: 'a', rows: [] }]), /rows/)
  assert.throws(() => writeXlsx([{ name: 'a' }]), /rows/)
  assert.throws(() => writeXlsx('x'), /1 to 20 sheets/)
})

test('row and cell limits apply to the whole workbook', () => {
  const sheet = (name, n) => ({ name, rows: Array(n).fill(['a']) })
  assert.doesNotThrow(() => writeXlsx([sheet('a', 2500), sheet('b', 2500)]))
  assert.throws(() => writeXlsx([sheet('a', 2500), sheet('b', 2501)]), /5,000 rows/)
  const wide = name => ({ name, rows: Array(6).fill(Array(10_000).fill('a')) })
  assert.doesNotThrow(() => writeXlsx([wide('a')]))
  assert.throws(() => writeXlsx([wide('a'), wide('b')]), /100,000 cells/)
})

test('each sheet gets its own heading row, frozen; formulas count as 12 characters wide', () => {
  const parts = unpack(writeXlsx([
    { name: 'A', rows: [['x', 'y'], [1, { formula: 'A2' }]] },
    { name: 'B', rows: [[1, 2]] },
  ]))
  const a = text(parts, 'xl/worksheets/sheet1.xml'), b = text(parts, 'xl/worksheets/sheet2.xml')
  assert.match(a, /<c r="A1" s="1" t="inlineStr">/)
  assert.match(a, /<pane ySplit="1"/)
  assert.match(a, /<col min="2" max="2" width="15" customWidth="1"\/>/)
  assert.doesNotMatch(b, /pane|s="1"/)
})

test('read_rows output can be written back: dates are YYYY-MM-DD text and formula cells may carry a value', async () => {
  const files = new Map()
  const api = {
    exists: path => files.has(path),
    read: path => Buffer.from(files.get(path)).toString('base64'),
    write: (path, value) => (files.set(path, value), { path, bytes: value.length }),
  }
  const tools = makeTools(s => new Uint8Array(Buffer.from(s, 'base64')))
  const tool = name => tools.find(item => item.name === name)
  const call = (name, args) => tool(name).run(args, { files: api })
  assert.match(tool('read_rows').description, /date.*YYYY-MM-DD/i)
  await call('write_xlsx', { output: 'a.xlsx', sheets: [{ name: 'S', rows: [['Day', 'n', 'twice'], ['2026-12-01', 4, { formula: 'B2*2' }]], formats: ['date'] }] })
  const { rows } = JSON.parse(await call('read_rows', { path: 'a.xlsx' }))
  assert.deepEqual(rows[1], ['2026-12-01', 4, { formula: 'B2*2', value: 8 }])
  // The schema accepts a formula cell with a value, as read_rows returns it, and the value is not trusted.
  const cell = tool('write_xlsx').input.properties.sheets.items.properties.rows.items.items
  const formulaCell = cell.oneOf.find(option => option.required?.includes('formula'))
  assert.deepEqual(Object.keys(formulaCell.properties).sort(), ['formula', 'value'])
  assert.deepEqual(formulaCell.properties.value.type.slice().sort(), ['boolean', 'number', 'string'])
  rows[1][2].value = 999
  await call('write_xlsx', { output: 'b.xlsx', sheets: [{ name: 'S', rows, formats: ['date'] }] })
  assert.deepEqual(JSON.parse(await call('read_rows', { path: 'b.xlsx' })).rows, [['Day', 'n', 'twice'], ['2026-12-01', 4, { formula: 'B2*2', value: 8 }]])
})

// The number format code a written cell shows with, from styles.xml.
const formatCode = (parts, ref) => {
  const sheet = text(parts, 'xl/worksheets/sheet1.xml'), styles = text(parts, 'xl/styles.xml')
  const xfs = [...styles.match(/<cellXfs[^>]*>(.*)<\/cellXfs>/s)[1].matchAll(/<xf [^>]*>/g)].map(m => m[0])
  const style = new RegExp(`<c r="${ref}" s="(\\d+)"`).exec(sheet)[1]
  const id = /numFmtId="(\d+)"/.exec(xfs[style])[1]
  const custom = new RegExp(`<numFmt numFmtId="${id}" formatCode="([^"]*)"`).exec(styles)
  return custom ? custom[1] : { 9: '0%', 10: '0.00%' }[id]
}

test('a percent column shows as many decimals as its values need, up to two', () => {
  const cases = [
    [[0.1, 0.08], '0%'],
    [[0.025, 0.1], '0.0%'],
    [[0.1275], '0.00%'],
    [[0.07], '0%'],
    [[0.123456], '0.00%'],
    [[0.1, 0.1275, 0.025], '0.00%'],
    [[0, 1.5], '0%'],
  ]
  for (const [values, code] of cases) {
    const bytes = one([['Rate'], ...values.map(value => [value])], ['percent'])
    const parts = unpack(bytes)
    values.forEach((_, i) => assert.equal(formatCode(parts, `A${i + 2}`), code, `${values} row ${i + 2}`))
    assert.deepEqual(readRows(bytes, 'xlsx'), [['Rate'], ...values.map(value => [value])])
  }
})

test('percent decimals follow each column, text and formula results', () => {
  const rows = [['A', 'B', 'C'], [0.1, 0.025, 0.1], [0.2, 'n/a', { formula: 'A2/8' }], [{ formula: 'A2*0.5' }, 0.1, null]]
  const parts = unpack(one(rows, ['percent', 'percent', 'percent']))
  // A: the literals are whole percents and A2*0.5 is 5%; C: A2/8 = 0.0125 needs two decimals.
  for (const ref of ['A2', 'A3', 'A4']) assert.equal(formatCode(parts, ref), '0%')
  for (const ref of ['B2', 'B4']) assert.equal(formatCode(parts, ref), '0.0%')
  for (const ref of ['C2', 'C3']) assert.equal(formatCode(parts, ref), '0.00%')
  // A formula whose result is unknown is left out of the choice but still gets the column's format.
  const open = unpack(one([['Rate'], [0.025], [{ formula: '1/0' }]], ['percent']))
  assert.equal(formatCode(open, 'A2'), '0.0%')
})

test('a sheet with a heading row and data gets an autoFilter over every used column, after sheetData', () => {
  const rows = [['A', 'B', 'C', 'D'], ...Array.from({ length: 12 }, (_, i) => [i, 'x', 1]), [1, 2, 3, 4]]
  const sheet = text(unpack(one(rows)), 'xl/worksheets/sheet1.xml')
  assert.match(sheet, /<\/sheetData><autoFilter ref="A1:D14"\/><\/worksheet>$/)
  assert.equal(sheet.match(/<autoFilter /g).length, 1)
})

test('no autoFilter for a sheet with only a heading row, or with no heading row', () => {
  const parts = unpack(writeXlsx([
    { name: 'Only', rows: [['a', 'b']] },
    { name: 'Numbers', rows: [[1, 2], [3, 4]] },
  ]))
  assert.doesNotMatch(text(parts, 'xl/worksheets/sheet1.xml'), /autoFilter/)
  assert.doesNotMatch(text(parts, 'xl/worksheets/sheet2.xml'), /autoFilter/)
  assert.doesNotMatch(text(parts, 'xl/workbook.xml'), /definedName/)
})

test('the _FilterDatabase name quotes the sheet and escapes an apostrophe and an ampersand', () => {
  const book = text(unpack(writeXlsx([{ name: "Bob's & Co", rows: [['a', 'b'], [1, 2], [3, 4]] }])), 'xl/workbook.xml')
  assert.match(book, /<sheets>.*<\/sheets><definedNames><definedName name="_xlnm\._FilterDatabase" localSheetId="0" hidden="1">&apos;Bob&apos;&apos;s &amp; Co&apos;!\$A\$1:\$B\$3<\/definedName><\/definedNames>/)
})

test('each sheet with a filter has its own _FilterDatabase name and the right localSheetId', () => {
  const parts = unpack(writeXlsx([
    { name: 'One', rows: [['a'], [1]] },
    { name: 'Plain', rows: [[1, 2]] },
    { name: 'Three', rows: [['a', 'b', 'c'], [1, 2, 3], [4, 5, 6]], formats: [null, null, null] },
  ]))
  const book = text(parts, 'xl/workbook.xml')
  assert.deepEqual(book.match(/<definedName [^>]*>[^<]*<\/definedName>/g), [
    '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">&apos;One&apos;!$A$1:$A$2</definedName>',
    '<definedName name="_xlnm._FilterDatabase" localSheetId="2" hidden="1">&apos;Three&apos;!$A$1:$C$3</definedName>',
  ])
  assert.match(text(parts, 'xl/worksheets/sheet1.xml'), /<autoFilter ref="A1:A2"\/>/)
  assert.doesNotMatch(text(parts, 'xl/worksheets/sheet2.xml'), /autoFilter/)
  assert.match(text(parts, 'xl/worksheets/sheet3.xml'), /<autoFilter ref="A1:C3"\/>/)
  assert.match(book, /<\/definedNames><calcPr|<\/definedNames><\/workbook>/)
})

import { test } from 'node:test'
import assert from 'node:assert/strict'
import { readRows } from '../dev.openagentd/_sheet.ts'
import { pack } from '../dev.openagentd/_archive.ts'

// read_rows with a start and count must return what a read of the whole sheet holds for those rows. The
// reader does not parse the rows before `start` or after the window, so these compare it with the whole.

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const pkg = 'http://schemas.openxmlformats.org/package/2006/relationships'

// A workbook whose only sheet is `sheet` (the whole worksheet XML), with shared strings when `strings` is given.
function book(sheet, { strings, p = '' } = {}) {
  const ns = p ? `xmlns:${p.slice(0, -1)}` : 'xmlns'
  const parts = new Map([
    ['[Content_Types].xml', Buffer.from('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')],
    ['_rels/.rels', Buffer.from(`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)],
    ['xl/_rels/workbook.xml.rels', Buffer.from(`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/s1.xml"/><Relationship Id="rId3" Type="${rel}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`)],
    ['xl/workbook.xml', Buffer.from(`<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`)],
    ['xl/worksheets/s1.xml', Buffer.from(sheet.replaceAll('{ns}', ns).replaceAll('{main}', main))],
  ])
  if (strings) parts.set('xl/sharedStrings.xml', Buffer.from(`<sst xmlns="${main}">${strings}</sst>`))
  return pack(parts)
}

const sheet = (rows, { p = '', before = '', after = '' } = {}) =>
  `<${p}worksheet {ns}="{main}">${before}<${p}sheetData>${rows}</${p}sheetData>${after}</${p}worksheet>`

// What the whole sheet holds for rows start..start+count-1, as read_rows returns it: no trailing empty rows.
function expected(bytes, start, count) {
  const rows = readRows(bytes, 'xlsx').slice(start - 1, start - 1 + count)
  while (rows.length && rows[rows.length - 1].every(value => value === null || value === '')) rows.pop()
  return rows
}

function same(bytes, last) {
  for (let start = 1; start <= last; start++) {
    for (const count of [1, 2, 3, 7, 5000]) {
      assert.deepEqual(readRows(bytes, 'xlsx', { start, count }), expected(bytes, start, count), `start ${start}, count ${count}`)
      if (count === 5000) assert.deepEqual(readRows(bytes, 'xlsx', { start }), expected(bytes, start, count), `start ${start}`)
    }
  }
}

const text = (ref, value) => `<c${ref ? ` r="${ref}"` : ''} t="inlineStr"><is><t>${value}</t></is></c>`
const number = (ref, value) => `<c${ref ? ` r="${ref}"` : ''}><v>${value}</v></c>`

test('a window of rows numbered with r is what the whole sheet holds, with gaps, empty rows and rows at the end', () => {
  const rows = [1, 2, 4, 5, 9, 10, 11, 14].map(n => n === 5 ? `<row r="5"/>` : n === 10 ? `<row r="10" ht="15"><c r="A10"/></row>` : `<row r="${n}" spans="1:2">${text(`A${n}`, `a${n}`)}${number(`C${n}`, n)}</row>`).join('')
  const bytes = book(sheet(rows))
  same(bytes, 17)
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 9, count: 4 }), [['a9', null, 9], [null], ['a11', null, 11]])
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 13, count: 5 }), [[], ['a14', null, 14]])
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 15, count: 3 }), [])
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 5000, count: 3 }), [])
})

test('a window of rows with no r counts them in order, and so do rows that mix numbered and unnumbered', () => {
  const plain = [1, 2, 3, 4, 5, 6, 7, 8].map(n => `<row>${text('', `t${n}`)}${n % 3 ? number('', n) : '<c/>'}</row>`).join('')
  same(book(sheet(plain)), 10)
  const mixed = `<row>${text('', 'one')}</row><row r="3">${text('', 'three')}</row><row>${text('', 'four')}</row><row/><row r="7">${text('', 'seven')}</row><row>${text('', 'eight')}</row>`
  const bytes = book(sheet(mixed))
  same(bytes, 10)
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 4, count: 4 }), [['four'], [], [], ['seven']])
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 8, count: 2 }), [['eight']])
})

test('a window reads shared strings, a sheet with a prefix, single quotes and the parts around the rows', () => {
  const strings = Array.from({ length: 12 }, (_, n) => `<si><t>s${n}</t></si>`).join('')
  const rows = Array.from({ length: 12 }, (_, n) => `<row r='${n + 1}'><c r='A${n + 1}' t='s'><v>${n}</v></c><c r='B${n + 1}'><v>${n * 2}</v></c></row>`).join('')
  const around = { before: '<sheetPr/><dimension ref="A1:B12"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><cols><col min="1" max="2" width="9"/></cols>', after: '<mergeCells count="0"/><pageMargins left="1" right="1" top="1" bottom="1" header="1" footer="1"/>' }
  same(book(sheet(rows, around), { strings }), 14)
  const prefixed = Array.from({ length: 12 }, (_, n) => `<x:row r="${n + 1}"><x:c r="A${n + 1}" t="inlineStr"><x:is><x:t>p${n}</x:t></x:is></x:c></x:row>`).join('')
  const bytes = book(`<x:worksheet xmlns:x="${main}"><x:sheetData>${prefixed}</x:sheetData></x:worksheet>`)
  same(bytes, 14)
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 5, count: 2 }), [['p4'], ['p5']])
})

test('a sheet of several slices of XML gives the same window wherever it starts', () => {
  const rows = Array.from({ length: 3000 }, (_, n) => `<row r="${n + 1}">${text(`A${n + 1}`, `${n + 1} ${'x'.repeat(150)}`)}${number(`B${n + 1}`, n)}</row>`).join('')
  const bytes = book(sheet(rows))
  const whole = readRows(bytes, 'xlsx')
  assert.equal(whole.length, 3000)
  for (const [start, count] of [[1, 10], [1, 3000], [1000, 1], [1500, 1000], [2991, 10], [3000, 5], [3001, 5], [2990, 5000]]) {
    assert.deepEqual(readRows(bytes, 'xlsx', { start, count }), whole.slice(start - 1, start - 1 + count), `start ${start}, count ${count}`)
  }
})

test('a read without count still refuses more than 5,000 rows after the start, and with count the rows outside it are not read', () => {
  const rows = Array.from({ length: 5002 }, (_, n) => `<row r="${n + 1}">${number(`A${n + 1}`, n)}</row>`).join('')
  const bytes = book(sheet(rows))
  assert.throws(() => readRows(bytes, 'xlsx'), /5,000/)
  assert.throws(() => readRows(bytes, 'xlsx', { start: 2 }), /5,000/)
  assert.equal(readRows(bytes, 'xlsx', { start: 3 }).length, 5000)
  assert.equal(readRows(bytes, 'xlsx', { start: 4 }).length, 4999)
  assert.equal(readRows(bytes, 'xlsx', { start: 1, count: 5000 }).length, 5000)
})

test('rows outside the window are not checked, but a damaged row inside it, or any row when the window is not limited, is', () => {
  const bad = '<c t="e2"><v>1</v></c>' // a cell type that is not supported
  const rows = `<row r="1">${number('A1', 1)}</row><row r="2">${bad}</row><row r="3">${number('A3', 3)}</row><row r="4">${bad}</row>`
  const bytes = book(sheet(rows))
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 3, count: 1 }), [[3]])
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 1, count: 1 }), [[1]])
  assert.throws(() => readRows(bytes, 'xlsx', { start: 2, count: 1 }), /not supported/)
  assert.throws(() => readRows(bytes, 'xlsx', { start: 3, count: 2 }), /not supported/)
  assert.throws(() => readRows(bytes, 'xlsx'), /not supported/)
})

test('XML the reader cannot skip through quickly is still read from the top: comments, CDATA and bad row numbers', () => {
  const row = n => `<row r="${n}">${number(`A${n}`, n)}</row>`
  const commented = book(sheet(`${row(1)}<!-- <row r="2"> -->${row(2)}${row(3)}`))
  assert.deepEqual(readRows(commented, 'xlsx', { start: 2, count: 2 }), [[2], [3]])
  const cdata = book(sheet(`${row(1)}<row r="2"><c r="A2" t="inlineStr"><is><t><![CDATA[<row r="3">]]></t></is></c></row>${row(3)}`))
  assert.deepEqual(readRows(cdata, 'xlsx', { start: 2, count: 2 }), [['<row r="3">'], [3]])
  for (const rows of [`${row(2)}${row(1)}`, `${row(1)}<row r="x">${number('A2', 1)}</row>`, `${row(1)}<row r="0"/>`, `${row(3)}${row(3)}`]) {
    assert.throws(() => readRows(book(sheet(rows)), 'xlsx', { start: 3, count: 1 }), /numbered/)
  }
})

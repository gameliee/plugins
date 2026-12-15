// Hostile files: work stays proportional to the size of the file. A check runs on input that takes seconds
// without the limit and a few milliseconds with it, so the bounds are generous.
import assert from 'node:assert/strict'
import { test } from 'node:test'
import { crc32, deflateRawSync } from 'node:zlib'
import { pack, unpack } from '../dev.openagentd/_archive.ts'
import { apply, docxText, fillDocx } from '../dev.openagentd/_docx.ts'
import { chartData, chartsOf } from '../dev.openagentd/_chart.ts'
import { fillPptx } from '../dev.openagentd/_pptx.ts'
import { readRows } from '../dev.openagentd/_sheet.ts'
import { encode } from '../dev.openagentd/_xml.ts'
import { chart, docxBody, docxCharts, pptx, ser, shape, wordChart, workbook } from './files.mjs'

const BOUND = 400 // milliseconds

function within(run) {
  const start = performance.now()
  let result, error
  try { result = run() } catch (e) { error = e }
  const ms = performance.now() - start
  assert.ok(ms < BOUND, `took ${Math.round(ms)} ms`)
  return { result, error }
}

// Work on 4n against n, best of three runs each: about 4 when linear, about 16
// when quadratic. A ratio holds on a slow runner, where a fixed bound does not.
function linear(make, run) {
  const best = input => Math.min(...[0, 1, 2].map(() => { const t = performance.now(); run(input); return performance.now() - t }))
  const small = make(10000), big = make(40000)
  run(small)
  const ratio = best(big) / best(small)
  assert.ok(ratio < 8, `4x the input took ${ratio.toFixed(1)}x the time`)
}

// The file with parts replaced (or added) by text.
function swap(file, parts) {
  const all = unpack(file)
  for (const [path, text] of Object.entries(parts)) all.set(path, encode(text))
  return pack(all)
}

const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

test('a long number in a cell is refused at once', () => {
  const sheet = text => swap(workbook([{ name: 'S', rows: [[1]] }]), { 'xl/worksheets/sheet1.xml': `<worksheet xmlns="${main}"><sheetData><row r="1"><c r="A1"><v>${text}</v></c></row></sheetData></worksheet>` })
  const { error } = within(() => readRows(sheet('1'.repeat(60000) + 'x'), 'xlsx'))
  assert.match(error.message, /number is not valid/)
  assert.deepEqual(readRows(sheet('  -12.50e1 '), 'xlsx'), [[-125]])
  assert.deepEqual(readRows(sheet('.5'), 'xlsx'), [[0.5]])
  for (const bad of ['.', 'e5', '+', '1e', '1.2.3', '--1', '1'.repeat(65)]) assert.throws(() => readRows(sheet(bad), 'xlsx'), /number is not valid|Check/)
})

test('a long number format code is not a date format and costs no time', () => {
  const book = code => swap(workbook([{ name: 'S', rows: [[1]] }]), {
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${main}"><sheetData><row r="1"><c r="A1" s="0"><v>45000</v></c></row></sheetData></worksheet>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml': `<styleSheet xmlns="${main}"><numFmts count="1"><numFmt numFmtId="164" formatCode="${code}"/></numFmts><cellXfs count="1"><xf numFmtId="164"/></cellXfs></styleSheet>`,
  })
  within(() => readRows(book('['.repeat(60000)), 'xlsx'))
  assert.deepEqual(readRows(book('yyyy-mm-dd'), 'xlsx'), [['2023-03-15']])
  assert.deepEqual(readRows(book('[Red]dd/mm/yyyy'), 'xlsx'), [['15/03/2023'.length ? '2023-03-15' : '']])
  assert.deepEqual(readRows(book('[h]:mm'), 'xlsx'), [[45000]])
})

test('a part that is not filled is searched for placeholders in linear time', () => {
  const file = swap(docxBody('<w:p><w:r><w:t>x</w:t></w:r></w:p>'), { 'word/other.xml': '<'.repeat(100000) })
  const { error } = within(() => fillDocx(file, { a: 'x' }))
  assert.match(error.message, /no placeholder/)
  // A placeholder split by markup in a part that is not filled is still found.
  const split = swap(docxBody('<w:p><w:r><w:t>{{a}}</w:t></w:r></w:p>'), { 'word/footnotes.xml': '<w:p><w:r><w:t>{{na</w:t></w:r><w:r><w:t>me}}</w:t></w:r></w:p>' })
  assert.throws(() => fillDocx(split, { a: 'x' }), /footnotes\.xml/)
})

test('apply puts every edit in place in one pass', () => {
  assert.equal(apply('0123456789', 0, [{ from: 6, to: 8, text: 'B' }, { from: 1, to: 3, text: 'A' }, { from: 1, to: 1, text: '<' }, { from: 10, to: 10, text: '!' }]), '0<A345B89!')
  assert.equal(apply('abcdef', 10, [{ from: 12, to: 13, text: 'X' }]), 'abXdef')
  assert.equal(apply('abc', 0, []), 'abc')
  const xml = '<w:p><w:r><w:t>{{a}}</w:t></w:r></w:p>'.repeat(40000)
  const edits = []
  for (let i = xml.indexOf('{{a}}'); i >= 0; i = xml.indexOf('{{a}}', i + 1)) edits.push({ from: i, to: i + 5, text: 'v' })
  const { result } = within(() => apply(xml, 0, edits))
  assert.equal(result, xml.replaceAll('{{a}}', 'v'))
})

test('a paragraph with many breaks and runs is filled in linear time', () => {
  linear(n => docxBody('<w:p>' + '<w:r><w:t>a</w:t><w:tab/></w:r>'.repeat(n) + '</w:p><w:p><w:r><w:t>{{a}}</w:t></w:r></w:p>'), file => fillDocx(file, { a: 'v' }))
  const slide = n => '<a:p>' + '<a:r><a:t>x</a:t></a:r><a:br/>'.repeat(n) + '</a:p>'
  linear(n => pptx([{ shapes: shape('', '{{a}}') + `<p:sp><p:txBody><a:bodyPr/>${slide(n)}</p:txBody></p:sp>` }]), file => fillPptx(file, { a: 'v' }))
})

test('comment ranges that are never closed cost time in proportion to the file', () => {
  const body = Array.from({ length: 8000 }, (_, i) => `<w:commentRangeStart w:id="${i}"/>`).join('') + '<w:p>' + '<w:r><w:t>x</w:t></w:r>'.repeat(8000) + '</w:p>'
  const { result } = within(() => docxText(docxBody(body)))
  assert.equal(result.parts[0].text.length, 8000)
})

test('the text of a comment range is read up to the comment range end, at most 500 characters', () => {
  const run = s => `<w:r><w:t>${s}</w:t></w:r>`
  const comments = `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${['1', '2', '3'].map(id => `<w:comment w:id="${id}" w:author="A"><w:p><w:r><w:t>note ${id}</w:t></w:r></w:p></w:comment>`).join('')}</w:comments>`
  const body = `<w:p>${run('before ')}<w:commentRangeStart w:id="1"/>${run('one')}<w:commentRangeStart w:id="2"/>${run(' two')}<w:commentRangeEnd w:id="1"/>${run(' after')}</w:p>` +
    `<w:p><w:commentRangeStart w:id="3"/>${run('y'.repeat(900))}</w:p><w:p>${run('end')}<w:commentRangeEnd w:id="2"/></w:p>`
  const { comments: out } = docxText(swap(docxBody(body), { 'word/comments.xml': comments }))
  assert.deepEqual(out.map(c => c.text), ['note 1', 'note 2', 'note 3'])
  assert.equal(out[0].on, 'one two')
  assert.equal(out[1].on, 'two after\n' + 'y'.repeat(490) + '…') // ends in the next paragraph, cut at 500
  assert.equal(out[2].on, 'y'.repeat(500) + '…') // never ends: to the end of the part
})

// A series whose cached categories and values both say 100,000 points.
const bigSeries = n => ser('s', [], []).replaceAll('<c:ptCount val="0"/>', '<c:ptCount val="100000"/>').repeat(n)

test('a chart with too many series or points is left out and costs little', () => {
  const wide = chart(undefined, ['c:barChart', bigSeries(800)])
  const file = docxCharts(wordChart(1), [wide])
  assert.equal(within(() => docxText(file)).result.parts.length, 0)
  assert.throws(() => chartData(wide), /chart/)
  assert.throws(() => chartData(chart(undefined, ['c:barChart', bigSeries(2)])), /chart/) // 200,000 categories in all
  assert.equal(within(() => chartData(chart(undefined, ['c:barChart', bigSeries(1)]))).result.series[0].values.length, 100000)
  const sparse = ser('a', ['x', 'y'], [1, null]).replace('<c:ptCount val="2"/>', '<c:ptCount val="40000"/>')
  const { series } = within(() => chartData(chart(undefined, ['c:barChart', sparse]))).result
  assert.deepEqual([series[0].categories.length, series[0].values.length], [40000, 2])
  assert.equal(chartData(chart(undefined, ['c:barChart', ser('a', ['x'], [1]).repeat(50)])).series.length, 50)
  assert.throws(() => chartData(chart(undefined, ['c:barChart', ser('a', ['x'], [1]).repeat(51)])), /chart/)
})

test('charts are built only while the text budget lasts', () => {
  const big = chart(undefined, ['c:barChart', ser('a', ['c'.repeat(150000)], [1])])
  const parts = unpack(docxCharts(wordChart(1), [big, big.replace('<c:v>a</c:v>', '<c:v>b</c:v>'), big.replace('<c:v>a</c:v>', '<c:v>c</c:v>')]))
  assert.equal(chartsOf(parts, 'word/document.xml', ['rIdC1', 'rIdC2', 'rIdC3']).length, 3)
  // The second chart is the first that does not fit in 200,000 characters; the third is not built.
  assert.equal(chartsOf(parts, 'word/document.xml', ['rIdC1', 'rIdC2', 'rIdC3'], 200000).length, 2)
})

test('a CSV cell too large for a spreadsheet gets a clear message, and quotes still work', () => {
  const csv = text => readRows(new Uint8Array(Buffer.from(text)), 'csv')
  assert.throws(() => csv('"' + 'a'.repeat(100000) + '"\n'), /A cell in this CSV is larger than 32,767 characters/)
  assert.throws(() => csv('"' + '""'.repeat(40000) + '"\n'), /larger than/)
  assert.throws(() => csv('a'.repeat(40000) + '\n'), /larger than/)
  assert.equal(csv('"' + 'a'.repeat(32767) + '"\n')[0][0].length, 32767)
  assert.throws(() => csv('a,"b\nc,d\n'), /Check the quotes in CSV row 1/)
  assert.throws(() => csv('a\n"b"c\n'), /Check the quotes in CSV row 2/)
  assert.deepEqual(csv('"say ""hi""",x\r\n"two\nlines",y\r\n,\nx,\n'), [['say "hi"', 'x'], ['two\nlines', 'y'], ['', ''], ['x', '']])
  assert.deepEqual(csv('a,b,'), [['a', 'b', '']])
})

// A ZIP with one deflated part, built here so that it can hold more than pack allows.
function archive(name, data) {
  const payload = deflateRawSync(data), filename = Buffer.from(name)
  const local = Buffer.alloc(30), central = Buffer.alloc(46), end = Buffer.alloc(22)
  local.writeUInt32LE(0x04034b50); local[4] = 20; local[8] = 8
  local.writeUInt32LE(crc32(data), 14); local.writeUInt32LE(payload.length, 18); local.writeUInt32LE(data.length, 22); local.writeUInt16LE(filename.length, 26)
  central.writeUInt32LE(0x02014b50); local.copy(central, 6, 4, 30)
  const body = Buffer.concat([local, filename, payload])
  end.writeUInt32LE(0x06054b50); end[8] = end[10] = 1
  end.writeUInt32LE(central.length + filename.length, 12); end.writeUInt32LE(body.length, 16)
  return new Uint8Array(Buffer.concat([body, central, filename, end]))
}

test('a package expands to at most 16 MiB, and a relationship list to at most 8 MiB', () => {
  const MiB = 1 << 20
  assert.equal(unpack(archive('a.bin', Buffer.alloc(15 * MiB))).get('a.bin').length, 15 * MiB)
  assert.throws(() => unpack(archive('a.bin', Buffer.alloc(17 * MiB))), /16 MiB/)
  const rels = n => archive('_rels/.rels', Buffer.from(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${' '.repeat(n)}</Relationships>`))
  assert.equal(unpack(rels(MiB)).size, 1)
  assert.throws(() => unpack(rels(9 * MiB)), /Office file/)
  assert.throws(() => unpack(archive('[Content_Types].xml', Buffer.alloc(9 * MiB, ' '))), /Office file/)
})

test('a sheet of 12,000 rows and about 5 MB still round-trips and reads from its end', () => {
  const rows = Array.from({ length: 12000 }, (_, i) => Array.from({ length: 8 }, (_, c) => c === 0 ? i + 1 : `text ${i} ${c} ${'x'.repeat(30)}`))
  const file = workbook([{ name: 'S', rows }])
  assert.ok(unpack(file).get('xl/worksheets/sheet1.xml').length > 4 << 20)
  assert.deepEqual(readRows(file, 'xlsx', { start: 11999, count: 2 }).map(r => r[0]), [11999, 12000])
  assert.equal(readRows(file, 'xlsx', { count: 5000 }).length, 5000)
})

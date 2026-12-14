import { test } from 'node:test'
import assert from 'node:assert/strict'
import { readRows, writeXlsx } from '../dev.openagentd/_sheet.ts'
import { pack, unpack } from '../dev.openagentd/_archive.ts'
import { workbook as sheets } from './files.mjs'

// The writer takes sheets; most of these tests use one.
const one = rows => writeXlsx([{ name: 'Sheet1', rows }])
const csv = (text, options) => readRows(Buffer.from(text), 'csv', options)

test('CSV preserves non-ASCII text, leading zeros, quoted delimiters, blank fields and multiline records', () => {
  const text = '\uFEFFsku,note,price\r\n001,"Price, ""green""\nred",12000\r\n002,,\r\n'
  assert.deepEqual(csv(text), [['sku', 'note', 'price'], ['001', 'Price, "green"\nred', '12000'], ['002', '', '']])
  assert.deepEqual(csv(text, { start: 2, count: 1 }), [['001', 'Price, "green"\nred', '12000']])
})

test('CSV refuses ambiguous quoting, binary data and invalid ranges', () => {
  for (const text of ['a,"b', 'a"b', '"a"b', 'ab\0']) assert.throws(() => csv(text), /CSV/)
  for (const options of [{ start: 0 }, { count: 5001 }, { count: 0.5 }, { sheet: 'Test' }]) {
    assert.throws(() => csv('a', options))
  }
  assert.throws(() => readRows(new Uint8Array(10 * 1024 * 1024 + 1), 'csv'), /10 MiB/)
})

test('never truncates a full scan; an explicit selection can reach later records', () => {
  const text = 'a\n'.repeat(5000) + 'z'
  assert.throws(() => csv(text), /5,000/)
  assert.equal(csv(text, { count: 5000 }).length, 5000)
  assert.deepEqual(csv(text, { start: 5001 }), [['z']])
})

test('writes typed XLSX cells and preserves strings as literal text', () => {
  const rows = [[' =1 ', '=HYPERLINK("https://example.org")', 'Price < 1 & 2', '_x0041_'],
    [null, 1250000, true, -2.3], [], Array(27).fill('Sold')]
  assert.deepEqual(readRows(one(rows), 'xlsx'), rows)
})

test('writer refuses a formula that is not text, non-finite or imprecise values, invalid text and oversized tables', () => {
  for (const value of [{ formula: true }, Infinity, NaN, 9007199254740992, 'a\0', 'x'.repeat(32768)]) {
    assert.throws(() => one([[value]]))
  }
  assert.throws(() => one(Array(5001).fill(['a'])))
  assert.throws(() => one([Array(16385).fill('a')]))
})

test('writer styles a text heading row, freezes it, sizes columns and separates thousands', () => {
  const parts = unpack(one([['sku', 'product', 'price_vnd'], ['DEN-01', 'Bamboo desk lamp', 1250000], ['X', 'y', 2.5]]))
  const sheet = Buffer.from(parts.get('xl/worksheets/sheet1.xml')).toString()
  const styles = Buffer.from(parts.get('xl/styles.xml')).toString()
  assert.match(sheet, /<c r="A1" s="1" t="inlineStr">/)
  assert.match(sheet, /<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"\/>/)
  assert.match(sheet, /<col min="2" max="2" width="19" customWidth="1"\/>/)
  assert.match(sheet, /<c r="C2" s="2"><v>1250000<\/v>/)
  assert.match(sheet, /<c r="C3" s="3"><v>2.5<\/v>/)
  assert.match(styles, /<xf numFmtId="3" [^>]*applyNumberFormat="1"\/>/)
  assert.match(Buffer.from(parts.get('xl/_rels/workbook.xml.rels')).toString(), /Target="styles.xml"/)
})

test('writer leaves a first row that holds numbers unstyled and unfrozen', () => {
  const sheet = Buffer.from(unpack(one([['Total', 12]])).get('xl/worksheets/sheet1.xml')).toString()
  assert.doesNotMatch(sheet, /pane|s="1"/)
})

function workbook(data) {
  const parts = unpack(one([['first']]))
  const add = (name, tag, xml) => parts.set(name, Buffer.from(Buffer.from(parts.get(name)).toString().replace(`</${tag}>`, xml + `</${tag}>`)))
  add('xl/workbook.xml', 'sheets', '<sheet name="Quotation" sheetId="7" r:id="rId7"/>')
  const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  add('xl/_rels/workbook.xml.rels', 'Relationships', `<Relationship Id="rId7" Type="${type}/worksheet" Target="/xl/worksheets/data.xml"/>
    <Relationship Id="rId8" Type="${type}/sharedStrings" Target="sharedStrings.xml"/>`)
  const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  parts.set('xl/sharedStrings.xml', Buffer.from(`<sst xmlns="${ns}"><si><r><t>Red </t></r><r><t>table</t></r><rPh sb="0" eb="1"><t>ignore</t></rPh></si></sst>`))
  parts.set('xl/worksheets/data.xml', Buffer.from(`<worksheet xmlns="${ns}"><sheetData>${data}</sheetData></worksheet>`))
  return pack(parts)
}

const sheet = 'Quotation'
test('reads named sheets by relationship, preserves gaps and returns formulas with their cached results', () => {
  const bytes = workbook(`<row r="3"><c r="B3" t="s"><v>0</v></c><c><v>12.3E+5</v></c><c><f>B2+5</f><v>100</v></c></row>
    <row><c><f t="shared" si="1"/></c><c t="str"><v>100</v></c></row>`)
  assert.deepEqual(readRows(bytes, 'xlsx'), [['first']])
  assert.deepEqual(readRows(bytes, 'xlsx', { sheet }), [[], [], [null, 'Red table', 1230000, { formula: 'B2+5', value: 100 }], [{ formula: '' }, { formula: '', value: '100' }]])
  assert.deepEqual(readRows(bytes, 'xlsx', { sheet, start: 3, count: 1 }), [[null, 'Red table', 1230000, { formula: 'B2+5', value: 100 }]])
  assert.throws(() => readRows(bytes, 'xlsx', { sheet: 'missing' }), /sheet/i)
  assert.throws(() => readRows(workbook('<row r="5001"><c><v>1</v></c></row>'), 'xlsx', { sheet }), /5,000/)
})

test('rejects malformed or ambiguous references, array results, invalid indices and rounding to whole prices', () => {
  for (const cell of ['<c r="A2"/>', '<c r="XFE1"/>', '<c r="A1"/><c r="A1"/>', '<c t="s"><v>1</v></c>',
    '<c><f t="array" ref="A1:B1">TRANSPOSE(A2:A3)</f></c><c><v>50</v></c>',
    ...['0xFF', 'NaN', '1e999', '1234.00000000000001', '1.2345678901234567890', '1e-999'].map(n => `<c><v>${n}</v></c>`)]) {
    assert.throws(() => readRows(workbook(`<row>${cell}</row>`), 'xlsx', { sheet }), /spreadsheet|worksheet|XLSX|Excel|formula/i)
  }
})

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const pkg = 'http://schemas.openxmlformats.org/package/2006/relationships'

// A workbook built from scratch. `p` is an optional namespace prefix such as "x:".
function book({ sheets = '<sheet name="Data" sheetId="1" r:id="rId1"/>', data = '', styles, bookPr = '', strings, p = '' } = {}) {
  const t = n => (n.startsWith('/') ? n.slice(1) : p + n)
  const parts = new Map([
    ['[Content_Types].xml', Buffer.from('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')],
    ['_rels/.rels', Buffer.from(`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)],
    ['xl/_rels/workbook.xml.rels', Buffer.from(`<${p}Relationships xmlns${p ? ':x' : ''}="${pkg}"><${p}Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/s1.xml"/>` +
      `<${p}Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/><${p}Relationship Id="rId3" Type="${rel}/sharedStrings" Target="sharedStrings.xml"/></${p}Relationships>`)],
    ['xl/workbook.xml', Buffer.from(`<${p}workbook xmlns${p ? ':x' : ''}="${main}" xmlns:r="${rel}">${bookPr}<${p}sheets>${sheets.replace(/<sheet /g, `<${p}sheet `)}</${p}sheets></${p}workbook>`)],
    ['xl/worksheets/s1.xml', Buffer.from(`<${p}worksheet xmlns${p ? ':x' : ''}="${main}"><${p}sheetData>${data}</${p}sheetData></${p}worksheet>`)],
  ])
  if (styles) parts.set('xl/styles.xml', Buffer.from(`<styleSheet xmlns="${main}">${styles}</styleSheet>`))
  if (strings) parts.set('xl/sharedStrings.xml', Buffer.from(`<${p}sst xmlns${p ? ':x' : ''}="${main}">${strings}</${p}sst>`))
  return pack(parts)
}

test('reads files whose elements carry a namespace prefix, as the OpenXML SDK writes them', () => {
  const data = '<x:row r="1"><x:c r="A1" t="s"><x:v>0</x:v></x:c><x:c r="B1"><x:v>7</x:v></x:c><x:c r="C1" t="inlineStr"><x:is><x:t>in</x:t></x:is></x:c></x:row>'
  const bytes = book({ p: 'x:', data, strings: '<x:si><x:t>shared</x:t></x:si>' })
  assert.deepEqual(readRows(bytes, 'xlsx'), [['shared', 7, 'in']])
})

test('reads the first visible sheet by default; a hidden sheet can still be named', () => {
  const sheets = '<sheet name="Hidden" sheetId="1" state="hidden" r:id="rId1"/><sheet name="Shown" sheetId="2" r:id="rId1"/>'
  const bytes = book({ sheets, data: '<row r="1"><c r="A1"><v>1</v></c></row>' })
  assert.deepEqual(readRows(bytes, 'xlsx'), [[1]])
  assert.deepEqual(readRows(bytes, 'xlsx', { sheet: 'Hidden' }), [[1]])
  const veryHidden = book({ sheets: '<sheet name="A" sheetId="1" state="veryHidden" r:id="rId1"/><sheet name="B" sheetId="2" r:id="rId1"/>', data: '<row><c><v>2</v></c></row>' })
  assert.deepEqual(readRows(veryHidden, 'xlsx'), [[2]])
  const none = book({ sheets: '<sheet name="A" sheetId="1" state="hidden" r:id="rId1"/>' })
  assert.throws(() => readRows(none, 'xlsx'), /hidden/)
  assert.deepEqual(readRows(none, 'xlsx', { sheet: 'A' }), [])
})

test('accepts the 17 digits Excel stores for calculated values and returns what Excel shows', () => {
  const read = n => readRows(book({ data: `<row><c><v>${n}</v></c></row>` }), 'xlsx')[0][0]
  assert.equal(read('3.3000000000000003'), 3.3)
  // A whole number Excel cannot show exactly is refused, not silently rounded.
  for (const n of ['9007199254740993', '1234567890123456']) assert.throws(() => read(n), /more than 15 digits/)
  // So is a decimal whose whole-number part has 16 digits: rounding would give another whole number.
  for (const n of ['1234567890123456.4', '-1234567890123456.4', '1e15', '1E+20', '999999999999999999.5']) assert.throws(() => read(n), /more than 15 digits/, n)
  assert.equal(read('123456789012345'), 123456789012345)
  assert.equal(read('999999999999999.4'), 999999999999999)
  assert.equal(read('0.30000000000000004'), 0.3)
  assert.equal(read('-1234.5000000000002'), -1234.5)
  for (const n of ['1.23456789012345678', '0x10', 'NaN', 'Infinity', '1e999', '1,5']) {
    assert.throws(() => read(n), /spreadsheet|worksheet|Excel/i)
  }
})

test('CSV with ; as the delimiter keeps decimal commas inside the field and as text', () => {
  assert.deepEqual(csv('sku;product;price\r\nA01;Lamp;1.250,50\r\nA02;"Desk; big";1250\r\n'),
    [['sku', 'product', 'price'], ['A01', 'Lamp', '1.250,50'], ['A02', 'Desk; big', '1250']])
  assert.deepEqual(csv('"a,b";c\n1;2'), [['a,b', 'c'], ['1', '2']])
  // A comma in the header keeps , as the delimiter, and later ; stays text.
  assert.deepEqual(csv('a,b\nx;y,z'), [['a', 'b'], ['x;y', 'z']])
  // A header with both ; and , uses the comma.
  assert.deepEqual(csv('a;b,c\n1;2,3'), [['a;b', 'c'], ['1;2', '3']])
})

const dateStyles = '<numFmts count="2"><numFmt numFmtId="164" formatCode="dd/mm/yyyy\\ hh:mm"/><numFmt numFmtId="165" formatCode="0.00&quot; days&quot;"/></numFmts>' +
  '<cellStyleXfs count="1"><xf numFmtId="14"/></cellStyleXfs>' +
  '<cellXfs count="5"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="22"/></cellXfs>'
const cellsOf = (...cells) => `<row r="1">${cells.map(([s, v]) => `<c s="${s}"><v>${v}</v></c>`).join('')}</row>`

test('returns date cells as ISO text in the 1900 system, including its leap-year bug', () => {
  const read = (...cells) => readRows(book({ styles: dateStyles, data: cellsOf(...cells) }), 'xlsx')[0]
  assert.deepEqual(read([1, 45000], [2, 45000.5], [4, 45000.25], [0, 45000], [3, 45000]),
    ['2023-03-15', '2023-03-15T12:00:00', '2023-03-15T06:00:00', 45000, 45000])
  assert.deepEqual(read([1, 1], [1, 59], [1, 61], [1, 2958465]), ['1900-01-01', '1900-02-28', '1900-03-01', '9999-12-31'])
  assert.throws(() => read([1, 60]), /A1|date/)
  assert.throws(() => read([1, -1]), /date/)
})

test('returns date cells as ISO text in the 1904 system', () => {
  const bookPr = '<workbookPr date1904="1"/>'
  const read = (...cells) => readRows(book({ bookPr, styles: dateStyles, data: cellsOf(...cells) }), 'xlsx')[0]
  assert.deepEqual(read([1, 43538], [1, 0], [1, 60], [2, 43538.5]), ['2023-03-15', '1904-01-01', '1904-03-01', '2023-03-15T12:00:00'])
})

test('an elapsed-time format stays a number, and a serial just under midnight rolls over to the next day', () => {
  const styles = '<numFmts count="3"><numFmt numFmtId="164" formatCode="[h]:mm"/><numFmt numFmtId="165" formatCode="[mm]:ss"/><numFmt numFmtId="166" formatCode="[$-409]h:mm"/></numFmts>' +
    '<cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="166"/></cellXfs>'
  const read = (...cells) => readRows(book({ styles, data: cellsOf(...cells) }), 'xlsx')[0]
  assert.deepEqual(read([1, 1.5], [2, 0.25]), [1.5, 0.25])
  assert.deepEqual(read([3, 0.5]), ['12:00:00'])
  const dates = '<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs>'
  assert.deepEqual(readRows(book({ styles: dates, data: cellsOf([1, 45658.99999999], [1, 45658.5]) }), 'xlsx')[0], ['2025-01-02', '2025-01-01T12:00:00'])
})

test('rows at the end of a sheet with only empty cells do not count toward the limit and are not returned', () => {
  const filled = Array.from({ length: 5000 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c></row>`).join('')
  const blank = Array.from({ length: 50 }, (_, i) => `<row r="${5001 + i}"><c r="A${5001 + i}"/><c r="B${5001 + i}" t="inlineStr"><is><t></t></is></c></row>`).join('')
  assert.equal(readRows(book({ data: filled + blank }), 'xlsx').length, 5000)
  assert.equal(readRows(book({ data: filled + blank }), 'xlsx', { start: 4999, count: 5000 }).length, 2)
  assert.throws(() => readRows(book({ data: filled + blank + '<row r="6000"><c><v>1</v></c></row>' }), 'xlsx'), /5,000/)
  // A blank row between data rows is kept, so row numbers still line up.
  assert.deepEqual(readRows(book({ data: '<row r="1"><c><v>1</v></c></row><row r="2"><c r="A2"/></row><row r="3"><c><v>3</v></c></row><row r="4"/><row r="5"><c r="A5"/></row>' }), 'xlsx'), [[1], [null], [3]])
  assert.deepEqual(readRows(book({ data: '<row r="1"><c r="A1"/></row>' }), 'xlsx'), [])
})

test('CSV rows at the end that are all empty do not count toward the limit and are not returned', () => {
  assert.deepEqual(csv('a,b\n1,2\n\n,\n,,\n'), [['a', 'b'], ['1', '2']])
  assert.deepEqual(csv('a\n\nb\n\n'), [['a'], [''], ['b']])
  assert.deepEqual(csv('a\n \n'), [['a'], [' ']])
  assert.deepEqual(csv('\n\n'), [])
  assert.equal(csv('a\n'.repeat(5000) + '\n,\n\n').length, 5000)
  assert.throws(() => csv('a\n'.repeat(5000) + '\nz'), /5,000/)
})

const priceSheets = [
  { name: 'Prices', rows: [['sku'], ['A']] }, { name: 'Chart', kind: 'chartsheet' },
  { name: 'Old', rows: [['sku'], ['B']] }, { name: 'Draft', state: 'hidden', rows: [['sku'], ['C']] },
]

test('a workbook with several visible worksheets must say which one holds the approved prices', () => {
  const bytes = sheets(priceSheets)
  assert.throws(() => readRows(bytes, 'xlsx', { requireSheet: true }), error =>
    /"Prices", "Old"/.test(error.message) && !/Draft|Chart/.test(error.message) && /approved prices/.test(error.message))
  assert.deepEqual(readRows(bytes, 'xlsx', { requireSheet: true, sheet: 'Old' }), [['sku'], ['B']])
  assert.deepEqual(readRows(bytes, 'xlsx', { requireSheet: true, sheet: 'Draft' }), [['sku'], ['C']])
  // read_rows keeps reading the first visible worksheet.
  assert.deepEqual(readRows(bytes, 'xlsx'), [['sku'], ['A']])
  // Hidden sheets and chart sheets do not make the choice ambiguous.
  assert.deepEqual(readRows(sheets(priceSheets.filter(s => s.name !== 'Old')), 'xlsx', { requireSheet: true }), [['sku'], ['A']])
  assert.deepEqual(readRows(sheets([priceSheets[1], priceSheets[0]]), 'xlsx', { requireSheet: true }), [['sku'], ['A']])
  assert.deepEqual(readRows(Buffer.from('sku\nA'), 'csv', { requireSheet: true }), [['sku'], ['A']])
})

test('a wrong sheet name lists the worksheets; a chart sheet is called a chart', () => {
  const bytes = sheets(priceSheets)
  assert.throws(() => readRows(bytes, 'xlsx', { sheet: 'Missing' }), /No sheet named "Missing".*"Prices", "Old", "Draft" \(hidden\)/)
  assert.throws(() => readRows(bytes, 'xlsx', { sheet: 'Chart' }), /"Chart" is a chart, not a table.*"Prices"/)
  assert.throws(() => readRows(sheets([{ name: 'Chart', kind: 'chartsheet' }]), 'xlsx'), /no worksheet/i)
  assert.throws(() => readRows(sheets([{ name: 'Chart', kind: 'chartsheet' }, { name: 'H', state: 'hidden' }]), 'xlsx'), /hidden/)
})

test('an Excel error cell only fails when its row is selected, and names the cell', () => {
  const data = '<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2" t="e"><v>#N/A</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>'
  const bytes = book({ data })
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 1, count: 1 }), [[1]])
  assert.deepEqual(readRows(bytes, 'xlsx', { start: 3, count: 1 }), [[3]])
  assert.throws(() => readRows(bytes, 'xlsx'), /B2.*#N\/A/)
  assert.throws(() => readRows(bytes, 'xlsx', { start: 2, count: 1 }), /B2/)
})

test('decodes _xHHHH_ escapes in shared strings and keeps an escaped underscore literal', () => {
  const strings = '<si><t>_x0041_bc</t></si><si><t>_x005F_x0041_</t></si><si><t>_x00zz_</t></si>'
  const data = '<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="s"><v>2</v></c></row>'
  assert.deepEqual(readRows(book({ data, strings }), 'xlsx'), [['Abc', '_x0041_', '_x00zz_']])
})

test('formula cells give the formula text without = and the cached result when the file has one', () => {
  const data = `<row r="1"><c r="A1"><f>SUM(C2:C4)</f><v>60</v></c><c r="B1" t="str"><f>"a"&amp;"&lt;b&gt;"</f><v>a&lt;b&gt;</v></c>
    <c r="C1" t="b"><f>A1&gt;5</f><v>1</v></c><c r="D1"><f>NOW()</f></c><c r="E1"><f>A1/3</f><v>3.3000000000000003</v></c>
    <c r="F1" t="str"><f>IF(A1,"","x")</f><v></v></c><c r="G1"><f>1+1</f><v>1e-999</v></c></row>`
  assert.deepEqual(readRows(book({ data }), 'xlsx'), [[
    { formula: 'SUM(C2:C4)', value: 60 }, { formula: '"a"&"<b>"', value: 'a<b>' }, { formula: 'A1>5', value: true },
    { formula: 'NOW()' }, { formula: 'A1/3', value: 3.3 }, { formula: 'IF(A1,"","x")', value: '' }, { formula: '1+1' }]])
})

test('a formula cell with a date format returns its cached date as text', () => {
  const styles = '<cellXfs><xf numFmtId="14"/></cellXfs>'
  const data = '<row><c s="0"><f>A2+1</f><v>45000</v></c></row>'
  assert.deepEqual(readRows(book({ styles, data }), 'xlsx'), [[{ formula: 'A2+1', value: '2023-03-15' }]])
})

test('an Excel error cell is still an error only when its row is selected', () => {
  const data = '<row><c t="e"><f>1/0</f><v>#DIV/0!</v></c></row><row><c><v>2</v></c></row>'
  assert.throws(() => readRows(book({ data }), 'xlsx'), /Excel error \(#DIV\/0!\)/)
  assert.deepEqual(readRows(book({ data }), 'xlsx', { start: 2 }), [[2]])
})

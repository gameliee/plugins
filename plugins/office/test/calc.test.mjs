import { test } from 'node:test'
import assert from 'node:assert/strict'
import { readRows, writeXlsx } from '../dev.openagentd/_sheet.ts'
import { unpack } from '../dev.openagentd/_archive.ts'

const text = (parts, name) => Buffer.from(parts.get(name)).toString()
const sheetXml = (bytes, n = 1) => text(unpack(bytes), `xl/worksheets/sheet${n}.xml`)

// Rows 1 to 5 hold this data in columns A to C; each case puts its formula in E6.
const data = [
  [10, 'Lamp', 1],
  [20, 'desk', 2],
  [30, 'LAMP', 3],
  ['5', true, null],
  [null, 'Chair', 4],
]
const result = (formula, rows = data) => {
  const out = [...rows.map(row => [...row]), [null, null, null, null, { formula }]]
  const cell = readRows(writeXlsx([{ name: 'Data', rows: out }]), 'xlsx').at(-1)[4]
  assert.equal(typeof cell.formula, 'string', formula)
  return 'value' in cell ? cell.value : undefined
}
const check = cases => {
  for (const [formula, expected] of cases) assert.deepEqual(result(formula), expected, formula)
}

test('a workbook like the sales report shows its results in read_rows', () => {
  const formats = [null, null, 'date', null, 'integer', 'money', 'money']
  const orders = [
    ['Order', 'Customer', 'Date', 'Product', 'Qty', 'Unit price', 'Amount'],
    ['A-1', 'An', '2026-12-01', 'Lamp', 2, 450000, { formula: 'E2*F2' }],
    ['A-2', 'Binh', '2026-12-02', 'Desk', 1, 3200000, { formula: 'E3*F3' }],
    ['A-3', 'An', '2026-12-02', 'Lamp', 3, 450000, { formula: 'E4*F4' }],
    ['A-4', 'Chi', '2026-12-03', 'Chair', 4, 900000, { formula: 'E5*F5' }],
    [null, null, null, 'Total', { formula: 'SUM(E2:E5)' }, null, { formula: 'SUM(G2:G5)' }],
    [null, null, null, 'Grand total incl. 10% VAT', null, null, { formula: 'ROUND(G6*1.1,0)' }],
  ]
  const summary = [
    ['Product', 'Orders', 'Amount', 'Share'],
    ['Lamp', { formula: 'COUNTIF(Orders!D2:D5,A2)' }, { formula: 'SUMIF(Orders!D2:D5,A2,Orders!G2:G5)' }, { formula: 'C2/Orders!G6' }],
    ['Desk', { formula: 'COUNTIF(Orders!D2:D5,A3)' }, { formula: 'SUMIF(Orders!D2:D5,A3,Orders!G2:G5)' }, { formula: 'C3/Orders!G6' }],
    ['All', { formula: 'SUM(B2:B3)' }, { formula: 'SUM(C2:C3)' }, { formula: 'IF(Orders!G6=0,0,C4/Orders!G6)' }],
  ]
  const bytes = writeXlsx([{ name: 'Orders', rows: orders, formats }, { name: 'Summary', rows: summary }])
  const o = readRows(bytes, 'xlsx', { sheet: 'Orders' })
  assert.deepEqual(o[1][6], { formula: 'E2*F2', value: 900000 })
  assert.deepEqual(o[4][6], { formula: 'E5*F5', value: 3600000 })
  assert.deepEqual(o[5][4], { formula: 'SUM(E2:E5)', value: 10 })
  assert.deepEqual(o[5][6], { formula: 'SUM(G2:G5)', value: 9050000 })
  assert.deepEqual(o[6][6], { formula: 'ROUND(G6*1.1,0)', value: 9955000 })
  const s = readRows(bytes, 'xlsx', { sheet: 'Summary' })
  assert.deepEqual(s[1].slice(1, 3), [{ formula: 'COUNTIF(Orders!D2:D5,A2)', value: 2 }, { formula: 'SUMIF(Orders!D2:D5,A2,Orders!G2:G5)', value: 2250000 }])
  assert.equal(s[2][2].value, 3200000)
  assert.equal(s[3][1].value, 3)
  assert.equal(s[3][2].value, 5450000)
  assert.equal(s[1][3].value, Number((2250000 / 9050000).toPrecision(15)))
  assert.equal(s[3][3].value, Number((5450000 / 9050000).toPrecision(15)))
})

test('results are stored in the standard places and Excel is still asked to recalculate', () => {
  const bytes = writeXlsx([{ name: 'S', rows: [[2, 'a'], [{ formula: 'A1*3' }, { formula: 'B1&"x"' }, { formula: 'A1>1' }, { formula: '1/0' }, { formula: 'ROUND(A1/3,2)' }]], formats: ['money'] }])
  const xml = sheetXml(bytes)
  assert.match(xml, /<c r="A2" s="2"><f>A1\*3<\/f><v>6<\/v><\/c>/)
  assert.match(xml, /<c r="B2" t="str"><f>B1&amp;&quot;x&quot;<\/f><v>ax<\/v><\/c>/)
  assert.match(xml, /<c r="C2" t="b"><f>A1&gt;1<\/f><v>1<\/v><\/c>/)
  assert.match(xml, /<c r="D2"><f>1\/0<\/f><\/c>/)
  assert.match(xml, /<c r="E2"><f>ROUND\(A1\/3,2\)<\/f><v>0.67<\/v><\/c>/)
  assert.match(text(unpack(bytes), 'xl/workbook.xml'), /<calcPr fullCalcOnLoad="1"\/>/)
  assert.deepEqual(readRows(bytes, 'xlsx')[1], [{ formula: 'A1*3', value: 6 }, { formula: 'B1&"x"', value: 'ax' }, { formula: 'A1>1', value: true }, { formula: '1/0' }, { formula: 'ROUND(A1/3,2)', value: 0.67 }])
})

test('arithmetic, text and comparisons follow Excel', () => {
  check([
    ['1+2*3', 7], ['(1+2)*3', 9], ['2^3^2', 64], ['-2^2', 4], ['--3', 3], ['+"a"', 'a'], ['10%', 0.1], ['A1*10%', 1], ['200*5%', 10],
    ['7/2', 3.5], ['1.5e3+.5', 1500.5], ['0.1+0.2', 0.3], ['TRUE+1', 2], ['-TRUE', -1], ['"5"+1', 6],
    ['C4+1', 1], ['C4*A1', 0], ['A1&"x"', '10x'], ['C4&"x"', 'x'], ['B1&"-"&C1', 'Lamp-1'], ['1.5&""', '1.5'], ['(0.1+0.2)&""', '0.3'],
    ['TRUE&""', 'TRUE'], ['A1&B1', '10Lamp'], ['100000&""', '100000'], ['1/4&"|"&1000000*3', '0.25|3000000'], ['"say ""hi"""', 'say "hi"'],
    ['"a"="A"', true], ['"a"<>"A"', false], ['B1=B3', true], ['B1="LAMP"', true], ['"abc"<"ABD"', true], ['"b">"A"', true], ['"a"<="A"', true],
    ['2<"a"', true], ['"a"<2', false], ['TRUE>"a"', true], ['TRUE>100', true], ['C4=0', true], ['C4=""', true], ['C4<1', true], ['A1=10', true],
    ['1=1', true], ['2>=3', false], ['"Đèn"="đÈN"', true], ['"x"<>"y"', true],
  ])
})

test('SUM, COUNT, COUNTA, AVERAGE, MIN and MAX skip text and booleans in ranges', () => {
  check([
    ['SUM(A1:A5)', 60], ['SUM(A1:A3,5)', 65], ['SUM(A1:A3,"5")', 65], ['SUM(B1:B5)', 0], ['SUM(TRUE,1)', 2], ['SUM(A:A)', 60], ['SUM(1,2,3)', 6],
    ['SUM(A1:C5)', 70], ['SUM(C4)', 0], ['SUM(Data!A1:A2)', 30], ['SUM(A1)', 10], ['SUM($A$1:$A$2)', 30], ['SUM(A2:A1)', 30],
    ['COUNT(A1:A5)', 3], ['COUNT(A1:C5)', 7], ['COUNT(B1:B5)', 0], ['COUNT(A1:A5,1,"x",TRUE)', 5], ['COUNT(A:A)', 3],
    ['COUNTA(A1:A5)', 4], ['COUNTA(B1:B5)', 5], ['COUNTA(C1:C5)', 4], ['COUNTA(A1:A5,7)', 5],
    ['AVERAGE(A1:A5)', 20], ['AVERAGE(C1:C5)', 2.5], ['AVERAGE(A1:A3,0)', 15], ['AVERAGE(5)', 5],
    ['MIN(A1:A5)', 10], ['MAX(A1:A5)', 30], ['MIN(B1:B5)', 0], ['MAX(B1:B5)', 0], ['MAX(C1:C5,100)', 100], ['MIN(C1:C5,-1)', -1], ['MAX(A1:C5)', 30],
    ['MIN(2,"1")', 1],
  ])
})

test('COUNTIF, SUMIF, AVERAGEIF, COUNTIFS and SUMIFS', () => {
  check([
    ['COUNTIF(B1:B5,"lamp")', 2], ['COUNTIF(B1:B5,"Chair")', 1], ['COUNTIF(B1:B5,"nothing")', 0], ['COUNTIF(B1:B5,"<>lamp")', 3],
    ['COUNTIF(C1:C5,">1")', 3], ['COUNTIF(C1:C5,"<3")', 2], ['COUNTIF(C1:C5,">=3")', 2], ['COUNTIF(C1:C5,"<=2")', 2],
    ['COUNTIF(C1:C5,"<>2")', 4], ['COUNTIF(C1:C5,"=3")', 1], ['COUNTIF(C1:C5,3)', 1], ['COUNTIF(C1:C5,"3")', 1], ['COUNTIF(C1:C5,C3)', 1],
    ['COUNTIF(B1:B5,B1)', 2], ['COUNTIF(B1:B5,"<>"&B1)', 3], ['COUNTIF(C1:C5,">"&C2)', 2], ['COUNTIF(B1:B5,">a")', 4],
    ['COUNTIF(B1:B5,TRUE)', 1],
    ['SUMIF(B1:B5,"lamp",C1:C5)', 4], ['SUMIF(C1:C5,">1")', 9], ['SUMIF(B1:B5,"Lamp",A1:A5)', 40], ['SUMIF(C1:C5,">1",A1:A5)', 50],
    ['SUMIF(B:B,"lamp",C:C)', 4], ['SUMIF(B1:B5,"lamp",C1)', 4], ['SUMIF(B1:B5,"none",C1:C5)', 0], ['SUMIF(B1:B5,"<>lamp",C1:C5)', 6],
    ['AVERAGEIF(B1:B5,"lamp",C1:C5)', 2], ['AVERAGEIF(C1:C5,">1")', 3], ['AVERAGEIF(B1:B5,"lamp",A1:A5)', 20],
    ['COUNTIFS(B1:B5,"lamp",C1:C5,">1")', 1], ['COUNTIFS(B1:B5,"lamp")', 2], ['COUNTIFS(B1:B5,"lamp",C1:C5,">=1",C1:C5,"<3")', 1],
    ['SUMIFS(C1:C5,B1:B5,"lamp",A1:A5,">=10")', 4], ['SUMIFS(A1:A5,B1:B5,"lamp")', 40], ['SUMIFS(C1:C5,B1:B5,"desk",C1:C5,">5")', 0],
    // Empty cells match criteria such as "<>x", also beyond the used area of a whole column.
    ['COUNTIF(C:C,"<>2")', 1_048_575], ['COUNTIF(C1:C5,"<>")', undefined],
  ])
})

test('ROUND, ROUNDUP, ROUNDDOWN and ABS', () => {
  check([
    ['ROUND(2.5,0)', 3], ['ROUND(-2.5,0)', -3], ['ROUND(0.5,0)', 1], ['ROUND(-0.5,0)', -1], ['ROUND(1.5,0)', 2], ['ROUND(2.4,0)', 2], ['ROUND(2.675,2)', 2.68],
    ['ROUND(1.005,2)', 1.01], ['ROUND(-1.005,2)', -1.01], ['ROUND(1234.5678,-2)', 1200], ['ROUND(1250,-2)', 1300], ['ROUND(3.14159,3.9)', 3.142],
    ['ROUND(1234567.891,1)', 1234567.9], ['ROUND(0.1+0.2,1)', 0.3], ['ROUND(A1/3,2)', 3.33], ['ROUND(2.5,"0")', 3],
    ['ROUNDUP(2.1,0)', 3], ['ROUNDUP(-2.1,0)', -3], ['ROUNDUP(0.1*3,1)', undefined], ['ROUNDUP(3.14159,2)', 3.15], ['ROUNDUP(1201,-2)', 1300], ['ROUNDUP(5,0)', 5],
    ['ROUNDDOWN(2.9,0)', 2], ['ROUNDDOWN(-2.9,0)', -2], ['ROUNDDOWN(1234.567,-2)', 1200], ['ROUNDDOWN(3.14159,3)', 3.141], ['ROUNDDOWN(0.29*100,0)', undefined], ['ROUNDUP(0.1+0.2,1)', undefined],
    ['ABS(-5)', 5], ['ABS(5)', 5], ['ABS(C1-C3)', 2], ['ABS(-0.5)', 0.5], ['ABS(C4)', 0],
  ])
})

test('IF, IFERROR, AND, OR and NOT', () => {
  check([
    ['IF(C1>0,"pos","neg")', 'pos'], ['IF(C1>5,"pos","neg")', 'neg'], ['IF(FALSE,1)', false], ['IF(1,2,3)', 2], ['IF(0,2,3)', 3], ['IF(C4,1,2)', 2],
    ['IF(TRUE,1,1/0)', 1], ['IF(FALSE,1/0,2)', 2], ['IF("TRUE",1,2)', 1], ['IF(TRUE,A1)', 10], ['IF(TRUE,C4)', 0], ['IF(A1>5,IF(A1>15,"big","mid"),"small")', 'mid'],
    ['IF("x",1,2)', undefined], ['IF(1/0,1,2)', undefined],
    ['IFERROR(1/0,"n/a")', 'n/a'], ['IFERROR(5/1,0)', 5], ['IFERROR(1/0,2/0)', undefined], ['IFERROR(A1/C4,0)', 0], ['IFERROR("a"+1,-1)', -1], ['IFERROR((-1)^0.5,"nan")', 'nan'],
    ['IFERROR(A1/C1,0)', 10], ['IFERROR(AVERAGE(B1:B5),"none")', 'none'], ['IFERROR(SUM(1,2)/0,0)+1', 1],
    ['AND(TRUE,C1=1)', true], ['AND(TRUE,FALSE)', false], ['AND(1,2)', true], ['AND(1,0)', false], ['OR(FALSE,C2=2)', true], ['OR(FALSE,0)', false],
    ['NOT(TRUE)', false], ['NOT(0)', true], ['NOT(C1>5)', true], ['AND(B1:B5)', true], ['OR(C1:C5)', true], ['AND(C1:C3,TRUE)', true], ['AND("TRUE",1)', true],
    ['OR(B1:B3)', undefined], ['AND("abc",TRUE)', undefined], ['AND(C1:C3>0)', undefined],
  ])
})

test('errors that nothing catches leave the formula without a result', () => {
  check([
    ['1/0', undefined], ['A1/C4', undefined], ['(-1)^0.5', undefined], ['0^0', undefined], ['0^-1', undefined], ['"a"+1', undefined], ['""+1', undefined],
    ['SUM(1/0)', undefined], ['AVERAGE(B1:B5)', undefined], ['A1*(1/0)', undefined], ['1/0&"x"', undefined], ['10^400', undefined], ['9^999', undefined],
    ['1/0=1', undefined], ['SUM(A1:A5)/0', undefined], ['COUNTIF(A1:A5,1/0)', undefined], ['-"x"', undefined],
  ])
})

test('anything that cannot be calculated exactly as Excel would has no result', () => {
  check([
    // Wildcards in a criterion.
    ['COUNTIF(B1:B5,"La*")', undefined], ['COUNTIF(B1:B5,"L?mp")', undefined], ['COUNTIF(B1:B5,"~*")', undefined], ['SUMIF(B1:B5,"*",C1:C5)', undefined],
    ['COUNTIFS(B1:B5,"lamp",B1:B5,"<>*x")', undefined], ['COUNTIF(B1:B5,"="&"L*")', undefined], ['SUMIFS(C1:C5,B1:B5,"*")', undefined],
    // Text that Excel may or may not read as a number, or sort in an order that depends on the locale.
    ['COUNTIF(A1:A5,10)', undefined], ['"1.5"+1', undefined], ['"2026-12-01"+1', undefined], ['"a b"<"a c"', undefined], ['"a-b"<"ab"', undefined], ['"é"<"f"', undefined],
    ['COUNTIF(B1:B5,"")', undefined], ['COUNTIF(B1:B5,"=")', undefined], ['COUNTIF(C1:C5,C4)', undefined], ['SUM("1,5")', undefined],
    // A range where one value is expected, or a result that is not a plain number, text or boolean.
    ['A1:A3', undefined], ['A1:A3+1', undefined], ['ROUND(A1:A3,0)', undefined], ['IF(A1:A3,1,2)', undefined], ['SUM(IF(TRUE,A1:A2))', undefined],
    ['SUMIF(A1:A3,">1",B1)', 0], ['COUNTIFS(A1:A3,">1",C1:C4,">1")', undefined],
    ['1E+15*10', undefined], ['0.1+0.2-0.3', undefined], ['1000000000000000&""', undefined], ['0.00001&""', undefined],
  ])
  // Text whose characters XML or Excel would change is not stored as a result.
  for (const literal of ['" a"', '"a "', '"a\nb"', '"a\tb"', '"_x0041_"']) assert.equal(result(literal), undefined, literal)
  assert.equal(result('"a b"'), 'a b')
})

test('a circular reference leaves its cells and their dependents without a result', () => {
  const rows = [
    [{ formula: 'B1' }, { formula: 'A1' }, { formula: 'A1+1' }, { formula: '1+1' }, { formula: 'D1*2' }],
    [{ formula: 'A2' }, { formula: 'IF(FALSE,B2,1)' }, { formula: 'B2+1' }, { formula: 'IFERROR(A1,0)' }, { formula: 'D1+E1' }],
    [{ formula: 'SUM(A1:A3)' }, { formula: 'Other!A1' }, 5],
  ]
  const bytes = writeXlsx([{ name: 'Data', rows }, { name: 'Other', rows: [[{ formula: 'Data!B3' }]] }])
  const read = readRows(bytes, 'xlsx', { sheet: 'Data' }).map(row => row.map(cell => typeof cell === 'object' ? cell?.value : cell))
  const none = undefined
  assert.deepEqual(read, [
    [none, none, none, 2, 4], // A1 and B1 refer to each other and C1 depends on A1; D1 and E1 do not
    [none, none, none, none, 6], // A2 refers to itself, B2 to itself in the branch not taken; C2 and D2 depend on those
    [none, none, 5], // A3 sums a range that holds itself; B3 and Other!A1 refer to each other
  ])
  assert.equal(readRows(bytes, 'xlsx', { sheet: 'Other' })[0][0].value, undefined)
})

test('formulas that refer to later cells and to other sheets are calculated in dependency order', () => {
  const bytes = writeXlsx([
    { name: 'First', rows: [[{ formula: 'Second!A1+B1' }, { formula: 'B2*2' }], [null, { formula: "'Second sheet'!A1+1" }]] },
    { name: 'Second', rows: [[{ formula: "'Second sheet'!A1*10" }]] },
    { name: 'Second sheet', rows: [[3]] },
  ])
  assert.deepEqual(readRows(bytes, 'xlsx', { sheet: 'First' }), [[{ formula: 'Second!A1+B1', value: 38 }, { formula: 'B2*2', value: 8 }], [null, { formula: "'Second sheet'!A1+1", value: 4 }]])
  assert.equal(readRows(bytes, 'xlsx', { sheet: 'Second' })[0][0].value, 30)
})

test('results use the values as written: text columns hold text and date columns hold dates', () => {
  const rows = [[5, '2026-12-01'], [{ formula: 'A1+1' }, '2026-12-05'], [{ formula: 'SUM(A1)' }, null, { formula: 'B2-B1' }]]
  const read = readRows(writeXlsx([{ name: 'S', rows, formats: ['text', 'date', null] }]), 'xlsx')
  assert.equal(read[1][0].value, 6)
  assert.equal(read[2][0].value, 0)
  assert.equal(read[2][2].value, 4)
  const plain = readRows(writeXlsx([{ name: 'S', rows: [[5], [{ formula: 'SUM(A1)' }], [{ formula: 'A1&""' }]] }]), 'xlsx')
  assert.deepEqual([plain[1][0].value, plain[2][0].value], [5, '5'])
})

test('a large workbook is calculated in reasonable time', () => {
  const rows = [['n', 'double', 'running']]
  for (let i = 2; i <= 3000; i++) rows.push([i, { formula: `A${i}*2` }, { formula: i === 2 ? 'B2' : `C${i - 1}+B${i}` }])
  rows.push([null, null, null, { formula: 'SUM(B:B)' }, { formula: 'COUNTIF(A:A,">10")' }])
  const start = Date.now()
  const read = readRows(writeXlsx([{ name: 'Big', rows }]), 'xlsx')
  assert.ok(Date.now() - start < 5000)
  assert.equal(read[2999][2].value, 3000 * 3001 - 2)
  assert.equal(read[3000][3].value, 3000 * 3001 - 2)
  assert.equal(read[3000][4].value, 2990)
})

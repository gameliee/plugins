import assert from 'node:assert/strict'
import { test } from 'node:test'
import { pptxText } from '../dev.openagentd/_pptx.ts'
import { pack, unpack } from '../dev.openagentd/_archive.ts'
import { encode } from '../dev.openagentd/_xml.ts'
import { chart, chartFrame, ser, pptx, shape } from './files.mjs'

const read = slides => pptxText(pptx(slides))
const cell = (...paragraphs) => `<a:tc><a:txBody><a:bodyPr/>${paragraphs.map(t => `<a:p><a:r><a:t>${t}</a:t></a:r></a:p>`).join('')}</a:txBody></a:tc>`
const table = rows => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblGrid/>${rows.map(r => `<a:tr h="1">${r.join('')}</a:tr>`).join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

test('pptxText lists slides in the order of sldIdLst, not of their file names', () => {
  const result = read([
    { file: 'slide9', shapes: shape('title', 'First') },
    { file: 'slide2', shapes: shape('title', 'Second') },
    { file: 'slide10', shapes: shape('title', 'Third') },
  ])
  assert.deepEqual(result.slides.map(s => [s.slide, s.title]), [[1, 'First'], [2, 'Second'], [3, 'Third']])
})

test('pptxText takes the title from a title or ctrTitle shape and leaves it out of the text', () => {
  const result = read([
    { shapes: shape('title', 'Q3 results') + shape('body', 'Revenue up', 'Costs flat') },
    { shapes: shape('ctrTitle', 'Welcome') + shape('subTitle', 'Team offsite') },
    { shapes: shape(null, 'No title here') },
  ])
  assert.deepEqual(result, { slides: [
    { slide: 1, title: 'Q3 results', text: 'Revenue up\nCosts flat' },
    { slide: 2, title: 'Welcome', text: 'Team offsite' },
    { slide: 3, text: 'No title here' },
  ] })
})

test('pptxText follows the shape tree through group shapes', () => {
  const group = inner => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${inner}</p:grpSp>`
  const result = read([{ shapes: shape('title', 'T') + shape(null, 'before') + group(shape(null, 'in group') + group(shape(null, 'nested'))) + shape(null, 'after') }])
  assert.deepEqual(result.slides[0], { slide: 1, title: 'T', text: 'before\nin group\nnested\nafter' })
})

test('pptxText writes a line break as \\n, and an empty paragraph or shape not at all', () => {
  const shapes = '<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Line one</a:t></a:r><a:br><a:rPr lang="en"/></a:br><a:r><a:t>line two</a:t></a:r></a:p><a:p><a:endParaRPr lang="en"/></a:p><a:p><a:r><a:t>Tail </a:t></a:r><a:fld id="{1}" type="datetime1"><a:t>today</a:t></a:fld></a:p></p:txBody></p:sp>' + shape('body')
  assert.equal(read([{ shapes }]).slides[0].text, 'Line one\nline two\nTail today')
})

test('pptxText writes each table row as one line with cells joined by " | "', () => {
  const rows = [[cell('SKU'), cell('Qty')], [cell('A-1'), cell('2', 'pcs')], [cell(), cell()]]
  const result = read([{ shapes: shape('title', 'Prices') + shape(null, 'Intro') + table(rows) + shape(null, 'Outro') }])
  assert.deepEqual(result.slides[0], { slide: 1, title: 'Prices', text: 'Intro\nSKU | Qty\nA-1 | 2 pcs\nOutro' })
})

test('pptxText returns the notes body and skips slide-number and date placeholders', () => {
  const notes = shape('sldImg') + shape('body', 'Say hello', 'Mention the budget') + shape('sldNum', '3') + shape('dt', '1 Jan')
  const result = read([{ shapes: shape('title', 'A') + shape('sldNum', '1') + shape('dt', '2 Jan'), notes }, { shapes: shape('title', 'B') }])
  assert.deepEqual(result.slides, [
    { slide: 1, title: 'A', text: '', notes: 'Say hello\nMention the budget' },
    { slide: 2, title: 'B', text: '' },
  ])
})

test('pptxText marks a hidden slide and keeps its number', () => {
  const result = read([{ shapes: shape('title', 'Shown') }, { show: false, shapes: shape('title', 'Hidden') }, { shapes: shape('title', 'Shown again') }])
  assert.deepEqual(result.slides.map(s => [s.slide, s.hidden]), [[1, undefined], [2, true], [3, undefined]])
})

test('pptxText does not read the text of a mc:Fallback copy', () => {
  const choice = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><mc:Choice Requires="wps">${shape(null, 'real')}</mc:Choice><mc:Fallback>${shape(null, 'copy')}</mc:Fallback></mc:AlternateContent>`
  assert.equal(read([{ shapes: choice }]).slides[0].text, 'real')
})

test('Vietnamese text survives and a decomposed accent comes back in composed form (NFC)', () => {
  const decomposed = 'Ke\u0302\u0301 hoa\u0323ch Nguy\u00ea\u0303n'
  const result = read([{ shapes: shape('title', 'Tiê\u0301ng Việt') + shape('body', decomposed, 'Đơn hàng 🎁 Âu Cơ'), notes: shape('body', 'Gh\u0069\u0301 chú') }])
  const [slide] = result.slides
  assert.equal(slide.title, 'Tiếng Việt')
  assert.equal(slide.text, `${decomposed.normalize('NFC')}\nĐơn hàng 🎁 Âu Cơ`)
  assert.equal(slide.notes, 'Ghí chú')
  assert.ok(slide.text.startsWith('Kế hoạch Nguyễn'))
})

test('pptxText cuts the text at 200,000 characters, drops what follows and says so', () => {
  const long = 'é'.repeat(150000)
  const result = read([{ shapes: shape('title', 'T') + shape(null, long), notes: shape('body', long) }, { shapes: shape('title', 'Never') }])
  assert.equal(result.truncated, true)
  assert.deepEqual(result.slides.map(s => s.slide), [1])
  const [s] = result.slides
  assert.equal(s.title.length + s.text.length + (s.notes?.length ?? 0), 200000)
  assert.equal(read([{ shapes: shape(null, 'short') }]).truncated, undefined)
})

test('pptxText does not cut inside a surrogate pair', () => {
  const result = read([{ shapes: shape(null, 'a'.repeat(199999) + '😀') }])
  assert.equal(result.truncated, true)
  assert.equal(result.slides[0].text.length, 199999)
})

test('pptxText refuses a file that is not a PowerPoint presentation', () => {
  assert.throws(() => pptxText(encode('Not a deck')), /ZIP|Office|PPTX/i)
  const other = pack(new Map([['[Content_Types].xml', encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')], ['xl/workbook.xml', encode('<workbook/>')]]))
  assert.throws(() => pptxText(other), /PowerPoint \(\.pptx\)/)
})

test('pptxText refuses a deck whose slide list points at a missing part', () => {
  const parts = new Map([...(unpack(pptx([{ shapes: shape(null, 'x') }])))].filter(([name]) => name !== 'ppt/slides/slide1.xml'))
  assert.throws(() => pptxText(pack(parts)), /not a readable Office file, or it is damaged/)
})

const group = inner => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${inner}</p:grpSp>`
const months = ['Jul', 'Aug', 'Sep']

test('pptxText returns a chart with its title, series names, categories and values', () => {
  const xml = chart('Sales', ['c:barChart', ser('2025', months, [310, 295.5, 342]), ser('2026', months, [1, 2, 3])])
  const result = read([{ shapes: shape('title', 'Results') + chartFrame(1), charts: [xml] }, { shapes: shape('title', 'No chart') }])
  assert.deepEqual(result.slides, [
    { slide: 1, title: 'Results', text: '', charts: [{ title: 'Sales', series: [
      { name: '2025', categories: months, values: [310, 295.5, 342] },
      { name: '2026', categories: months, values: [1, 2, 3] },
    ] }] },
    { slide: 2, title: 'No chart', text: '' },
  ])
})

test('pptxText gives a missing point null, leaves out a title and a series name that are not there, and ignores an axis title', () => {
  const xml = chart(undefined, ['c:lineChart', ser(undefined, months, [1, null, 3]), ser('B', months, [null, 5, null])])
  const [slide] = read([{ shapes: chartFrame(1), charts: [xml] }]).slides
  assert.deepEqual(slide.charts, [{ series: [
    { categories: months, values: [1, null, 3] },
    { name: 'B', categories: months, values: [null, 5, null] },
  ] }])
})

test('pptxText lists the charts of a slide in order of appearance, group shapes and hidden slides included', () => {
  const a = chart('A', ['c:barChart', ser('a', ['x'], [1])]), b = chart('B', ['c:pieChart', ser('b', ['y'], [2])]), c = chart('C', ['c:lineChart', ser('c', ['z'], [3])])
  // Relationship order is the reverse of the order on the slide.
  const result = read([{ show: false, shapes: chartFrame(3) + group(chartFrame(1) + group(chartFrame(2))), charts: [a, b, c] }])
  assert.equal(result.slides[0].hidden, true)
  assert.deepEqual(result.slides[0].charts.map(x => x.title), ['C', 'A', 'B'])
})

test('pptxText reads a series name from c:v, numeric categories as written and a scatter chart by its x and y values', () => {
  const pt = (i, v) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`
  const bar = `<c:ser><c:tx><c:v>Plain</c:v></c:tx><c:cat><c:numRef><c:numCache><c:formatCode>m/d/yyyy</c:formatCode><c:ptCount val="2"/>${pt(0, 45658)}${pt(1, 45689)}</c:numCache></c:numRef></c:cat><c:val><c:numLit><c:ptCount val="2"/>${pt(0, 4)}${pt(1, 5)}</c:numLit></c:val></c:ser>`
  const scatter = `<c:ser><c:tx><c:strRef><c:strCache><c:ptCount val="1"/>${pt(0, 'S')}</c:strCache></c:strRef></c:tx><c:xVal><c:numRef><c:numCache><c:ptCount val="2"/>${pt(0, 1.5)}${pt(1, 2.5)}</c:numCache></c:numRef></c:xVal><c:yVal><c:numRef><c:numCache><c:ptCount val="2"/>${pt(0, 10)}${pt(1, 20)}</c:numCache></c:numRef></c:yVal></c:ser>`
  const [slide] = read([{ shapes: chartFrame(1) + chartFrame(2), charts: [chart('Dates', ['c:barChart', bar]), chart('XY', ['c:scatterChart', scatter])] }]).slides
  assert.deepEqual(slide.charts, [
    { title: 'Dates', series: [{ name: 'Plain', categories: ['45658', '45689'], values: [4, 5] }] },
    { title: 'XY', series: [{ name: 'S', categories: ['1.5', '2.5'], values: [10, 20] }] },
  ])
})

test('pptxText uses the innermost level of multi-level categories', () => {
  const lvl = names => `<c:lvl>${names.map((n, i) => `<c:pt idx="${i}"><c:v>${n}</c:v></c:pt>`).join('')}</c:lvl>`
  const s = `<c:ser><c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val="2"/>${lvl(['Jan', 'Feb'])}${lvl(['2025'])}</c:multiLvlStrCache></c:multiLvlStrRef></c:cat><c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>`
  assert.deepEqual(read([{ shapes: chartFrame(1), charts: [chart('M', ['c:barChart', s])] }]).slides[0].charts[0].series, [{ categories: ['Jan', 'Feb'], values: [1, 2] }])
})

test('pptxText skips a damaged chart part and still returns the rest of the deck', () => {
  const good = chart('Good', ['c:barChart', ser('g', ['x'], [1])])
  const deck = pptx([{ shapes: shape('title', 'T') + chartFrame(1) + chartFrame(2) + chartFrame(3), charts: [chart('Cut', ['c:barChart']).slice(0, 80), good, '<c:chartSpace>'] }, { shapes: shape('title', 'Next') }])
  const result = pptxText(deck)
  assert.deepEqual(result.slides.map(s => s.title), ['T', 'Next'])
  assert.deepEqual(result.slides[0].charts.map(x => x.title), ['Good'])
  // A relationship to a part that is not there, and a chart with no points, add nothing.
  const parts = unpack(pptx([{ shapes: chartFrame(1) + chartFrame(2), charts: [good, chart('Empty', ['c:barChart'])] }]))
  parts.delete('ppt/charts/chart1.xml')
  const [slide] = pptxText(pack(parts)).slides
  assert.deepEqual(slide.charts, [{ title: 'Empty', series: [] }])
})

test('pptxText refuses a chart with an absurd point count instead of building it', () => {
  const huge = '<c:ser><c:val><c:numRef><c:numCache><c:ptCount val="4000000000"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>'
  const [slide] = read([{ shapes: shape('title', 'T') + chartFrame(1), charts: [chart('Huge', ['c:barChart', huge])] }]).slides
  assert.equal(slide.title, 'T')
  assert.equal(slide.charts, undefined)
})

test('chart text counts toward the 200,000 character limit; a chart that does not fit and what follows are dropped', () => {
  const cats = Array.from({ length: 500 }, (_, i) => `category-${i}`)
  const big = chart('Big', ['c:barChart', ...Array.from({ length: 4 }, (_, i) => ser(`s${i}`, cats, cats.map((_, k) => k * 1000.25)))])
  const slide = n => ({ shapes: shape('title', `T${n}`) + chartFrame(1) + chartFrame(2), charts: [big, big] })
  const one = read([slide(1)])
  assert.equal(one.truncated, undefined)
  assert.equal(one.slides[0].charts.length, 2)
  const many = read(Array.from({ length: 10 }, (_, n) => slide(n)))
  assert.equal(many.truncated, true)
  assert.ok(many.slides.length < 10)
  const size = x => x.charts.reduce((n, c) => n + (c.title?.length ?? 0) + c.series.reduce((m, s) => m + (s.name?.length ?? 0) + s.categories.join('').length + s.values.join('').length, 0), 0)
  assert.ok(many.slides.reduce((n, x) => n + x.title.length + size(x), 0) <= 200000)
})

test('pptxText does not read a chart in a mc:Fallback copy', () => {
  const choice = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><mc:Choice Requires="wps">${chartFrame(1)}</mc:Choice><mc:Fallback>${chartFrame(2)}</mc:Fallback></mc:AlternateContent>`
  const [slide] = read([{ shapes: choice, charts: [chart('Real', ['c:barChart']), chart('Copy', ['c:barChart'])] }]).slides
  assert.deepEqual(slide.charts.map(x => x.title), ['Real'])
})

test('pptxText reads a series of 70,000 points in full', () => {
  const n = 70000
  const cats = Array.from({ length: n }, (_, i) => String.fromCharCode(97 + (i % 26)))
  const vals = Array.from({ length: n }, (_, i) => (i % 1000 === 999 ? null : i % 10))
  const [slide] = read([{ shapes: chartFrame(1), charts: [chart('Long', ['c:lineChart', ser('L', cats, vals)])] }]).slides
  const [series] = slide.charts[0].series
  assert.equal(series.categories.length, n)
  assert.deepEqual(series.values, vals)
  assert.deepEqual(series.categories.slice(0, 3), ['a', 'b', 'c'])
})

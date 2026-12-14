import assert from 'node:assert/strict'
import { test } from 'node:test'
import { pptxText } from '../dev.openagentd/_pptx.ts'
import { pack, unpack } from '../dev.openagentd/_archive.ts'
import { encode } from '../dev.openagentd/_xml.ts'
import { pptx, shape } from './files.mjs'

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
  const choice = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x">${shape(null, 'real')}</mc:Choice><mc:Fallback>${shape(null, 'copy')}</mc:Fallback></mc:AlternateContent>`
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

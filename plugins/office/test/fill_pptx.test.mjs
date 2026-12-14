import assert from 'node:assert/strict'
import { test } from 'node:test'
import { fillPptx, pptxText } from '../dev.openagentd/_pptx.ts'
import { makeTools } from '../dev.openagentd/_tools.ts'
import { pack, unpack } from '../dev.openagentd/_archive.ts'
import { decode, encode } from '../dev.openagentd/_xml.ts'
import { docx, pptx, shape } from './files.mjs'

const run = (text, rpr = '<a:rPr lang="en"/>') => `<a:r>${rpr}<a:t>${text}</a:t></a:r>`
const box = (...paragraphs) => `<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/>${paragraphs.map(p => `<a:p>${p}</a:p>`).join('')}</p:txBody></p:sp>`
const cell = text => `<a:tc><a:txBody><a:bodyPr/><a:p>${run(text)}</a:p></a:txBody></a:tc>`
const table = rows => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblGrid/>${rows.map(r => `<a:tr h="1">${r.map(cell).join('')}</a:tr>`).join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
const group = inner => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${inner}</p:grpSp>`

const fill = (slides, values) => fillPptx(pptx(slides), values)
const slideXml = (bytes, n = 1) => decode(unpack(bytes).get(`ppt/slides/slide${n}.xml`))
const notesXml = (bytes, n = 1) => decode(unpack(bytes).get(`ppt/notesSlides/notesslide${n}.xml`))
const texts = bytes => pptxText(bytes).slides

test('a placeholder in one run is replaced and the run keeps its formatting', () => {
  const out = fill([{ shapes: shape('title', 'Report for {{month}}') }], { month: 'May' })
  assert.equal(texts(out)[0].title, 'Report for May')
  assert.match(slideXml(out), /<a:rPr lang="en"\/><a:t>Report for May<\/a:t>/)
})

test('a placeholder split across runs is filled in the run where it starts', () => {
  const split = run('Dear {{cust', '<a:rPr lang="en" b="1"/>') + run('omer}}, hello', '<a:rPr lang="en" i="1"/>') + run(' and {{ da', '<a:rPr lang="en" u="sng"/>') + run('te }}', '<a:rPr lang="en"/>')
  const out = fill([{ shapes: box(split) }], { customer: 'Anna', date: '1 May' })
  assert.equal(texts(out)[0].text, 'Dear Anna, hello and 1 May')
  const xml = slideXml(out)
  assert.match(xml, /<a:rPr lang="en" b="1"\/><a:t>Dear Anna<\/a:t>/)
  assert.match(xml, /<a:rPr lang="en" i="1"\/><a:t>, hello<\/a:t>/)
  assert.match(xml, /<a:rPr lang="en" u="sng"\/><a:t> and 1 May<\/a:t>/)
  assert.ok(!xml.includes('{{') && !xml.includes('}}'))
})

test('a table cell is filled', () => {
  const out = fill([{ shapes: table([['Item', 'Amount'], ['{{item}}', '{{amount}}']]) }], { item: 'Licence', amount: 1200 })
  assert.equal(texts(out)[0].text, 'Item | Amount\nLicence | 1200')
})

test('text in a group shape, also a nested one, is filled', () => {
  const out = fill([{ shapes: group(box(run('A {{a}}')) + group(box(run('B {{b}}')))) }], { a: 'one', b: 'two' })
  assert.equal(texts(out)[0].text, 'A one\nB two')
})

test('speaker notes are filled, and a value may be used on the slide and in the notes', () => {
  const out = fill([{ shapes: shape('title', '{{client}}'), notes: shape('body', 'Greet {{client}}', 'Mention {{topic}}') }], { client: 'Acme', topic: 'pricing' })
  assert.deepEqual(texts(out), [{ slide: 1, title: 'Acme', text: '', notes: 'Greet Acme\nMention pricing' }])
})

test('a number is written as text and 0 is a value', () => {
  const out = fill([{ shapes: shape(null, 'Total {{n}} / {{zero}} / {{ratio}}') }], { n: 12, zero: 0, ratio: 0.25 })
  assert.equal(texts(out)[0].text, 'Total 12 / 0 / 0.25')
})

test('a line break in a value becomes a:br with the run formatting, and read_pptx sees \\n', () => {
  const rpr = '<a:rPr lang="en" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>'
  const out = fill([{ shapes: box(run('To: {{address}} (end)', rpr) + run(' tail', '<a:rPr lang="en"/>')) }], { address: '1 Main St\nHanoi\nVietnam' })
  const xml = slideXml(out)
  const br = `<a:br>${rpr}</a:br>`
  assert.ok(xml.includes(`<a:r>${rpr}<a:t>To: 1 Main St</a:t></a:r>${br}<a:r>${rpr}<a:t>Hanoi</a:t></a:r>${br}<a:r>${rpr}<a:t>Vietnam (end)</a:t></a:r><a:r><a:rPr lang="en"/><a:t> tail</a:t></a:r>`), xml)
  assert.equal(texts(out)[0].text, 'To: 1 Main St\nHanoi\nVietnam (end) tail')
})

test('a line break after a run with no formatting writes a bare a:br', () => {
  const out = fill([{ shapes: box('<a:r><a:t>{{x}}</a:t></a:r>') }], { x: 'a\nb' })
  assert.match(slideXml(out), /<a:r><a:t>a<\/a:t><\/a:r><a:br\/><a:r><a:t>b<\/a:t><\/a:r>/)
})

test('XML special characters in a value are escaped and read back as typed', () => {
  const value = `Tom & Jerry <b> "quoted" it's ]]> &amp;`
  const out = fill([{ shapes: shape('title', 'Hi {{name}}') }], { name: value })
  assert.equal(texts(out)[0].title, `Hi ${value}`)
  assert.match(slideXml(out), /Hi Tom &amp; Jerry &lt;b&gt; (&quot;|")quoted(&quot;|") it('|&apos;)s \]\]&gt; &amp;amp;/)
})

test('Vietnamese survives: values, accented placeholder names in either form, emoji, spaces at the ends', () => {
  const decomposed = 'Ke\u0302\u0301 hoa\u0323ch' // ế and ạ typed as base letter + combining marks
  const out = fill(
    [{ shapes: shape('title', '{{Tiêu đề}} – {{Nguye\u0302\u0303n}}') + shape('body', 'Gửi: {{lời nhắn}}', '{{ke\u0302\u0301 hoạch}}'), notes: shape('body', 'Ghi chú: {{lời nhắn}}') }],
    { 'Tiêu đề': 'Báo cáo tháng 5', 'Nguyễn': 'Nguyễn Văn Ạ', 'lời nhắn': ' Chúc mừng 🎉 Đỗ Thị Ẩn ', 'kế hoạch': decomposed },
  )
  const [slide] = texts(out)
  assert.equal(slide.title, 'Báo cáo tháng 5 – Nguyễn Văn Ạ')
  // read_pptx returns text in composed form (NFC), whatever way the value was stored.
  assert.equal(slide.text, 'Gửi:  Chúc mừng 🎉 Đỗ Thị Ẩn \n' + decomposed.normalize('NFC'))
  assert.equal(slide.notes, 'Ghi chú:  Chúc mừng 🎉 Đỗ Thị Ẩn ')
  assert.ok(slideXml(out).includes('<a:t>Gửi:  Chúc mừng 🎉 Đỗ Thị Ẩn </a:t>'))
})

test('two field names that differ only in how an accent is stored are refused', () => {
  assert.throws(() => fill([{ shapes: shape(null, '{{ê}}') }], { 'ê': 'a', 'e\u0302': 'b' }), /are the same name/)
})

test('every missing field is named and nothing is written', () => {
  const slides = [{ shapes: shape('title', '{{month}} {{team}}') + shape(null, '{{month}}'), notes: shape('body', '{{owner}}') }]
  assert.throws(() => fill(slides, { month: 'May' }), { message: 'The template has placeholders with no field value: {{team}}, {{owner}}. Add these fields and try again.' })
})

test('a value with no placeholder in the template is refused, as fill_docx does', () => {
  assert.throws(() => fill([{ shapes: shape(null, '{{a}}') }], { a: 'x', b: 'y', c: 'z' }), { message: 'These fields have no placeholder in the template: b, c. Add the placeholder or remove the field.' })
})

test('value rules match fill_docx: text or number, no control characters, no braces, no empty value', () => {
  const slides = [{ shapes: shape(null, '{{a}}') }]
  assert.throws(() => fill(slides, { a: 'x\ty' }), /control character/)
  assert.throws(() => fill(slides, { a: 'x\r\ny' }), /control character/)
  assert.throws(() => fill(slides, { a: 'x\u0007' }), /control character/)
  assert.throws(() => fill(slides, { a: '{{b}}' }), /looks like a placeholder/)
  assert.throws(() => fill(slides, { a: '  ' }), /is empty/)
  assert.throws(() => fill(slides, { a: 'x'.repeat(2001) }), /longer than 2000/)
  assert.throws(() => fill(slides, { 'a.b': 'x' }), /field name "a\.b" is not valid/)
  assert.throws(() => fill(slides, { a: true }), /must be text/)
})

test('an invalid placeholder name, a stray brace and a placeholder broken by a field or line break are refused with the slide named', () => {
  const two = shapes => [{ shapes: shape(null, 'fine') }, { shapes }]
  assert.throws(() => fill(two(shape(null, '{{a.b}}')), { a: 'x' }), { message: 'The placeholder "{{a.b}}" in slide 2 is not a valid name. Use letters, digits, spaces, _ or -, such as {{contact_name}}.' })
  assert.throws(() => fill(two(shape(null, 'Hi {{a')), { a: 'x' }), /The placeholder "\{\{a" in slide 2 is incomplete/)
  assert.throws(() => fill([{ shapes: shape(null, 'x'), notes: shape('body', 'a}} b') }], { a: 'x' }), /in the notes of slide 1 has no \{\{ before it/)
  const broken = box(run('{{na') + '<a:br><a:rPr lang="en"/></a:br>' + run('me}}'))
  assert.throws(() => fill([{ shapes: broken }], { name: 'x' }), /The placeholder \{\{name\}\} in slide 1 has a line break or a field, such as a date or a slide number, inside it\./)
})

test('a placeholder the tool cannot fill is refused instead of left in the deck', () => {
  const alt = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="S" descr="Logo of {{client}}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p>${run('{{client}}')}</a:p></p:txBody></p:sp>`
  assert.throws(() => fill([{ shapes: alt }], { client: 'Acme' }), /placeholder in ppt\/slides\/slide1\.xml .* not filled/)
  const field = box(`<a:fld id="{1}" type="datetime1"><a:rPr lang="en"/><a:t>{{when}}</a:t></a:fld>`)
  assert.throws(() => fill([{ shapes: field }], {}), /placeholder in ppt\/slides\/slide1\.xml/)
})

test('a slide with no placeholder is not touched', () => {
  const bytes = pptx([{ shapes: shape(null, 'Plain') }, { shapes: shape(null, '{{a}}') }])
  const before = unpack(bytes), after = unpack(fillPptx(bytes, { a: 'x' }))
  assert.deepEqual(after.get('ppt/slides/slide1.xml'), before.get('ppt/slides/slide1.xml'))
  assert.notDeepEqual(after.get('ppt/slides/slide2.xml'), before.get('ppt/slides/slide2.xml'))
})

test('layouts, masters, media and every other part are unchanged byte for byte, in the same order', () => {
  const parts = unpack(pptx([{ shapes: shape('title', '{{a}}'), notes: shape('body', '{{a}}') }, { shapes: shape(null, 'plain') }]))
  const layout = encode('<p:sldLayout><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Click to edit {x} &amp; Đỗ</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sldLayout>')
  parts.set('ppt/slideLayouts/slideLayout1.xml', layout)
  parts.set('ppt/slideMasters/slideMaster1.xml', encode('<p:sldMaster><p:cSld/></p:sldMaster>'))
  parts.set('ppt/theme/theme1.xml', encode('<a:theme name="Brand"/>'))
  parts.set('ppt/media/logo.png', Uint8Array.from({ length: 300 }, (_, i) => (i * 37) % 256))
  parts.set('ppt/presProps.xml', encode('<p:presentationPr/>'))
  parts.set('docProps/core.xml', encode('<cp:coreProperties/>'))
  const bytes = pack(parts)
  const result = unpack(fillPptx(bytes, { a: 'Hello' }))
  assert.deepEqual([...result.keys()], [...parts.keys()])
  const changed = [...parts.keys()].filter(path => !Buffer.from(parts.get(path)).equals(Buffer.from(result.get(path))))
  assert.deepEqual(changed, ['ppt/slides/slide1.xml', 'ppt/notesSlides/notesslide1.xml'])
})

test('a placeholder in a layout is left alone, and a deck with a placeholder only there needs no value', () => {
  const parts = unpack(pptx([{ shapes: shape(null, '{{a}}') }]))
  parts.set('ppt/slideLayouts/slideLayout1.xml', encode('<p:sldLayout><a:t>{{footer}}</a:t></p:sldLayout>'))
  const result = unpack(fillPptx(pack(parts), { a: 'x' }))
  assert.equal(decode(result.get('ppt/slideLayouts/slideLayout1.xml')), '<p:sldLayout><a:t>{{footer}}</a:t></p:sldLayout>')
})

test('a placeholder in a chart or diagram part is refused, not left unfilled', () => {
  const parts = unpack(pptx([{ shapes: shape(null, '{{a}}') }]))
  parts.set('ppt/charts/chart1.xml', encode('<c:chartSpace><c:v>{{b}}</c:v></c:chartSpace>'))
  assert.throws(() => fillPptx(pack(parts), { a: 'x' }), /placeholder in ppt\/charts\/chart1\.xml/)
})

test('a signed deck is refused', () => {
  const parts = unpack(pptx([{ shapes: shape(null, '{{a}}') }]))
  parts.set('_xmlsignatures/sig1.xml', encode('<Signature/>'))
  assert.throws(() => fillPptx(pack(parts), { a: 'x' }), /digitally signed/)
})

test('the result is a deck read_pptx reads again, in the same order, with hidden slides kept', () => {
  const out = fill([
    { shapes: shape('title', '{{a}}') + shape('body', 'Line {{b}}') },
    { show: false, shapes: shape('title', 'Hidden {{a}}'), notes: shape('body', 'N {{b}}') },
  ], { a: 'Alpha', b: 'Beta' })
  assert.deepEqual(texts(out), [
    { slide: 1, title: 'Alpha', text: 'Line Beta' },
    { slide: 2, hidden: true, title: 'Hidden Alpha', text: '', notes: 'N Beta' },
  ])
})

// --- the tool ---

function workspace(initial = {}) {
  const data = new Map(Object.entries(initial))
  const files = {
    exists: path => data.has(path),
    read: (path, options) => { assert.equal(options.encoding, 'base64'); assert.ok(data.has(path), `Unexpected read: ${path}`); return Buffer.from(data.get(path)).toString('base64') },
    write: (path, value) => { data.set(path, value); return { path, bytes: Buffer.byteLength(value) } },
  }
  const tools = makeTools(s => new Uint8Array(Buffer.from(s, 'base64')))
  return { data, call: (name, args) => tools.find(t => t.name === name).run(args, { files }) }
}

test('fill_pptx writes a new file, leaves the template alone and returns the path', () => {
  const template = pptx([{ shapes: shape('title', 'Hi {{name}}') }])
  const { call, data } = workspace({ 't.pptx': template })
  const result = JSON.parse(call('fill_pptx', { template: 't.pptx', values: { name: 'Ann' }, output: 'out.pptx' }))
  assert.deepEqual(result, { output: 'out.pptx' })
  assert.equal(data.get('t.pptx'), template)
  assert.equal(JSON.parse(call('read_pptx', { path: 'out.pptx' })).slides[0].title, 'Hi Ann')
})

test('fill_pptx refuses an output that exists, and a wrong extension', () => {
  const { call, data } = workspace({ 't.pptx': pptx([{ shapes: shape(null, '{{a}}') }]), 'out.pptx': 'keep' })
  assert.throws(() => call('fill_pptx', { template: 't.pptx', values: { a: 'x' }, output: 'out.pptx' }), { message: 'out.pptx already exists. Choose a new filename.' })
  assert.equal(data.get('out.pptx'), 'keep')
  assert.throws(() => call('fill_pptx', { template: 't.pptx', values: { a: 'x' }, output: 'out.docx' }), /^Error: Choose a \.pptx file\.$/)
  assert.throws(() => call('fill_pptx', { template: 't.pptm', values: { a: 'x' }, output: 'new.pptx' }), /^Error: Choose a \.pptx file\.$/)
  assert.throws(() => call('fill_pptx', { template: 'old.ppt', values: { a: 'x' }, output: 'new.pptx' }), /old PowerPoint 97–2003 format/)
})

test('fill_pptx says so when the template is not a PowerPoint presentation, and writes nothing', () => {
  const { call, data } = workspace({ 'word.pptx': docx('{{a}}') })
  assert.throws(() => call('fill_pptx', { template: 'word.pptx', values: { a: 'x' }, output: 'new.pptx' }), { message: 'This is not a PowerPoint (.pptx) presentation. Save it as .pptx and try again.' })
  assert.ok(!data.has('new.pptx'))
})

test('fill_pptx is not read-only and its description says it writes a new file and points to read_pptx', () => {
  const tool = makeTools(() => assert.fail()).find(t => t.name === 'fill_pptx')
  assert.ok(tool && !tool.readOnly)
  assert.match(tool.description, /new file only/)
  assert.match(tool.description, /read_pptx/)
})

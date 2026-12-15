// Elements are matched by namespace and local name, not by the prefix a file happens to use, as Word does.
import assert from 'node:assert/strict'
import { test } from 'node:test'
import { pack, unpack } from '../dev.openagentd/_archive.ts'
import { docxText, fillDocx } from '../dev.openagentd/_docx.ts'
import { fillPptx, pptxText } from '../dev.openagentd/_pptx.ts'
import { decode, encode } from '../dev.openagentd/_xml.ts'
import { docxBody, docxCharts, pptx, shape, wordChart } from './files.mjs'

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const WS = 'http://purl.oclc.org/ooxml/wordprocessingml/main'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'

function with_(file, parts) {
  const all = unpack(file)
  for (const [path, text] of Object.entries(parts)) all.set(path, encode(text))
  return pack(all)
}
const document = (inner, root = `xmlns:w="${W}"`) => with_(docxBody(''), { 'word/document.xml': `<w:document ${root}><w:body>${inner}</w:body></w:document>` })
const text = file => docxText(file).parts.map(p => p.text).join('|')
const run = s => `<w:r><w:t>${s}</w:t></w:r>`

test('WordprocessingML is read and filled under any prefix, and by the default namespace', () => {
  const renamed = `<x:p xmlns:x="${W}"><x:r><x:t>Pay {{amount}} VND</x:t></x:r></x:p>`
  assert.equal(text(document(renamed)), 'Pay {{amount}} VND')
  const filled = unpack(fillDocx(document(renamed), { amount: '1,000' }))
  assert.equal(decode(filled.get('word/document.xml')), `<w:document xmlns:w="${W}"><w:body><x:p xmlns:x="${W}"><x:r><x:t>Pay 1,000 VND</x:t></x:r></x:p></w:body></w:document>`)
  // A placeholder split across renamed runs.
  const split = `<x:p xmlns:x="${W}"><x:r><x:t>{{am</x:t></x:r><x:r><x:t>ount}}</x:t></x:r></x:p>`
  assert.equal(decode(unpack(fillDocx(document(split), { amount: '5' })).get('word/document.xml')).includes('<x:t>5</x:t>'), true)
  const plain = with_(docxBody(''), { 'word/document.xml': `<document xmlns="${W}"><body><p><r><t>Default</t></r></p></body></document>` })
  assert.equal(text(plain), 'Default')
  const strict = with_(docxBody(''), { 'word/document.xml': `<w:document xmlns:w="${WS}"><w:body><w:p>${run('Strict')}</w:p></w:body></w:document>` })
  assert.equal(text(strict), 'Strict')
})

test('an element in another namespace is not Word text, whatever its prefix', () => {
  assert.equal(text(document(`<w:p>${run('shown')}</w:p><w:p xmlns:w="urn:not-word"><w:r><w:t>hidden</w:t></w:r></w:p>`)), 'shown')
  const body = '<w:p><w:r><w:t>{{a}}</w:t></w:r></w:p>' + '<w:p xmlns:w="urn:not-word"><w:r><w:t>{{b}}</w:t></w:r></w:p>'
  // The second {{b}} is no text of the document: it is not filled, and the template is refused for it.
  assert.throws(() => fillDocx(document(body), { a: 'A' }), /placeholder in word\/document\.xml/)
  assert.throws(() => text(document('<w:p><w:r><w:t>x</w:t></w:r></w:p>', '')), /Damaged Office XML/) // w is not bound: Word cannot open it either
})

test('an altChunk is refused whatever its prefix, and not when its prefix is another namespace', () => {
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const chunk = tag => `<w:p><w:r><w:t>{{a}}</w:t></w:r></w:p>${tag}`
  assert.throws(() => fillDocx(document(chunk('<w:altChunk xmlns:r="' + r + '" r:id="rId7"/>')), { a: 'v' }), /altChunk/)
  assert.throws(() => fillDocx(document(chunk(`<x:altChunk xmlns:x="${W}" xmlns:r="${r}" r:id="rId7"/>`)), { a: 'v' }), /altChunk/)
  assert.throws(() => fillDocx(document(chunk(`<w:altChunk xmlns:w="${WS}" xmlns:r="${r}" r:id="rId7"/>`)), { a: 'v' }), /altChunk/)
  assert.equal(unpack(fillDocx(document(chunk('<w:altChunk xmlns:w="urn:other"/>')), { a: 'v' })).size > 0, true)
})

const alternate = (requires, declare = '') => `<mc:AlternateContent xmlns:mc="${MC}" ${declare}><mc:Choice Requires="${requires}">${run('choice')}</mc:Choice><mc:Fallback>${run('fallback')}</mc:Fallback></mc:AlternateContent>`
const read = (requires, declare) => text(document(`<w:p>${alternate(requires, declare)}</w:p>`))

test('mc:Choice is read when its Requires namespaces are understood, otherwise mc:Fallback', () => {
  assert.equal(read('wps', `xmlns:wps="${WPS}"`), 'choice')
  assert.equal(read('w', ''), 'choice')
  assert.equal(read('wps w', `xmlns:wps="${WPS}"`), 'choice')
  assert.equal(read('zzz', 'xmlns:zzz="urn:future"'), 'fallback')
  assert.equal(read('wps zzz', `xmlns:wps="${WPS}" xmlns:zzz="urn:future"`), 'fallback')
  assert.equal(read('nowhere', ''), 'fallback') // a prefix that is not declared
  assert.equal(read('', ''), 'fallback')
  const second = `<w:p><mc:AlternateContent xmlns:mc="${MC}" xmlns:f="urn:future" xmlns:wps="${WPS}"><mc:Choice Requires="f">${run('one')}</mc:Choice><mc:Choice Requires="wps">${run('two')}</mc:Choice><mc:Choice Requires="wps">${run('three')}</mc:Choice><mc:Fallback>${run('fallback')}</mc:Fallback></mc:AlternateContent></w:p>`
  assert.equal(text(document(second)), 'two')
  // mc elements that are not in the markup compatibility namespace are not special.
  assert.equal(text(document(`<w:p><mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice>${run('a')}</mc:Choice><mc:Fallback>${run('b')}</mc:Fallback></mc:AlternateContent></w:p>`)), 'ab')
  // Nested, and under another prefix.
  const nested = `<w:p><m:AlternateContent xmlns:m="${MC}" xmlns:wps="${WPS}"><m:Choice Requires="wps"><m:AlternateContent><m:Choice Requires="q" xmlns:q="urn:future">${run('x')}</m:Choice><m:Fallback>${run('inner fallback')}</m:Fallback></m:AlternateContent></m:Choice><m:Fallback>${run('outer fallback')}</m:Fallback></m:AlternateContent></w:p>`
  assert.equal(text(document(nested)), 'inner fallback')
})

test('a fill fills a placeholder in every copy of an mc:AlternateContent', () => {
  const body = `<w:p>${run('{{a}}')}</w:p><w:p>${alternate('wps', `xmlns:wps="${WPS}"`).replace('choice', '{{a}}').replace('fallback', '{{a}}')}</w:p>`
  const out = decode(unpack(fillDocx(document(body), { a: 'V' })).get('word/document.xml'))
  assert.equal(out.includes('{{'), false)
  assert.equal(out.split('<w:t>V</w:t>').length - 1, 3)
})

const slide = (shapes, root = `xmlns:p="${P}" xmlns:a="${A}"`) => `<p:sld ${root}><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:sld>`
const deck = xml => with_(pptx([{ shapes: '' }]), { 'ppt/slides/slide1.xml': xml })

test('PresentationML and DrawingML are read and filled under any prefix', () => {
  const renamed = `<q:sp xmlns:q="${P}"><q:nvSpPr><q:cNvPr id="2" name="S"/><q:cNvSpPr/><q:nvPr><q:ph type="title"/></q:nvPr></q:nvSpPr><q:txBody><d:bodyPr xmlns:d="${A}"/><d:p xmlns:d="${A}"><d:r><d:t>Sales {{month}}</d:t></d:r></d:p></q:txBody></q:sp>`
  const file = deck(slide(renamed))
  assert.deepEqual(pptxText(file).slides.map(s => s.title), ['Sales {{month}}'])
  const filled = unpack(fillPptx(file, { month: 'May' }))
  assert.match(decode(filled.get('ppt/slides/slide1.xml')), /<d:t>Sales May<\/d:t>/)
  const foreign = `<p:sp><p:txBody><a:p xmlns:a="urn:not-drawingml"><a:r><a:t>hidden</a:t></a:r></a:p></p:txBody></p:sp>` + shape('', 'shown')
  assert.equal(pptxText(deck(slide(foreign))).slides[0].text, 'shown')
  const choice = `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="future" xmlns:future="urn:future">${shape('', 'new')}</mc:Choice><mc:Fallback>${shape('', 'old')}</mc:Fallback></mc:AlternateContent>`
  assert.equal(pptxText(deck(slide(choice))).slides[0].text, 'old')
})

test('a chart is found by the namespace of its relationship id, not the prefix', () => {
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
  const chart = `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>4</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`
  const frame = attr => `<w:p><w:r><w:drawing><k:chart xmlns:k="${C}" xmlns:q="${R}" xmlns:z="urn:other" ${attr}/></w:drawing></w:r></w:p>`
  assert.deepEqual(docxText(docxCharts(frame('q:id="rIdC1"'), [chart])).parts[0].charts[0].series[0].values, [4])
  assert.equal(docxText(docxCharts(frame('z:id="rIdC1"'), [chart])).parts.length, 0)
  assert.equal(wordChart(1).includes('c:chart'), true)
})

test('a namespace named like an object property is just another namespace', () => {
  assert.equal(text(document(`<w:p>${run('shown')}</w:p><w:p xmlns:w="constructor"><w:r><w:t>hidden</w:t></w:r></w:p><w:p xmlns:w="__proto__"><w:r><w:t>hidden</w:t></w:r></w:p>`)), 'shown')
})

test('a line break or a space put into a renamed prefix keeps that prefix', () => {
  const body = `<word:p xmlns:word="${W}"><word:r><word:t>{{a}} end</word:t></word:r></word:p>`
  const out = fillDocx(document(body), { a: 'one\ntwo' })
  const xml = decode(unpack(out).get('word/document.xml'))
  assert.match(xml, /<word:t>one<\/word:t><word:br\/><word:t xml:space="preserve">two end<\/word:t>/)
  assert.equal(text(out), 'one\ntwo end')
  const spaced = fillDocx(document(`<word:p xmlns:word="${W}"><word:r><word:t>{{a}}</word:t></word:r></word:p>`), { a: ' x ' })
  assert.match(decode(unpack(spaced).get('word/document.xml')), /<word:t xml:space="preserve"> x <\/word:t>/)
  const plain = with_(docxBody(''), { 'word/document.xml': `<document xmlns="${W}"><body><p><r><t>{{a}}</t></r></p></body></document>` })
  assert.equal(text(fillDocx(plain, { a: 'one\ntwo' })), 'one\ntwo')
  const slideXml = `<q:sp xmlns:q="${P}"><q:txBody><draw:p xmlns:draw="${A}"><draw:r><draw:rPr b="1"/><draw:t>{{a}}</draw:t></draw:r></draw:p></q:txBody></q:sp>`
  const filled = fillPptx(deck(slide(slideXml)), { a: 'one\ntwo' })
  assert.match(decode(unpack(filled).get('ppt/slides/slide1.xml')), /<draw:t>one<\/draw:t><\/draw:r><draw:br><draw:rPr b="1"\/><\/draw:br><draw:r><draw:rPr b="1"\/><draw:t>two<\/draw:t>/)
  assert.equal(pptxText(filled).slides[0].text, 'one\ntwo')
})

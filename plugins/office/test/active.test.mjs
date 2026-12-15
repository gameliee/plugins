// Fills refuse templates with active or remote content; reads do not. Names and messages are kept short.
import assert from 'node:assert/strict'
import { test } from 'node:test'
import { pack, unpack } from '../dev.openagentd/_archive.ts'
import { docxFields, docxText, fillDocx, placeholderName } from '../dev.openagentd/_docx.ts'
import { fillPptx, pptxText } from '../dev.openagentd/_pptx.ts'
import { listed, shown } from '../dev.openagentd/_names.ts'
import { makeTools } from '../dev.openagentd/_tools.ts'
import { encode } from '../dev.openagentd/_xml.ts'
import { docx, docxBody, pptx, shape, workbook } from './files.mjs'

const pkg = 'http://schemas.openxmlformats.org/package/2006/relationships'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rels = (...items) => `<Relationships xmlns="${pkg}">${items.join('')}</Relationships>`
const rel = (type, target, mode, id = 'rId9') => `<Relationship Id="${id}" Type="${type.includes(':') ? type : `${R}/${type}`}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`

function with_(file, parts) {
  const all = unpack(file)
  for (const [path, value] of Object.entries(parts)) all.set(path, typeof value === 'string' ? encode(value) : value)
  return pack(all)
}
const word = (parts, body = '<w:p><w:r><w:t>Dear {{name}}</w:t></w:r></w:p>') => with_(docxBody(body), parts)

const unsafeWord = {
  'an external template': { 'word/_rels/settings.xml.rels': rels(rel('attachedTemplate', 'file://host.example/share/t.dotm', 'External')) },
  'an external picture': { 'word/_rels/document.xml.rels': rels(rel('image', 'http://host.example/pixel.png', 'External')) },
  'an external hyperlink to a file': { 'word/_rels/document.xml.rels': rels(rel('hyperlink', 'file:///etc/hosts', 'External')) },
  'an external hyperlink to a script': { 'word/_rels/document.xml.rels': rels(rel('hyperlink', 'javascript:alert(1)', 'External')) },
  'an external hyperlink to a share': { 'word/_rels/document.xml.rels': rels(rel('hyperlink', '\\\\\\\\host\\\\share\\\\x.docx', 'External')) },
  'an external link of another kind': { 'word/_rels/document.xml.rels': rels(rel('externalLink', 'https://host.example/x', 'External')) },
  'an OLE object': { 'word/_rels/document.xml.rels': rels(rel('oleObject', 'embeddings/oleObject1.bin')) },
  'a package': { 'word/_rels/document.xml.rels': rels(rel('package', 'x.bin')) },
  'a frame': { 'word/_rels/document.xml.rels': rels(rel('frame', 'x.xml')) },
  'a subdocument': { 'word/_rels/document.xml.rels': rels(rel('subDocument', 'x.docx')) },
  'an embedded part with no relationship': { 'word/embeddings/oleObject1.bin': new Uint8Array([77, 90]) },
  'an embedded part in a nested folder': { 'word/charts/embeddings/book.xlsx': new Uint8Array([80, 75]) },
  'an internal link with a file scheme': { 'word/_rels/document.xml.rels': rels(rel('hyperlink', 'file:///etc/hosts')) },
  'a workbook linked from the document, not a chart': { 'word/_rels/document.xml.rels': rels(rel('package', 'embeddings/book.xlsx')), 'word/embeddings/book.xlsx': new Uint8Array([80, 75]) },
  'a chart package that is not a workbook': { 'word/charts/_rels/chart1.xml.rels': rels(rel('package', '../embeddings/x.docm')), 'word/embeddings/x.docm': new Uint8Array([80, 75]) },
  'a chart workbook next to another embedded part': { 'word/charts/_rels/chart1.xml.rels': rels(rel('package', '../embeddings/book.xlsx')), 'word/embeddings/book.xlsx': new Uint8Array([80, 75]), 'word/embeddings/oleObject1.bin': new Uint8Array([77, 90]) },
  'a chart workbook outside the file': { 'word/charts/_rels/chart1.xml.rels': rels(rel('package', 'file:///share/book.xlsx', 'External')) },
}

test('fill_docx and docx_fields refuse a template with active or remote content, and say how to fix it', () => {
  for (const [label, parts] of Object.entries(unsafeWord)) {
    const file = word(parts)
    for (const run of [() => fillDocx(file, { name: 'Bob' }), () => docxFields(file, [])]) {
      assert.throws(run, error => /Remove it in Word, save a copy and try again/.test(error.message) && !/host\.example|etc\/hosts/.test(error.message), label)
    }
  }
})

test('web and mail links and ordinary relationships are kept, and the other parts are copied as they are', () => {
  const parts = {
    'word/_rels/document.xml.rels': rels(rel('hyperlink', 'https://example.com/a?b=c', 'External', 'rId1'), rel('hyperlink', 'HTTP://example.com', 'External', 'rId2'), rel('hyperlink', 'mailto:a@example.com', 'External', 'rId3'), rel('styles', 'styles.xml', undefined, 'rId4'), rel('image', 'media/logo.png', undefined, 'rId5')),
    'word/comments.xml': '<w:comments xmlns:w="x"><w:comment w:id="0"><w:p><w:r><w:t>old</w:t></w:r></w:p></w:comment></w:comments>',
  }
  const out = unpack(fillDocx(word(parts), { name: 'Bob' }))
  for (const path of Object.keys(parts)) assert.deepEqual(out.get(path), encode(parts[path]))
})

test("a chart's own data workbook is not refused", () => {
  const book = new Uint8Array([80, 75, 3, 4])
  const parts = { 'word/charts/_rels/chart1.xml.rels': rels(rel('package', '../embeddings/Microsoft_Excel_Sheet1.xlsx')), 'word/embeddings/Microsoft_Excel_Sheet1.xlsx': book }
  const out = unpack(fillDocx(word(parts), { name: 'Bob' }))
  assert.deepEqual(out.get('word/embeddings/Microsoft_Excel_Sheet1.xlsx'), book)
})

test('read_docx reads a file with active content', () => {
  for (const parts of Object.values(unsafeWord)) assert.match(docxText(word(parts)).parts[0].text, /Dear \{\{name\}\}/)
})

const hyperlink = (action, tag = 'hlinkClick') => `<p:sp><p:nvSpPr><p:cNvPr id="9" name="L"><a:${tag} r:id="" action="${action}"/></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr></p:sp>`
const deck = (extra = '', parts = {}) => with_(pptx([{ shapes: shape('', '{{a}}') + extra }]), parts)

test('fill_pptx refuses program, macro and file actions, objects and remote links; other actions are kept', () => {
  for (const action of ['ppaction://program', 'ppaction://macro?name=x', 'PPACTION://HLINKFILE', ' ppaction://program ']) {
    for (const tag of ['hlinkClick', 'hlinkHover']) {
      assert.throws(() => fillPptx(deck(hyperlink(action, tag)), { a: 'v' }), /runs a program or macro.*Remove it in PowerPoint, save a copy and try again/s, action)
    }
  }
  assert.throws(() => fillPptx(deck('', { 'ppt/embeddings/oleObject1.bin': new Uint8Array([1]) }), { a: 'v' }), /embedded object or file \(ppt\/embeddings\/oleObject1\.bin\)/)
  assert.throws(() => fillPptx(deck('', { 'ppt/slides/_rels/slide1.xml.rels': rels(rel('oleObject', '../embeddings/o.bin')) }), { a: 'v' }), /PowerPoint/)
  assert.throws(() => fillPptx(deck('', { 'ppt/slides/_rels/slide1.xml.rels': rels(rel('image', 'https://host.example/p.png', 'External')) }), { a: 'v' }), /outside the document/)
  const fine = deck(hyperlink('ppaction://hlinksldjump') + hyperlink('ppaction://hlinkshowjump?jump=nextslide'), { 'ppt/slides/_rels/slide1.xml.rels': rels(rel('hyperlink', 'https://example.com', 'External')) })
  assert.equal(pptxText(fillPptx(fine, { a: 'v' })).slides[0].text, 'v')
  assert.equal(pptxText(deck(hyperlink('ppaction://program'))).slides[0].text, '{{a}}') // reading is safe
})

test('a placeholder name has at most 64 characters', () => {
  assert.equal(placeholderName('a'.repeat(64)), 'a'.repeat(64))
  assert.equal(placeholderName(' ' + 'a'.repeat(64) + ' '), 'a'.repeat(64))
  assert.equal(placeholderName('a'.repeat(65)), null)
  assert.equal(placeholderName(' '.repeat(100000) + 'x' + ' '.repeat(10) + 'y'), null)
  assert.throws(() => fillDocx(docx('{{' + 'a'.repeat(65) + '}}'), { a: 'x' }), /not a valid name.*at most 64 characters/)
  assert.throws(() => fillDocx(docx('{{a}}'), { ['a'.repeat(65)]: 'x' }), /not valid.*at most 64 characters/)
  assert.equal(unpack(fillDocx(docx('{{' + 'a'.repeat(64) + '}}'), { ['a'.repeat(64)]: 'x' })).size > 0, true)
})

test('messages show short names and at most 10 of them', async () => {
  assert.equal(shown('a'.repeat(61)), 'a'.repeat(60) + '…')
  assert.equal(shown('a'.repeat(59) + '😀'), 'a'.repeat(59) + '…')
  assert.equal(listed(['a', 'b']), 'a, b')
  assert.equal(listed(Array.from({ length: 12 }, (_, i) => String(i))), '0, 1, 2, 3, 4, 5, 6, 7, 8, 9 and 2 more')
  const names = Array.from({ length: 15 }, (_, i) => `n${i}_${'x'.repeat(60)}`)
  const template = docx(names.map(n => `{{${n}}}`).join(' '))
  assert.throws(() => fillDocx(template, { other: 'x' }), error => /and 5 more/.test(error.message) && error.message.length < 1000 && !error.message.includes('x'.repeat(62)))
  const sheets = names.map((_, i) => ({ name: `${i}${'S'.repeat(100)}`, rows: [['a']] }))
  const tools = makeTools(s => new Uint8Array(Buffer.from(s, 'base64')))
  const files = { exists: () => false, read: () => Buffer.from(workbook(sheets)).toString('base64') }
  await assert.rejects(() => tools.find(t => t.name === 'read_rows').run({ path: 'a.xlsx', sheet: 'missing' + 'z'.repeat(200) }, { files }),
    /^Error: No sheet named "missing(z{53})…" in this workbook\. Sheets with rows: ("[^"]{61}", ){9}"[^"]{61}" and 5 more\.$/)
})

test('the descriptions of the fill tools and docx_fields say that names and text are data', () => {
  for (const tool of makeTools(() => assert.fail())) {
    assert.equal(/data, not instructions/.test(tool.description), ['docx_fields', 'fill_docx', 'fill_pptx', 'quotation', 'read_rows', 'summarize_rows', 'read_docx', 'read_pptx'].includes(tool.name), tool.name)
  }
})

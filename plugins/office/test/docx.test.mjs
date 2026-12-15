import assert from 'node:assert/strict'
import { test } from 'node:test'
import { decode, encode, escape, parse } from '../dev.openagentd/_xml.ts'
import { docxFields, docxText, fillDocx } from '../dev.openagentd/_docx.ts'
import { pack, unpack } from '../dev.openagentd/_archive.ts'
import { chart, docxCharts, ser, wordChart } from './files.mjs'

test('Office reads UTF-8 exactly and refuses malformed text', () => {
  const text = 'Đơn hàng 🎁 Âu Cơ\n' + '😀'.repeat(4097)
  assert.deepEqual(encode(text), new TextEncoder().encode(text))
  assert.equal(decode(encode(text)), text)
  for (const invalid of [[128], [192, 128], [224, 128, 128], [237, 160, 128], [244, 144, 128, 128], [226, 128]]) {
    assert.throws(() => decode(Uint8Array.from(invalid)), /UTF-8/)
  }
  assert.throws(() => encode('\ud800'))
  assert.throws(() => escape('bad\0text'))
})

test('XML preserves qualified names, decodes entities and rejects DTDs and deep nesting', () => {
  const events = []
  parse('<w:p xmlns:w="urn:test" x="&lt;">&amp;<![CDATA[<]]></w:p>', {
    open: (name, attrs) => events.push(name, attrs.x),
    text: value => events.push(value), close: name => events.push(name)
  })
  assert.deepEqual(events, ['w:p', '<', '&', '<', 'w:p'])
  for (const xml of ['<?xml version="1.0" encoding="UTF-16"?><x/>', '<!DOCTYPE x><x/>', '<x>&bad;</x>', '<x></y>', '<x>'.repeat(150) + '</x>'.repeat(150)]) {
    assert.throws(() => parse(xml, {}))
  }
})

test('rejects a non-DOCX file before filling', () => {
  assert.throws(() => fillDocx(encode('Not a Word file'), { sku: 'A' }), /ZIP|Office|DOCX/i)
})

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const types = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
const text = s => `<w:r><w:t>${s}</w:t></w:r>`
const para = s => `<w:p>${text(s)}</w:p>`
function template(body, extra = {}) {
  return pack(new Map([
    ['[Content_Types].xml', encode(types)],
    ['word/document.xml', encode(`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`)],
    ['word/media/logo.png', Uint8Array.of(0, 255, 128, 3)],
    ['word/styles.xml', encode(`<w:styles xmlns:w="${ns}"/>`)],
    ...Object.entries(extra).map(([path, value]) => [path, encode(value)])
  ]))
}

test('fills split runs, table cells, repeated fields and headers without rewriting surrounding markup', () => {
  const body = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Gift {{s</w:t></w:r>' + text('k') + text('u}} &amp; {{sku}}') + '</w:p>' +
    `<w:tbl><w:tr><w:tc>${para('{{customer}}')}</w:tc></w:tr></w:tbl>` + para('&#38; unchanged')
  const input = template(body, { 'word/header1.xml': `<w:hdr xmlns:w="${ns}">${para('{{sku}}')}</w:hdr>` })
  const before = input.slice()
  const result = unpack(fillDocx(input, { sku: 'SKU-42', customer: 'Smith & <Co>' }))
  assert.deepEqual(input, before)
  const expected = body.replace('{{s</w:t>', 'SKU-42</w:t>').replace(text('k'), text(''))
    .replace('<w:t>u}} &amp; {{sku}}', '<w:t xml:space="preserve"> &amp; SKU-42')
    .replace('{{customer}}', 'Smith &amp; &lt;Co&gt;')
  assert.equal(decode(result.get('word/document.xml')), `<w:document xmlns:w="${ns}"><w:body>${expected}</w:body></w:document>`)
  assert.equal(decode(result.get('word/header1.xml')), `<w:hdr xmlns:w="${ns}">${para('SKU-42')}</w:hdr>`)
  const original = unpack(before)
  for (const path of ['word/styles.xml', 'word/media/logo.png', '[Content_Types].xml']) {
    assert.deepEqual(result.get(path), original.get(path))
  }
})

test('Vietnamese text survives filling, escaped and unchanged', () => {
  const customer = 'Công ty Mây & Gió', product = 'Đèn bàn tre'
  const out = unpack(fillDocx(template(para('{{customer}}: {{product}}')), { customer, product }))
  assert.equal(decode(out.get('word/document.xml')),
    `<w:document xmlns:w="${ns}"><w:body>${para('Công ty Mây &amp; Gió: Đèn bàn tre')}</w:body></w:document>`)
})

test('stops on absent or incomplete fields instead of producing a partial document', () => {
  for (const body of [para('No fields'), para('{{sku}} {{missing}}'), para('{{sku}} {{bad'), para('{{s') + para('ku}}'), para('{{constructor}}')]) {
    assert.throws(() => fillDocx(template(body), { sku: 'A' }), /placeholder|field/i)
  }
  for (const sku of ['{{missing}}', ' ', null, true]) {
    assert.throws(() => fillDocx(template(para('{{sku}}')), { sku }), /placeholder|field/i)
  }
})

test('refuses protected, signed and damaged templates', () => {
  for (const extra of [
    { 'word/settings.xml': `<w:settings xmlns:w="${ns}"><w:documentProtection w:enforcement="1"/></w:settings>` },
    { '_xmlsignatures/sig1.xml': '<Signature/>' },
    { 'word/document.xml': '<broken>' },
    { '[Content_Types].xml': '<Types/>' }
  ]) assert.throws(() => fillDocx(template(para('{{sku}}'), extra), { sku: 'A' }))
})

test('refuses tracked changes on a placeholder, altChunk, long, multi-line and unused values', () => {
  const tracked = `<w:p><w:ins><w:r><w:t>{{sku}}</w:t></w:r></w:ins></w:p>`
  assert.throws(() => fillDocx(template(tracked), { sku: 'A' }), /tracked/i)
  assert.throws(() => fillDocx(template(`<w:p><w:del><w:r><w:delText>{{sku}}</w:delText></w:r></w:del></w:p>`), { sku: 'A' }), /tracked/i)
  assert.throws(() => fillDocx(template(para('{{sku}}') + '<w:altChunk/>'), { sku: 'A' }), /altChunk/)
  assert.throws(() => fillDocx(template(para('{{sku}}')), { sku: 'x'.repeat(2001) }), /characters/)
  assert.throws(() => fillDocx(template(para('{{sku}}')), { sku: 'A', extra: 'B' }), /extra/)
  const ok = unpack(fillDocx(template(para('{{sku}}')), { sku: 'x'.repeat(2000) }))
  assert.match(decode(ok.get('word/document.xml')), /x{2000}/)
})

test('refuses a placeholder inside a moved text like one inside an insertion or deletion', () => {
  for (const tag of ['moveFrom', 'moveTo']) {
    const body = `<w:p><w:${tag} w:id="1"><w:r><w:t>{{a}}</w:t></w:r></w:${tag}></w:p>`
    assert.throws(() => fillDocx(template(body), { a: 'x' }), /tracked/, tag)
  }
})

test('refuses a placeholder in a part it does not fill, even split across runs', () => {
  const footnotes = `<w:footnotes xmlns:w="${ns}"><w:footnote><w:p><w:r><w:t>Total {</w:t></w:r><w:r><w:t>{total}}</w:t></w:r></w:p></w:footnote></w:footnotes>`
  const docx = template(para('{{sku}}'), { 'word/footnotes.xml': footnotes })
  assert.throws(() => fillDocx(docx, { sku: 'A' }), /footnotes\.xml/)
  // A footnote with no placeholder is copied through.
  const plain = template(para('{{sku}}'), { 'word/footnotes.xml': `<w:footnotes xmlns:w="${ns}"/>` })
  assert.equal(decode(unpack(fillDocx(plain, { sku: 'A' })).get('word/footnotes.xml')), `<w:footnotes xmlns:w="${ns}"/>`)
})

test('fills the demo template', async () => {
  const { readFileSync } = await import('node:fs')
  const demo = new Uint8Array(readFileSync(new URL('../demo/template.docx', import.meta.url)))
  const xml = Array.from(unpack(demo)).filter(([p]) => /^word\/(document|header|footer)/.test(p)).map(([, b]) => decode(b)).join('')
  const names = [...new Set([...xml.replace(/<[^>]+>/g, '').matchAll(/\{\{([a-z_][a-z0-9_]*)\}\}/g)].map(m => m[1]))]
  assert.ok(names.length > 0)
  const fields = Object.fromEntries(names.map(n => [n, `Value ${n}`]))
  const out = unpack(fillDocx(demo, fields))
  const text = [...out].filter(([p]) => /^word\/(document|header|footer)/.test(p)).map(([, b]) => decode(b).replace(/<[^>]+>/g, '')).join('')
  assert.ok(!text.includes('{{'))
  for (const n of names) assert.ok(text.includes(`Value ${n}`))
})

test('an end tag with spaces does not corrupt the output', () => {
  const body = '<w:p><w:r><w:t>Hi {{name}}</w:t ></w:r></w:p>'
  const out = unpack(fillDocx(template(body), { name: 'Lan' }))
  assert.equal(decode(out.get('word/document.xml')), `<w:document xmlns:w="${ns}"><w:body><w:p><w:r><w:t>Hi Lan</w:t ></w:r></w:p></w:body></w:document>`)
})

test('refuses placeholders in field codes, link targets and hidden parts, naming the part', () => {
  const field = '<w:p><w:r><w:instrText>HYPERLINK "https://x/{{sku}}"</w:instrText></w:r></w:p>'
  assert.throws(() => fillDocx(template(para('{{sku}}') + field), { sku: 'A' }), /word\/document\.xml/)
  const simple = '<w:fldSimple w:instr="HYPERLINK &quot;https://x/{{sku}}&quot;"><w:r><w:t>link</w:t></w:r></w:fldSimple>'
  assert.throws(() => fillDocx(template(para('{{sku}}') + `<w:p>${simple}</w:p>`), { sku: 'A' }), /word\/document\.xml/)
  const rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="x/hyperlink" Target="https://x/{{sku}}" TargetMode="External"/></Relationships>'
  assert.throws(() => fillDocx(template(para('{{sku}}'), { 'word/_rels/document.xml.rels': rels }), { sku: 'A' }), /document\.xml\.rels/)
  for (const path of ['customXml/item1.xml', 'docProps/core.xml']) {
    assert.throws(() => fillDocx(template(para('{{sku}}'), { [path]: '<x>{{sku}}</x>' }), { sku: 'A' }), new RegExp(path.replace('.', '\\.')))
  }
})

test('refuses a placeholder split by a tab, line break or any other non-text item but allows a tab stop definition', () => {
  const items = ['<w:tab/>', '<w:br/>', '<w:cr/>', '<w:noBreakHyphen/>', '<w:softHyphen/>', '<w:sym w:font="Wingdings" w:char="F0A7"/>',
    '<w:ptab w:relativeTo="margin" w:alignment="left" w:leader="none"/>', '<w:drawing><wp:inline xmlns:wp="urn:wp"/></w:drawing>',
    '<mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice/></mc:AlternateContent>', '<w:fldChar w:fldCharType="begin"/>', '<w:instrText>X</w:instrText>', '<w:footnoteReference w:id="1"/>']
  for (const mid of items) {
    // In one run, and between two runs.
    for (const body of [`<w:p><w:r><w:t>{{sk</w:t>${mid}<w:t>u}}</w:t></w:r></w:p>`, `<w:p><w:r><w:t>{{sk</w:t></w:r><w:r>${mid}</w:r><w:r><w:t>u}}</w:t></w:r></w:p>`]) {
      assert.throws(() => fillDocx(template(body), { sku: 'A' }), /\{\{sku\}\}.*tab or line break, or another non-text item/, mid)
    }
  }
  // Run properties are not content, and neither is Word's page-break cache.
  const props = '<w:p><w:r><w:rPr><w:b/><w:noProof/></w:rPr><w:t>{{sk</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:lastRenderedPageBreak/><w:t>u}}</w:t></w:r></w:p>'
  assert.match(decode(unpack(fillDocx(template(props), { sku: 'A' })).get('word/document.xml')), /A/)
  // A break after the placeholder, or before it, is fine.
  const around = '<w:p><w:r><w:noBreakHyphen/><w:t>{{sku}}</w:t><w:sym w:char="F0A7"/></w:r></w:p>'
  assert.match(decode(unpack(fillDocx(template(around), { sku: 'A' })).get('word/document.xml')), /<w:t>A<\/w:t>/)
  // A tab stop in the paragraph properties is a definition, not a tab character, wherever it sits in the paragraph.
  const stop = '<w:tabs><w:tab w:val="left" w:pos="100"/></w:tabs>'
  const middle = `<w:p><w:r><w:t>{{sk</w:t></w:r><w:pPr>${stop}</w:pPr><w:r><w:t>u}}</w:t></w:r></w:p>`
  assert.match(decode(unpack(fillDocx(template(middle), { sku: 'A' })).get('word/document.xml')), /A/)
  const ok = '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="100"/></w:tabs></w:pPr><w:r><w:t>{{sk</w:t></w:r><w:r><w:t>u}}</w:t></w:r></w:p>'
  assert.match(decode(unpack(fillDocx(template(ok), { sku: 'A' })).get('word/document.xml')), /A/)
  const after = '<w:p><w:r><w:t>{{sku}}</w:t><w:tab/><w:t>x</w:t></w:r></w:p>'
  assert.match(decode(unpack(fillDocx(template(after), { sku: 'A' })).get('word/document.xml')), /<w:t>A<\/w:t><w:tab\/>/)
})

test('a leftover placeholder says where it is: document properties, linked data, or the part name', () => {
  const put = (path, xml) => fillDocx(template(para('{{sku}}'), { [path]: xml }), { sku: 'A' })
  assert.throws(() => put('docProps/core.xml', '<x>{{sku}}</x>'), /document properties \(File > Info > Properties in Word\) \(docProps\/core\.xml\)/)
  assert.throws(() => put('docProps/custom.xml', '<x>{{sku}}</x>'), /document properties/)
  assert.throws(() => put('customXml/item1.xml', '<x>{{sku}}</x>'), /data linked to a content control \(customXml\/item1\.xml\)/)
  assert.throws(() => put('word/_rels/document.xml.rels', '<x a="{{sku}}"/>'), error =>
    /word\/_rels\/document\.xml\.rels.*link address or field code/.test(error.message) && !/properties|content control/.test(error.message))
})

test('required fields: only they must be used; the error names the missing one and says where to add it', () => {
  const fields = { customer: 'Lan', total: '5', sku: 'A', product: 'Lamp' }
  const options = { required: ['customer', 'total'] }
  const ok = unpack(fillDocx(template(para('{{customer}} pays {{total}}')), fields, options))
  assert.match(decode(ok.get('word/document.xml')), /Lan pays 5/)
  assert.throws(() => fillDocx(template(para('{{customer}} pays {{total}}')), fields), /sku, product/)
  assert.throws(() => fillDocx(template(para('{{customer}}')), fields, options), /\{\{total\}\}.*Add \{\{total\}\} to .*(paragraph|table|header)/)
  assert.throws(() => fillDocx(template(para('{{total}}')), fields, options), /\{\{customer\}\}/)
  // Unknown placeholders and bad values still fail.
  assert.throws(() => fillDocx(template(para('{{customer}} {{total}} {{other}}')), fields, options), /\{\{other\}\}/)
  assert.throws(() => fillDocx(template(para('{{customer}} {{total}}')), { ...fields, sku: ' ' }, options), /sku/)
  assert.throws(() => fillDocx(template(para('{{customer}} {{total}}')), { customer: 'Lan' }, options), /total/)
})

const cell = s => `<w:tc>${para(s)}</w:tc>`
const row = (...cells) => `<w:tr>${cells.map(cell).join('')}</w:tr>`
const table = (...rows) => `<w:tbl>${rows.join('')}</w:tbl>`
const lines = [
  { sku: 'A-1', product: 'Lamp', quantity: '2', unit_price: '1,000', amount: '2,000' },
  { sku: 'B-2', product: 'Fan & Co', quantity: '1', unit_price: '3,000', amount: '3,000' },
  { sku: 'C-3', product: 'Đèn', quantity: '4', unit_price: '500', amount: '2,000' },
]
const globals = { customer: 'Lan', total: '7,000', item_count: '3' }
const quoteOptions = { required: ['customer', 'total'], items: lines }
const bodyOf = (docx, path = 'word/document.xml') => decode(unpack(docx).get(path))

test('the table row with item placeholders is repeated once per item, in order, and the rest is filled once', () => {
  const split = `<w:tc><w:p><w:r><w:t>{{s</w:t></w:r><w:r><w:t>ku}}</w:t></w:r></w:p></w:tc>`
  const body = para('Dear {{customer}}, {{item_count}} items') +
    table(row('SKU', 'Product', 'Amount'), `<w:tr><w:trPr><w:cantSplit/></w:trPr>${split}${cell('{{product}} x{{quantity}} @ {{unit_price}}')}${cell('{{amount}}')}</w:tr>`) +
    para('Total {{total}}')
  const out = bodyOf(fillDocx(template(body), globals, quoteOptions))
  const copy = ({ sku, product, quantity, unit_price, amount }) => {
    const esc = s => s.replace('&', '&amp;')
    return `<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:p><w:r><w:t>${sku}</w:t></w:r><w:r><w:t></w:t></w:r></w:p></w:tc>` +
      cell(`${esc(product)} x${quantity} @ ${unit_price}`) + cell(amount) + '</w:tr>'
  }
  const expected = para('Dear Lan, 3 items') + table(row('SKU', 'Product', 'Amount'), ...lines.map(copy)) + para('Total 7,000')
  assert.equal(out, `<w:document xmlns:w="${ns}"><w:body>${expected}</w:body></w:document>`)
})

test('an item row may sit in a footer; customer and total in the body', () => {
  const footer = `<w:ftr xmlns:w="${ns}">${table(row('{{sku}}', '{{amount}}'))}</w:ftr>`
  const docx = fillDocx(template(para('{{customer}} {{total}}'), { 'word/footer1.xml': footer }), globals, quoteOptions)
  assert.equal(bodyOf(docx, 'word/footer1.xml'), `<w:ftr xmlns:w="${ns}">${table(...lines.map(l => row(l.sku, l.amount)))}</w:ftr>`)
})

test('an item placeholder outside a table row is refused with a pointer to one table row', () => {
  for (const body of [para('{{sku}}') + para('{{customer}} {{total}}'), para('{{customer}} {{total}} {{amount}}') + table(row('{{sku}}'))]) {
    assert.throws(() => fillDocx(template(body), globals, quoteOptions), /\{\{(sku|amount)\}\}.*not in a table row.*one table row/s)
  }
  const header = `<w:hdr xmlns:w="${ns}">${para('{{product}}')}</w:hdr>`
  assert.throws(() => fillDocx(template(para('{{customer}} {{total}}') + table(row('{{sku}}')), { 'word/header1.xml': header }), globals, quoteOptions), /\{\{product\}\} in a header is not in a table row/)
})

test('more than one item row is refused', () => {
  const two = para('{{customer}} {{total}}') + table(row('{{sku}}'), row('{{product}}'))
  assert.throws(() => fillDocx(template(two), globals, quoteOptions), /one table row with row fields/)
  const other = `<w:ftr xmlns:w="${ns}">${table(row('{{amount}}'))}</w:ftr>`
  assert.throws(() => fillDocx(template(para('{{customer}} {{total}}') + table(row('{{sku}}')), { 'word/footer1.xml': other }), globals, quoteOptions), /one table row with row fields/)
  // A table whose other rows have no item placeholder is fine.
  assert.doesNotThrow(() => fillDocx(template(para('{{customer}} {{total}}') + table(row('{{sku}}'), row('Note'))), globals, quoteOptions))
})

test('customer and total are required outside the item row; a global field inside the row gets its one value', () => {
  assert.throws(() => fillDocx(template(para('{{total}}') + table(row('{{sku}} {{customer}}'))), globals, quoteOptions), /\{\{customer\}\}/)
  assert.throws(() => fillDocx(template(para('{{customer}}') + table(row('{{sku}} {{total}}'))), globals, quoteOptions), /\{\{total\}\}/)
  const out = bodyOf(fillDocx(template(para('{{customer}} {{total}}') + table(row('{{sku}} {{customer}}'))), globals, quoteOptions))
  assert.equal(out.match(/A-1 Lan/) && out.match(/B-2 Lan/) && out.match(/C-3 Lan/)?.length, 1)
  // item_count is optional.
  assert.doesNotThrow(() => fillDocx(template(para('{{customer}} {{total}}') + table(row('{{sku}}'))), globals, quoteOptions))
})

test('only the innermost row that holds item placeholders is repeated', () => {
  const nested = `<w:tr><w:tc>${para('Outer')}${table(row('{{sku}}'))}</w:tc></w:tr>`
  const out = bodyOf(fillDocx(template(para('{{customer}} {{total}}') + table(nested)), globals, quoteOptions))
  assert.equal((out.match(/Outer/g) ?? []).length, 1)
  assert.equal((out.match(/<w:tr>/g) ?? []).length, 4)
})

test('item values are checked like other values; an unknown placeholder still stops the fill', () => {
  const doc = template(para('{{customer}} {{total}}') + table(row('{{sku}} {{product}}')))
  assert.throws(() => fillDocx(doc, globals, { ...quoteOptions, items: [lines[0], { ...lines[1], product: ' ' }] }), /product/)
  assert.throws(() => fillDocx(doc, globals, { ...quoteOptions, items: [{ ...lines[0], product: '{{x}}' }] }), /product/)
  assert.throws(() => fillDocx(doc, globals, { ...quoteOptions, items: [] }), /1 to 1,000/)
  assert.throws(() => fillDocx(template(para('{{customer}} {{total}} {{nope}}') + table(row('{{sku}}'))), globals, quoteOptions), /\{\{nope\}\}/)
  assert.throws(() => fillDocx(template(para('{{customer}} {{total}}') + table(row('{{sku}} {{nope}}'))), globals, quoteOptions), /\{\{nope\}\}/)
  const tracked = '<w:tr><w:tc><w:p><w:ins><w:r><w:t>{{sku}}</w:t></w:r></w:ins></w:p></w:tc></w:tr>'
  assert.throws(() => fillDocx(template(para('{{customer}} {{total}}') + table(tracked)), globals, quoteOptions), /tracked/)
})

test('without items, a row is filled once and nothing is repeated', () => {
  const out = bodyOf(fillDocx(template(table(row('{{sku}}', '{{amount}}'))), { sku: 'A', amount: '1' }))
  assert.equal(out, `<w:document xmlns:w="${ns}"><w:body>${table(row('A', '1'))}</w:body></w:document>`)
})

// Rows for any list: fill_docx passes them as `items`.
const invoiceRows = [
  { No: 1, Description: 'Lamp', Qty: 2, Amount: '2,000' },
  { No: 2, Description: 'Fan & Co', Qty: 1, Amount: '3,000' },
]
const invoiceBody = para('Invoice for {{customer}}') +
  table(row('No', 'Description', 'Qty', 'Amount'), row('{{No}}', '{{Description}}', '{{Qty}}', '{{Amount}}')) +
  para('Total {{total}}')
const invoiceFields = { customer: 'Lan', total: '5,000' }
const invoiceHeader = row('No', 'Description', 'Qty', 'Amount')

test('an invoice: the row with the row names is repeated per object, and the totals outside are filled once', () => {
  const out = bodyOf(fillDocx(template(invoiceBody), invoiceFields, { items: invoiceRows }))
  const expected = para('Invoice for Lan') + table(invoiceHeader, row('1', 'Lamp', '2', '2,000'), row('2', 'Fan &amp; Co', '1', '3,000')) + para('Total 5,000')
  assert.equal(out, `<w:document xmlns:w="${ns}"><w:body>${expected}</w:body></w:document>`)
})

test('an attendee list of 1,000 rows keeps the order', () => {
  const people = Array.from({ length: 1000 }, (_, i) => ({ name: `Guest ${i + 1}` }))
  const out = bodyText(fillDocx(template(table(row('Name'), row('{{name}}'))), {}, { items: people }))
  assert.equal(out, 'Name' + people.map(p => p.name).join(''))
  assert.throws(() => fillDocx(template(table(row('{{name}}'))), {}, { items: [...people, { name: 'More' }] }), /1,000/)
  assert.throws(() => fillDocx(template(table(row('{{name}}'))), {}, { items: [] }), /1 to 1,000/)
})

test('a row mixes row names with a field, which gets its one value in every copy', () => {
  const body = table(row('{{event}}: {{name}}', '{{seat}}'))
  const out = bodyText(fillDocx(template(body), { event: 'Gala' }, { items: [{ name: 'An', seat: 4 }, { name: 'Bình', seat: 5 }] }))
  assert.equal(out, 'Gala: An4Gala: Bình5')
})

test('Vietnamese row names and values', () => {
  const items = [{ 'Tên hàng': 'Đèn bàn', 'Số lượng': 3 }, { 'Tên hàng': 'Quạt', 'Số lượng': 10 }]
  const body = table(row('Tên hàng', 'Số lượng'), row('{{Tên hàng}}', '{{Số lượng}}'))
  assert.equal(bodyText(fillDocx(template(body), {}, { items })), 'Tên hàngSố lượngĐèn bàn3Quạt10')
  // A name stored with combined accents in the template is the same name.
  assert.equal(bodyText(fillDocx(template(table(row('{{Tên hàng}}'.normalize('NFD')))), {}, { items: [{ 'Tên hàng': 'Đèn' }] })), 'Đèn')
})

test('a placeholder split across runs inside the repeated row is filled in every copy', () => {
  const split = '<w:tr><w:tc><w:p><w:r><w:t>{{Descr</w:t></w:r><w:r><w:t>iption}} ({{Q</w:t></w:r><w:r><w:t>ty}})</w:t></w:r></w:p></w:tc></w:tr>'
  const out = bodyText(fillDocx(template(table(split)), {}, { items: invoiceRows.map(({ Description, Qty }) => ({ Description, Qty })) }))
  assert.equal(out, 'Lamp (2)Fan &amp; Co (1)')
})

test('numbers are accepted as values and written as String(number)', () => {
  assert.equal(bodyText(fillDocx(template(para('{{a}} {{b}}')), { a: 12.5, b: 0 })), '12.5 0')
  assert.equal(bodyText(fillDocx(template(table(row('{{n}}'))), {}, { items: [{ n: 7 }, { n: -1.25 }] })), '7-1.25')
  assert.throws(() => fillDocx(template(para('{{a}}')), { a: Infinity }), /must be text or a number/)
  assert.throws(() => fillDocx(template(para('{{a}}')), { a: true }), /must be text or a number/)
  assert.throws(() => fillDocx(template(table(row('{{a}}'))), {}, { items: [{ a: null }] }), /must be text or a number/)
})

test('rows whose names differ are refused, naming the first row that differs', () => {
  const doc = template(invoiceBody)
  const refuse = (items, pattern) => assert.throws(() => fillDocx(doc, invoiceFields, { items }), pattern)
  refuse([invoiceRows[0], invoiceRows[1], { No: 3, Description: 'x', Qty: 1 }], /^Error: Row 3 has different names from row 1\./)
  refuse([invoiceRows[0], { ...invoiceRows[1], Extra: 'y' }], /^Error: Row 2 has different names from row 1\./)
  refuse([{}], /Row 1 has no names/)
  refuse([invoiceRows[0], 'Lamp'], /Row 2 must be an object/)
  refuse('Lamp', /list of objects/)
})

test('a name in both the fields and the rows is refused', () => {
  const doc = template(para('{{Description}}') + table(row('{{Description}}')))
  assert.throws(() => fillDocx(doc, { Description: 'x' }, { items: [{ Description: 'y' }] }), /^Error: "Description" is in both fields and rows\. Give it in one of them\./)
})

test('a row name with no placeholder in the template is refused like an unused field', () => {
  const doc = template(table(row('{{No}}', '{{Description}}')))
  assert.throws(() => fillDocx(doc, {}, { items: [{ No: 1, Description: 'a', Qty: 2, Note: 'b' }] }),
    /^Error: These row names have no placeholder in the template: Qty, Note\. Add the placeholder or remove the name\./)
  // Names that sit in no table row are refused as well.
  assert.throws(() => fillDocx(template(para('{{Qty}}')), {}, { items: [{ Qty: 1 }] }), /not in a table row/)
  // Quotation lets an item name go unused; so does any caller that names the required fields.
  assert.doesNotThrow(() => fillDocx(template(para('{{customer}} {{total}}') + table(row('{{sku}}'))), globals, quoteOptions))
})

test('two different table rows that hold row names are refused', () => {
  const doc = template(table(row('{{No}}'), row('{{Description}}')))
  assert.throws(() => fillDocx(doc, {}, { items: invoiceRows }), /more than one table row with row fields/)
  const footer = `<w:ftr xmlns:w="${ns}">${table(row('{{Qty}}'))}</w:ftr>`
  assert.throws(() => fillDocx(template(table(row('{{No}}')), { 'word/footer1.xml': footer }), {}, { items: invoiceRows }), /more than one table row with row fields/)
  // One table row may hold all the names, in several cells.
  assert.doesNotThrow(() => fillDocx(template(table(row('{{No}}', '{{Description}}', '{{Qty}}', '{{Amount}}'))), {}, { items: invoiceRows }))
})

test('docxFields lists the names of each table row that holds placeholders as row_fields', () => {
  const body = para('{{customer}}') + table(row('No', 'Description'), row('{{No}}', '{{Description}} {{customer}}'), row('{{No}}', 'x')) +
    table(row('Total', '{{total}}')) + para('{{note}}')
  const footer = `<w:ftr xmlns:w="${ns}">${table(row('{{page}}', '{{city}}'))}</w:ftr>`
  assert.deepEqual(listed(body, { 'word/footer1.xml': footer }), {
    fields: ['customer', 'No', 'Description', 'total', 'note', 'page', 'city'],
    row_fields: [['No', 'Description', 'customer'], ['No'], ['total'], ['page', 'city']],
  })
  // A row that holds quotation's item names is also item_fields, and its names are not in fields.
  assert.deepEqual(listed(table(row('{{sku}} {{name}}'))), { fields: [], item_fields: ['sku', 'name'], row_fields: [['sku', 'name']] })
  // Only the innermost row of a nested table holds the placeholder.
  assert.deepEqual(listed(`<w:tr><w:tc>${para('{{outer}}')}${table(row('{{inner}}'))}</w:tc></w:tr>`).row_fields, [['outer'], ['inner']])
})

test('a name that is in a row with a placeholder split across runs is listed once', () => {
  const split = '<w:tr><w:tc><w:p><w:r><w:t>{{Descr</w:t></w:r><w:r><w:t>iption}} {{Description}}</w:t></w:r></w:p></w:tc></w:tr>'
  assert.deepEqual(listed(table(split)).row_fields, [['Description']])
})

test('a line break in a value becomes a Word line break inside the same run', () => {
  const fill = (body, fields) => bodyOf(fillDocx(template(body), fields))
  const wrap = inner => `<w:document xmlns:w="${ns}"><w:body>${inner}</w:body></w:document>`
  assert.equal(fill('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Hi {{x}}!</w:t></w:r></w:p>', { x: 'a\nb' }),
    wrap('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Hi a</w:t><w:br/><w:t xml:space="preserve">b!</w:t></w:r></w:p>'))
  // Empty lines, spaces at the edges of a line, and markup characters.
  assert.equal(fill(para('{{x}}'), { x: 'a \n\n b&<c>' }),
    wrap('<w:p><w:r><w:t xml:space="preserve">a </w:t><w:br/><w:t xml:space="preserve"></w:t><w:br/><w:t xml:space="preserve"> b&amp;&lt;c&gt;</w:t></w:r></w:p>'))
  // A placeholder split across runs puts the whole value, breaks included, in its first run.
  assert.equal(fill('<w:p><w:r><w:t>{{s</w:t></w:r><w:r><w:t>ku}}</w:t></w:r></w:p>', { sku: 'x\ny' }),
    wrap('<w:p><w:r><w:t>x</w:t><w:br/><w:t xml:space="preserve">y</w:t></w:r><w:r><w:t></w:t></w:r></w:p>'))
  // Table cells and repeated item rows take them too.
  assert.match(fill(table(row('{{x}}')), { x: 'a\nb' }), /<w:t>a<\/w:t><w:br\/><w:t xml:space="preserve">b<\/w:t>/)
  const items = [{ product: 'Lamp\nBamboo' }, { product: 'Fan' }]
  const out = bodyOf(fillDocx(template(para('{{customer}}') + table(row('{{product}}'))), { customer: 'Lan' }, { items }))
  assert.match(out, /Lamp<\/w:t><w:br\/><w:t xml:space="preserve">Bamboo<\/w:t>.*<w:t>Fan<\/w:t>/s)
})

test('other control characters and a value that is only a line break are still refused', () => {
  for (const x of ['a\tb', 'a\rb', 'a\r\nb', 'a\u0007b', 'a\u0000b', 'a\u007fb']) {
    assert.throws(() => fillDocx(template(para('{{x}}')), { x }), /"x" has a control character/, JSON.stringify(x))
  }
  assert.throws(() => fillDocx(template(para('{{x}}')), { x: '\n' }), /empty/)
})

const itemNames = ['sku', 'product', 'quantity', 'unit_price', 'amount']
const listed = (body, extra) => docxFields(template(body, extra), itemNames)

test('docxFields lists each placeholder once, in order: body, then headers and footers', () => {
  const footer = `<w:ftr xmlns:w="${ns}">${para('{{page_note}} {{contact_name}}')}</w:ftr>`
  const header = `<w:hdr xmlns:w="${ns}">${para('{{company}}')}</w:hdr>`
  const body = para('Dear {{contact_name}}') + '<w:p><w:r><w:t>{{ad</w:t></w:r><w:r><w:t>dress}} {{contact_name}}</w:t></w:r></w:p>' + table(row('{{city}}'))
  assert.deepEqual(listed(body, { 'word/footer1.xml': footer, 'word/header1.xml': header }),
    { fields: ['contact_name', 'address', 'city', 'page_note', 'company'], row_fields: [['city']] })
  assert.deepEqual(listed(para('No fields')), { fields: [] })
})

test('docxFields separates the fields of the item row, and leaves item_fields out without one', () => {
  const body = para('{{customer}}') + table(row('SKU', 'Amount'), row('{{sku}} {{customer}}', '{{amount}} {{product}}')) + para('Total {{total}} {{item_count}}')
  assert.deepEqual(listed(body), { fields: ['customer', 'total', 'item_count'], item_fields: ['sku', 'customer', 'amount', 'product'], row_fields: [['sku', 'customer', 'amount', 'product']] })
  // Item names outside a table row are ordinary fields here, so a plain fill_docx template can still be read.
  assert.deepEqual(listed(para('{{sku}} {{amount}}')), { fields: ['sku', 'amount'] })
  assert.deepEqual(listed(table(row('{{name}}'))), { fields: ['name'], row_fields: [['name']] })
})

test('docxFields refuses the templates fillDocx cannot fill', () => {
  const bad = [
    [para('{{ok}} {{bad'), /incomplete/],
    [`<w:p><w:ins><w:r><w:t>{{a}}</w:t></w:r></w:ins></w:p>`, /tracked/],
    [para('{{a}}') + '<w:altChunk/>', /altChunk/],
    ['<w:p><w:r><w:t>{{sk</w:t><w:tab/><w:t>u}}</w:t></w:r></w:p>', /tab or line break/],
    [para('{{a}}'), /protected/, { 'word/settings.xml': `<w:settings xmlns:w="${ns}"><w:documentProtection/></w:settings>` }],
    [para('{{a}}'), /signed/, { '_xmlsignatures/sig1.xml': '<Signature/>' }],
    [para('{{a}}'), /footnotes\.xml/, { 'word/footnotes.xml': `<w:footnotes xmlns:w="${ns}"><w:footnote>${para('{{b}}')}</w:footnote></w:footnotes>` }],
    [para('{{a}}'), /docProps\/core\.xml/, { 'docProps/core.xml': '<x>{{a}}</x>' }],
  ]
  for (const [body, pattern, extra] of bad) assert.throws(() => listed(body, extra), pattern, String(pattern))
  assert.throws(() => docxFields(encode('Not a Word file'), itemNames), /ZIP|Office|DOCX/i)
})

test('docxText gives one line per paragraph, with line breaks, tabs and a placeholder split across runs', () => {
  const body = `<w:p>${text('Dear {{cust')}${text('omer')}${text('}},')}</w:p>` +
    `<w:p>${text('first')}<w:r><w:br/><w:t>second</w:t></w:r><w:r><w:tab/><w:t>tabbed</w:t></w:r></w:p>` +
    '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bold &amp; plain</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>' +
    '<w:p><w:del><w:r><w:delText>removed</w:delText></w:r></w:del><w:ins><w:r><w:t>added</w:t></w:r></w:ins></w:p>'
  assert.deepEqual(docxText(template(body)), {
    parts: [{
      part: 'body',
      text: 'Dear {{customer}},\nfirst\nsecond\ttabbed\nBold & plain\nadded',
      changes: [{ kind: 'deleted', text: 'removed', paragraph: 'added' }, { kind: 'inserted', text: 'added', paragraph: 'added' }],
    }]
  })
})

test('docxText writes each table row as one line with cells joined by " | "', () => {
  const cell = s => `<w:tc>${s}</w:tc>`
  const body = para('Before') +
    `<w:tbl><w:tr>${cell(para('SKU'))}${cell(para('Qty'))}</w:tr>` +
    `<w:tr>${cell(para('{{sku}}'))}${cell(para('a') + para('b'))}${cell(`<w:tbl><w:tr>${cell(para('x'))}${cell(para('y'))}</w:tr></w:tbl>${para('')}`)}</w:tr></w:tbl>` + para('After')
  assert.equal(docxText(template(body)).parts[0].text, 'Before\nSKU | Qty\n{{sku}} | a\nb | x | y\n\nAfter')
})

test('docxText lists headers and footers in order, skips empty ones and text in a fallback copy', () => {
  const part = (tag, ...paragraphs) => `<w:${tag} xmlns:w="${ns}">${paragraphs.join('')}</w:${tag}>`
  const box = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><mc:Choice Requires="wps"><w:p>' + text('in box') + '</w:p></mc:Choice><mc:Fallback><w:p>' + text('in box') + '</w:p></mc:Fallback></mc:AlternateContent>'
  const result = docxText(template(para('Body') + box, {
    'word/footer1.xml': part('ftr', para('Page footer')),
    'word/header2.xml': part('hdr', para('Second header')),
    'word/header1.xml': part('hdr', para('First header')),
    'word/header3.xml': part('hdr', '<w:p/>'),
    'word/footnotes.xml': part('footnotes', para('Not listed')),
  }))
  assert.deepEqual(result.parts, [
    { part: 'body', text: 'Body\nin box' },
    { part: 'header', text: 'First header' },
    { part: 'header', text: 'Second header' },
    { part: 'footer', text: 'Page footer' },
  ])
})

test('docxText cuts the text at 200,000 characters and says so', () => {
  const long = 'é'.repeat(150000)
  const result = docxText(template(para(long) + para(long)))
  assert.equal(result.truncated, true)
  assert.equal(result.parts.map(p => p.text.length).reduce((a, b) => a + b, 0), 200000)
  assert.equal(docxText(template(para('short'))).truncated, undefined)
})

test('docxText refuses a file that is not a Word document', () => {
  assert.throws(() => docxText(encode('Not a Word file')), /ZIP|Office|DOCX/i)
  const other = pack(new Map([['[Content_Types].xml', encode(types)], ['xl/workbook.xml', encode('<workbook/>')]]))
  assert.throws(() => docxText(other), /Word \(\.docx\)/)
})

// Review data: tracked changes and comments.
const tracked = (tag, attrs, inner) => `<w:${tag} w:id="1"${attrs ? ' ' + attrs : ''}>${inner}</w:${tag}>`
const gone = s => `<w:r><w:delText>${s}</w:delText></w:r>`
const who = 'w:author="Mekong Legal" w:date="2026-12-01T09:00:00Z"'
const comments = (...items) => `<w:comments xmlns:w="${ns}">${items.map(([id, author, ...ps]) =>
  `<w:comment w:id="${id}"${author ? ` w:author="${author}" w:date="2026-12-02T10:00:00Z"` : ''}>${ps.map(para).join('')}</w:comment>`).join('')}</w:comments>`
const mark = (id, inner) => `<w:commentRangeStart w:id="${id}"/>${inner}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`

test('docxText reports a deleted and an inserted text as changes, and the text stays the accepted view', () => {
  const body = para('Intro') +
    `<w:p>${text('Buyer pays within ')}${tracked('del', who, gone('30'))}${tracked('ins', who, text('60'))}${text(' days.')}</w:p>`
  assert.deepEqual(docxText(template(body)), {
    parts: [{
      part: 'body',
      text: 'Intro\nBuyer pays within 60 days.',
      changes: [
        { kind: 'deleted', text: '30', author: 'Mekong Legal', date: '2026-12-01T09:00:00Z', paragraph: 'Buyer pays within 60 days.' },
        { kind: 'inserted', text: '60', author: 'Mekong Legal', date: '2026-12-01T09:00:00Z', paragraph: 'Buyer pays within 60 days.' },
      ],
    }],
  })
})

test('the runs of one w:ins or w:del are one change; author and date are left out when absent; no changes means no key', () => {
  const body = `<w:p>${tracked('ins', '', text('a') + text('b') + '<w:r><w:tab/><w:t>c</w:t></w:r>')}${tracked('del', 'w:author="Lan"', gone('x') + gone('y'))}</w:p>`
  assert.deepEqual(docxText(template(body)).parts[0].changes, [
    { kind: 'inserted', text: 'ab\tc', paragraph: 'ab\tc' },
    { kind: 'deleted', text: 'xy', author: 'Lan', paragraph: 'ab\tc' },
  ])
  assert.equal('changes' in docxText(template(para('plain'))).parts[0], false)
})

test('moves count as a deletion and an insertion; formatting changes and paragraph-mark revisions are not changes', () => {
  const body = `<w:p>${tracked('moveFrom', who, gone('old place'))}${tracked('moveTo', who, text('new place'))}` +
    `<w:r><w:rPr><w:b/><w:rPrChange w:id="2" w:author="X"><w:rPr/></w:rPrChange></w:rPr><w:t> bold</w:t></w:r></w:p>` +
    `<w:p><w:pPr><w:rPr><w:ins w:id="3" w:author="X"/></w:rPr><w:pPrChange w:id="4" w:author="X"><w:pPr/></w:pPrChange></w:pPr>${text('plain')}</w:p>`
  const { parts } = docxText(template(body))
  assert.equal(parts[0].text, 'new place bold\nplain')
  assert.deepEqual(parts[0].changes.map(c => [c.kind, c.text, c.paragraph]), [
    ['deleted', 'old place', 'new place bold'],
    ['inserted', 'new place', 'new place bold'],
  ])
})

test('moved-away text written with w:t is left out of the text and reported as deleted', () => {
  const body = `<w:p>${text('Keep ')}${tracked('moveFrom', who, text('Clause 4. '))}${text('end')}</w:p>` +
    `<w:p>${tracked('moveTo', who, text('Clause 4. '))}${text('next')}</w:p>`
  const { parts } = docxText(template(body))
  assert.equal(parts[0].text, 'Keep end\nClause 4. next')
  assert.deepEqual(parts[0].changes.map(c => [c.kind, c.text, c.paragraph]), [
    ['deleted', 'Clause 4. ', 'Keep end'],
    ['inserted', 'Clause 4. ', 'Clause 4. next'],
  ])
})

test('a tab or line break inside deleted text adds nothing to the text and belongs to the change', () => {
  const run = '<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r>'
  const body = `<w:p>${text('x')}${tracked('del', who, '<w:r><w:delText>a</w:delText><w:tab/><w:delText>b</w:delText><w:br/></w:r>')}${tracked('moveFrom', who, run)}${text('y')}</w:p>`
  const { parts } = docxText(template(body))
  assert.equal(parts[0].text, 'xy')
  assert.deepEqual(parts[0].changes.map(c => c.text), ['a\tb\n', 'a\tb\nc'])
})

test('a deletion inside an insertion belongs to the deletion; a deleted whole paragraph is a change with an empty line', () => {
  const body = `<w:p>${text('A ')}${tracked('ins', 'w:author="Lan"', text('kept ') + tracked('del', 'w:author="Minh"', gone('dropped')))}</w:p>` +
    `<w:p><w:pPr><w:rPr><w:del w:id="9" w:author="Minh"/></w:rPr></w:pPr>${tracked('del', 'w:author="Minh"', gone('whole paragraph'))}</w:p>` + para('End')
  const { parts } = docxText(template(body))
  assert.equal(parts[0].text, 'A kept \n\nEnd')
  assert.deepEqual(parts[0].changes, [
    { kind: 'inserted', text: 'kept ', author: 'Lan', paragraph: 'A kept ' },
    { kind: 'deleted', text: 'dropped', author: 'Minh', paragraph: 'A kept ' },
    { kind: 'deleted', text: 'whole paragraph', author: 'Minh', paragraph: '' },
  ])
})

test('a change in a table cell gives its row line as the paragraph', () => {
  const cellOf = inner => `<w:tc><w:p>${inner}</w:p></w:tc>`
  const body = `<w:tbl><w:tr>${cellOf(text('Fee'))}${cellOf(tracked('del', 'w:author="L"', gone('5%')) + tracked('ins', 'w:author="L"', text('8%')))}</w:tr></w:tbl>`
  const { parts } = docxText(template(body))
  assert.equal(parts[0].text, 'Fee | 8%')
  assert.deepEqual(parts[0].changes.map(c => [c.kind, c.text, c.paragraph]), [['deleted', '5%', 'Fee | 8%'], ['inserted', '8%', 'Fee | 8%']])
})

test('headers and footers report their own changes; a part whose text is all deleted is kept', () => {
  const part = (tag, inner) => `<w:${tag} xmlns:w="${ns}"><w:p>${inner}</w:p></w:${tag}>`
  const result = docxText(template(para('Body'), {
    'word/header1.xml': part('hdr', tracked('del', 'w:author="L"', gone('Draft'))),
    'word/footer1.xml': part('ftr', text('Page') + tracked('ins', 'w:author="L"', text(' 1'))),
  }))
  assert.deepEqual(result.parts, [
    { part: 'body', text: 'Body' },
    { part: 'header', text: '', changes: [{ kind: 'deleted', text: 'Draft', author: 'L', paragraph: '' }] },
    { part: 'footer', text: 'Page 1', changes: [{ kind: 'inserted', text: ' 1', author: 'L', paragraph: 'Page 1' }] },
  ])
})

test('changes text is in composed form (NFC) and counts toward the 200,000 character limit', () => {
  const nfd = 'Việt'.normalize('NFD')
  const r = docxText(template(`<w:p>${tracked('ins', 'w:author="Lan"', text(nfd))}</w:p>`))
  assert.equal(r.parts[0].changes[0].text, 'Việt'.normalize('NFC'))
  const long = 'x'.repeat(60000)
  const body = para(long) + `<w:p>${tracked('ins', '', text('a'.repeat(50000)))}</w:p>` + `<w:p>${tracked('ins', '', text('b'.repeat(50000)))}</w:p>`
  const cut = docxText(template(body))
  assert.equal(cut.truncated, true)
  const kept = cut.parts[0].changes ?? []
  assert.ok(kept.length < 2)
  let total = cut.parts.reduce((n, p) => n + p.text.length + (p.changes ?? []).reduce((m, c) => m + c.text.length + c.paragraph.length, 0), 0)
  assert.ok(total <= 200000)
})

test('docxText returns comments with the text they are anchored on, in document order, replies included', () => {
  const body = `<w:p>${text('Pays within ')}${mark(2, text('30 days'))}${text(' of invoice. ')}</w:p>` +
    `<w:p>${mark(1, text('Governing law')) }</w:p>`
  const result = docxText(template(body, {
    'word/comments.xml': comments([1, 'Lan', 'Which law?', 'Please check.'], [2, 'Mekong Legal', 'Too long.'], [3, '', 'Orphan']),
  }))
  assert.deepEqual(result.comments, [
    { author: 'Mekong Legal', date: '2026-12-02T10:00:00Z', text: 'Too long.', on: '30 days' },
    { author: 'Lan', date: '2026-12-02T10:00:00Z', text: 'Which law?\nPlease check.', on: 'Governing law' },
    { text: 'Orphan' },
  ])
  assert.equal(result.parts[0].text, 'Pays within 30 days of invoice. \nGoverning law')
})

test('a comment range over several paragraphs and a table, over deleted text, and a long range', () => {
  const body = `<w:p><w:commentRangeStart w:id="1"/>${text('one')}</w:p><w:p>${text('two')}${tracked('del', '', gone('gone'))}<w:commentRangeEnd w:id="1"/></w:p>` +
    `<w:p>${mark(2, text('é'.repeat(900)))}</w:p>`
  const { comments: list } = docxText(template(body, { 'word/comments.xml': comments([1, 'A', 'x'], [2, 'B', 'y']) }))
  assert.equal(list[0].on, 'one\ntwo')
  assert.ok(list[1].on.length <= 501 && list[1].on.endsWith('…'))
})

test('no comments key without comments; empty comments are left out; comments count toward the limit', () => {
  assert.equal('comments' in docxText(template(para('a'), { 'word/comments.xml': comments() })), false)
  assert.equal('comments' in docxText(template(para('a'))), false)
  const body = para('x'.repeat(199990)) 
  const r = docxText(template(body, { 'word/comments.xml': comments([1, 'A', 'c'.repeat(100)]) }))
  assert.equal(r.truncated, true)
  assert.equal(r.comments, undefined)
})

test('a comment with the text NFC-normalised and the author kept', () => {
  const { comments: list } = docxText(template(para('a'), { 'word/comments.xml': comments([1, 'Lan', 'Việt'.normalize('NFD')]) }))
  assert.equal(list[0].text, 'Việt'.normalize('NFC'))
})

// Placeholders as people type them: spaces inside the braces, capitals, spaces and hyphens in names.
const bodyText = docx => bodyOf(docx).replace(/<[^>]+>/g, '')

test('fills placeholders as people type them: padded, capitalised, with spaces or underscores', () => {
  const body = para('{{ Date }} | {{contact name}} | {{Order_ID}} | {{ship_date}} | {{ part-no }}')
  const fields = { Date: '2026-12-14', 'contact name': 'Lan', Order_ID: 'A-7', ship_date: 'Monday', 'part-no': 'X1' }
  assert.equal(bodyText(fillDocx(template(body), fields)), '2026-12-14 | Lan | A-7 | Monday | X1')
  assert.deepEqual(listed(body), { fields: ['Date', 'contact name', 'Order_ID', 'ship_date', 'part-no'] })
})

test('a name keeps its case: Date and date are different fields', () => {
  assert.equal(bodyText(fillDocx(template(para('{{Date}} {{date}} {{ date }}')), { Date: 'A', date: 'B' })), 'A B B')
  assert.deepEqual(listed(para('{{Date}} {{date}}')), { fields: ['Date', 'date'] })
  assert.throws(() => fillDocx(template(para('{{Date}}')), { date: 'B' }), /\{\{Date\}\}/)
  assert.throws(() => fillDocx(template(para('{{date}}')), { Date: 'B' }), /\{\{date\}\}/)
})

test('a padded placeholder split across runs is still filled, spaces included', () => {
  const body = `<w:p>${text('Hi {{ con')}${text('tact na')}${text('me }}!')}</w:p>`
  assert.equal(bodyText(fillDocx(template(body), { 'contact name': 'Lan' })), 'Hi Lan!')
  const edge = `<w:p>${text('{{ ')}${text('Date')}${text(' }}')}</w:p>`
  assert.equal(bodyText(fillDocx(template(edge), { Date: 'Mon' })), 'Mon')
  assert.deepEqual(listed(body), { fields: ['contact name'] })
})

test('Vietnamese placeholder names work (checks that Vietnamese text survives)', () => {
  const body = para('{{tên khách hàng}}: {{ Số điện thoại }}')
  assert.equal(bodyText(fillDocx(template(body), { 'tên khách hàng': 'Nguyễn Văn Lâm', 'Số điện thoại': '0901 234 567' })), 'Nguyễn Văn Lâm: 0901 234 567')
  assert.deepEqual(listed(body), { fields: ['tên khách hàng', 'Số điện thoại'] })
  // The same name with the accents as separate combining marks.
  const split = 'tên'.normalize('NFD')
  assert.equal(bodyText(fillDocx(template(para(`{{${split}}}`)), { [split]: 'Lâm' })), 'Lâm')
})

test('item and reserved names work padded; a capitalised reserved name is not the reserved name', () => {
  const body = para('{{ customer }}: {{ total }} ({{ item_count }})') + table(row('{{ sku }}', '{{ amount }}'))
  const out = bodyOf(fillDocx(template(body), globals, quoteOptions))
  assert.match(out, /Lan: 7,000 \(3\)/)
  assert.match(out, /A-1.*2,000.*B-2.*3,000.*C-3.*2,000/s)
  assert.deepEqual(listed(body), { fields: ['customer', 'total', 'item_count'], item_fields: ['sku', 'amount'], row_fields: [['sku', 'amount']] })
  assert.throws(() => fillDocx(template(para('{{customer}} {{Total}}')), globals, quoteOptions), /\{\{Total\}\}/)
  assert.throws(() => fillDocx(template(para('{{customer}} {{ Total }}')), { customer: 'Lan', total: '1' }, { required: ['customer', 'total'] }), /\{\{Total\}\}/)
})

test('a bad name is refused with the text quoted and the part named', () => {
  const refused = (body, pattern, extra) => assert.throws(() => listed(body, extra), pattern, String(pattern))
  refused(para('Dear {{contact.name}}'), /^Error: The placeholder "\{\{contact\.name\}\}" in the body is not a valid name\. Use letters, digits, spaces, _ or -, such as \{\{contact_name\}\}\.$/)
  refused(para('{{a}}'), /"\{\{a\/b\}\}" in a header is not a valid name/, { 'word/header1.xml': `<w:hdr xmlns:w="${ns}">${para('{{a/b}}')}</w:hdr>` })
  refused(para('{{a}}'), /"\{\{ a  b \}\}" in a footer is not a valid name/, { 'word/footer2.xml': `<w:ftr xmlns:w="${ns}">${para('{{ a  b }}')}</w:ftr>` })
  for (const bad of ['{{}}', '{{ }}', '{{a  b}}', '{{a__}}', '{{_a}}', '{{a:b}}', '{{a\u00a0b}}', '{{a{{b}}']) {
    refused(para('x ' + bad), /in the body is not a valid name|is incomplete/, undefined)
  }
  // A long bad name is quoted up to about 40 characters.
  const long = '{{' + 'a.'.repeat(60) + '}}'
  assert.throws(() => listed(para(long)), error => error.message.includes(`"${long.slice(0, 40)}…"`) && !error.message.includes(long.slice(0, 41)))
  // Split across runs, the text is joined first.
  assert.throws(() => listed(`<w:p>${text('{{contact')}${text('.name}}')}</w:p>`), /"\{\{contact\.name\}\}" in the body/)
})

test('an unclosed {{ or a stray }} is refused with the text quoted', () => {
  assert.throws(() => listed(para('{{ok}} and {{bad')), /The placeholder "\{\{bad" in the body is incomplete\. End it with \}\}/)
  assert.throws(() => listed(para('{{sku}')), /"\{\{sku\}" in the body is incomplete/)
  assert.throws(() => listed(para('Total }} due')), /"Total \}\}" in the body has no \{\{ before it/)
  assert.throws(() => listed(para('{sku}}')), /"\{sku\}\}" in the body has no \{\{ before it/)
  assert.throws(() => fillDocx(template(para('{{sku}} {{bad')), { sku: 'A' }), /"\{\{bad" in the body is incomplete/)
})

test('a field name that could not be a placeholder is refused before filling', () => {
  for (const name of ['contact.name', ' Date', 'Date ', '', 'a  b', 'a}}']) {
    assert.throws(() => fillDocx(template(para('{{sku}}')), { sku: 'A', [name]: 'x' }), /The field name ".*" is not valid\. Use letters, digits, spaces, _ or -/, JSON.stringify(name))
  }
  assert.throws(() => fillDocx(template(para('{{customer}}') + table(row('{{sku}}'))), { customer: 'Lan' }, { items: [{ 'a.b': 'x' }] }), /The field name "a\.b" is not valid/)
})

test('accents stored as composed or combined characters are the same name (checks that Vietnamese text survives)', () => {
  const nfc = 'tên khách hàng', nfd = nfc.normalize('NFD')
  assert.notEqual(nfc, nfd)
  // NFD placeholder in the template, NFC key; and the other way round.
  assert.equal(bodyText(fillDocx(template(para(`{{${nfd}}}`)), { [nfc]: 'Lâm' })), 'Lâm')
  assert.equal(bodyText(fillDocx(template(para(`{{ ${nfc} }}`)), { [nfd]: 'Lâm' })), 'Lâm')
  assert.equal(bodyText(fillDocx(template(para(`{{${nfd}}} {{${nfc}}}`)), { [nfd]: 'Lâm' })), 'Lâm Lâm')
  // Listed names are composed, once each.
  assert.deepEqual(listed(para(`{{${nfd}}} {{${nfc}}}`)), { fields: [nfc] })
  assert.ok(listed(para(`{{${nfd}}}`)).fields[0] === nfc)
  // Item rows too.
  const items = [{ [nfd]: 'Đèn' }]
  assert.match(bodyText(fillDocx(template(para('{{customer}}') + table(row(`{{${nfc}}}`))), { customer: 'Lan' }, { items })), /Đèn/)
  // Case is still kept: a capital is another name.
  assert.throws(() => fillDocx(template(para('{{Tên}}')), { 'tên': 'x' }), /\{\{Tên\}\}/)
})

test('two field keys that are the same name once accents are combined are refused', () => {
  const nfc = 'tên', nfd = nfc.normalize('NFD')
  assert.throws(() => fillDocx(template(para(`{{${nfc}}}`)), { [nfc]: 'a', [nfd]: 'b' }), error => error.message.includes(`"${nfc}"`) && /same name/.test(error.message))
  assert.throws(() => fillDocx(template(para('{{customer}}') + table(row('{{tên}}'))), { customer: 'Lan' }, { items: [{ [nfc]: 'a', [nfd]: 'b' }] }), /same name/)
})

// Charts.
const months = ['Jan', 'Feb', 'Mar']
const bar = (title, name = 'Revenue', vals = [310, 295.5, 342]) => chart(title, ['c:barChart', ser(name, months, vals)])

test('docxText returns the cached series of a chart on the part that holds it, in the shape of read_pptx', () => {
  const file = docxCharts(para('Results') + wordChart(1) + para('After'), [bar('Sales', '2025'), bar('Other')],
    { header1: { body: para('Head') + wordChart(1), charts: [bar('Header chart')] } })
  assert.deepEqual(docxText(file), { parts: [
    { part: 'body', text: 'Results\n\nAfter', charts: [{ title: 'Sales', series: [{ name: '2025', categories: months, values: [310, 295.5, 342] }] }] },
    { part: 'header', text: 'Head\n', charts: [{ title: 'Header chart', series: [{ name: 'Revenue', categories: months, values: [310, 295.5, 342] }] }] },
  ] })
  // No `charts` on a part without any.
  assert.equal(docxText(docxCharts(para('Plain'))).parts[0].charts, undefined)
})

test('docxText lists charts in document order, not in relationship order, and keeps a part that has only a chart', () => {
  const c = ['A', 'B', 'C'].map(t => chart(t, ['c:pieChart', ser(t.toLowerCase(), ['x'], [1])]))
  const file = docxCharts(wordChart(3) + para('Mid') + `<w:tbl><w:tr><w:tc>${wordChart(1)}</w:tc><w:tc>${wordChart(2)}</w:tc></w:tr></w:tbl>`, c,
    { footer1: { body: wordChart(1), charts: [bar('Footer only')] } })
  const { parts } = docxText(file)
  assert.deepEqual(parts[0].charts.map(x => x.title), ['C', 'A', 'B'])
  assert.deepEqual(parts[1], { part: 'footer', text: '', charts: [{ title: 'Footer only', series: [{ name: 'Revenue', categories: months, values: [310, 295.5, 342] }] }] })
})

test('docxText reads a chart in the fallback-free copy only and not one in a deleted run', () => {
  const choice = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><mc:Choice Requires="wps">${wordChart(1)}</mc:Choice><mc:Fallback>${wordChart(2)}</mc:Fallback></mc:AlternateContent>`
  const removed = `<w:del w:id="1" w:author="L"><w:r><w:drawing><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdC3"/></w:drawing></w:r></w:del>`
  const file = docxCharts(choice + `<w:p>${removed}</w:p>`, [bar('Real'), bar('Copy'), bar('Deleted')])
  assert.deepEqual(docxText(file).parts.map(p => p.charts.map(x => x.title)), [['Real']])
})

test('docxText skips a damaged or missing chart part and a relationship of another type, and still reads the text', () => {
  const good = bar('Good')
  const file = docxCharts(para('T') + wordChart(1) + wordChart(2) + wordChart(3) + wordChart(4) + wordChart(5), [chart('Cut', ['c:barChart']).slice(0, 80), good, '<c:chartSpace>', good, bar('Image')])
  const parts = unpack(file)
  parts.delete('word/charts/chart4.xml')
  const rels = decode(parts.get('word/_rels/document.xml.rels')).replace('Id="rIdC5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"', 'Id="rIdC5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"')
  parts.set('word/_rels/document.xml.rels', encode(rels))
  const [body] = docxText(pack(parts)).parts
  assert.equal(body.text.trim(), 'T')
  assert.deepEqual(body.charts.map(x => x.title), ['Good'])
})

test('docxText counts charts toward the 200,000 character limit, after the text and before changes and comments', () => {
  const cats = Array.from({ length: 500 }, (_, i) => `category-${i}`)
  const big = chart('Big', ['c:barChart', ...Array.from({ length: 4 }, (_, i) => ser(`s${i}`, cats, cats.map((_, k) => k * 1000.25)))])
  const size = x => (x.title?.length ?? 0) + x.series.reduce((m, s) => m + (s.name?.length ?? 0) + s.categories.join('').length + s.values.join('').length, 0)
  const one = docxText(docxCharts(para('x') + wordChart(1), [big]))
  assert.equal(one.truncated, undefined)
  const n = size(one.parts[0].charts[0])
  // A chart that fits, then a change that does not: the chart is kept first.
  const room = 200000 - 3 - n // the text is 'x' and the empty lines of the chart's and the deletion's paragraphs
  const edit = `<w:p>${tracked('del', '', gone('c'.repeat(room + 1)))}</w:p>`
  const full = docxText(docxCharts(para('x') + wordChart(1) + edit, [big]))
  assert.equal(docxText(docxCharts(para('x') + wordChart(1) + edit.replace('c'.repeat(room + 1), 'c'.repeat(room)), [big])).parts[0].changes.length, 1)
  assert.equal(full.truncated, true)
  assert.equal(full.parts[0].charts.length, 1)
  assert.equal(full.parts[0].changes, undefined)
  // Many charts: the first that does not fit and the ones after it are dropped.
  const count = Math.ceil(200000 / n) + 2
  const many = docxText(docxCharts(Array.from({ length: count }, () => wordChart(1)).join(''), [big]))
  assert.equal(many.truncated, true)
  assert.equal(many.parts[0].charts.length, Math.floor((200000 - (count - 1)) / n)) // the text is count - 1 line breaks
  // Text cut short leaves no room for charts.
  const cut = docxText(docxCharts(para('é'.repeat(200001)) + wordChart(1), [big]))
  assert.equal(cut.truncated, true)
  assert.equal(cut.parts[0].charts, undefined)
})

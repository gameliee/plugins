import assert from 'node:assert/strict'
import { test } from 'node:test'
import { makeTools } from '../dev.openagentd/_tools.ts'
import { unpack } from '../dev.openagentd/_archive.ts'
import { decode, parse } from '../dev.openagentd/_xml.ts'

function workspace(initial = {}) {
  const data = new Map(Object.entries(initial))
  const files = {
    exists: path => data.has(path),
    read: path => Buffer.from(data.get(path)).toString('base64'),
    write: (path, value) => (data.set(path, value), { path, bytes: value.length }),
  }
  const tools = makeTools(s => new Uint8Array(Buffer.from(s, 'base64')))
  const call = async (name, args) => tools.find(tool => tool.name === name).run(args, { files })
  return { call, data }
}

// Writes the blocks, reads the file back with read_docx and returns its body text and the parts.
async function roundTrip(blocks) {
  const { call, data } = workspace()
  await call('write_docx', { output: 'out.docx', blocks })
  const read = JSON.parse(await call('read_docx', { path: 'out.docx' }))
  return { text: read.parts.find(p => p.part === 'body')?.text, parts: unpack(data.get('out.docx')), data }
}
const part = (parts, name) => decode(parts.get(name))

test('write_docx round trips text in order, including table cells', async () => {
  const { text } = await roundTrip([
    { type: 'heading', level: 1, text: 'Meeting minutes' },
    { type: 'paragraph', text: 'Attendees: An, Binh.\nLocation: Hanoi' },
    { type: 'heading', level: 2, text: 'Actions' },
    { type: 'bullets', items: ['Send the quote', 'Book a room'] },
    { type: 'numbered', items: ['First', 'Second'] },
    { type: 'heading', level: 3, text: 'Budget' },
    { type: 'table', header: ['Item', 'Qty', 'Price'], rows: [['Lamp', 2, 150000], ['Desk', 1, 3.5], ['Short']] },
    { type: 'paragraph', text: 'End' },
  ])
  assert.equal(text, [
    'Meeting minutes', 'Attendees: An, Binh.\nLocation: Hanoi', 'Actions', 'Send the quote', 'Book a room', 'First', 'Second', 'Budget',
    'Item | Qty | Price', 'Lamp | 2 | 150000', 'Desk | 1 | 3.5', 'Short |  | ', 'End',
  ].join('\n'))
})

test('XML specials, tabs and line breaks survive; other control characters are refused with the block', async () => {
  const special = `A & B < C > "D" 'E' &amp; <w:p/> ]]>`
  const { text, parts } = await roundTrip([
    { type: 'paragraph', text: special },
    { type: 'paragraph', text: 'one\ttwo\r\nthree\rfour' },
    { type: 'bullets', items: [special] },
    { type: 'table', header: [special], rows: [[special]] },
  ])
  assert.equal(text, [special, 'one\ttwo\nthree\nfour', special, special, special].join('\n') + '\n') // Word needs a paragraph after a last table
  for (const [name, data] of parts) if (/\.(xml|rels)$/.test(name)) parse(decode(data), {})
  const { call, data } = workspace()
  for (const bad of ['a\x01b', 'a\x00b', 'a\x0bb', 'a\x7fb']) {
    await assert.rejects(() => call('write_docx', { output: 'o.docx', blocks: [{ type: 'heading', level: 1, text: 'ok' }, { type: 'paragraph', text: bad }] }),
      /^Error: Block 2 \(paragraph\) has a control character\. Use plain text; a line break \(\\n\) is fine\.$/)
  }
  await assert.rejects(() => call('write_docx', { output: 'o.docx', blocks: [{ type: 'table', header: ['a', 'b'], rows: [['x', 1], ['y\x02']] }] }), /Block 1 \(table\).*control character/)
  assert.equal(data.size, 0)
})

test('Vietnamese text is written whole and composed (NFC)', async () => {
  const composed = 'Biên bản họp: Nguyễn Thị Hương, Đặng Văn Ân, Trần Quốc Việt — ước tính 1.200.000 ₫'
  const decomposed = composed.normalize('NFD')
  assert.notEqual(composed, decomposed)
  const { text, parts } = await roundTrip([
    { type: 'heading', level: 1, text: decomposed },
    { type: 'paragraph', text: composed },
    { type: 'table', header: ['Họ và tên', 'Số tiền'], rows: [[decomposed, 1200000]] },
  ])
  assert.equal(text, [composed, composed, 'Họ và tên | Số tiền', `${composed} | 1200000`].join('\n') + '\n')
  assert.equal(part(parts, 'word/document.xml'), part(parts, 'word/document.xml').normalize('NFC'))
  // The default font covers Vietnamese.
  assert.match(part(parts, 'word/styles.xml'), /<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"\/>/)
})

test('write_docx never replaces a file, and the output must be a new .docx in the workspace', async () => {
  const { call, data } = workspace({ 'minutes.docx': 'Keep' })
  const blocks = [{ type: 'paragraph', text: 'x' }]
  await assert.rejects(() => call('write_docx', { output: 'minutes.docx', blocks }), /^Error: minutes\.docx already exists\. Choose a new filename\.$/)
  assert.equal(data.get('minutes.docx'), 'Keep')
  for (const output of ['../a.docx', 'C:\\a.docx', 'a.xlsx', 'a.doc', 'a']) {
    await assert.rejects(() => call('write_docx', { output, blocks }), /workspace|Choose a \.docx file\./)
  }
  assert.equal(data.size, 1)
  assert.deepEqual(JSON.parse(await call('write_docx', { output: 'letters/a.docx', blocks })), { output: 'letters/a.docx' })
})

test('a bad block says which block and what to use instead', async () => {
  const { call, data } = workspace()
  const write = blocks => call('write_docx', { output: 'o.docx', blocks })
  const ok = { type: 'paragraph', text: 'x' }
  await assert.rejects(() => write([ok, { type: 'image', src: 'a.png' }]), /^Error: Block 2 has type "image"\. Use heading, paragraph, bullets, numbered or table\.$/)
  await assert.rejects(() => write([{ text: 'x' }]), /^Error: Block 1 has no type\. Use heading, paragraph, bullets, numbered or table\.$/)
  await assert.rejects(() => write(['x']), /Block 1 must be an object with a type/)
  await assert.rejects(() => write([{ type: 'heading', level: 4, text: 'x' }]), /Block 1 \(heading\): level must be 1, 2 or 3\./)
  await assert.rejects(() => write([{ type: 'heading', text: 'x' }]), /Block 1 \(heading\): level must be 1, 2 or 3\./)
  await assert.rejects(() => write([{ type: 'heading', level: 1, text: '  ' }]), /Block 1 \(heading\): text must not be empty\./)
  await assert.rejects(() => write([{ type: 'paragraph' }]), /Block 1 \(paragraph\): text must be a string\./)
  await assert.rejects(() => write([{ type: 'paragraph', text: 'x', bold: true }]), /Block 1 \(paragraph\): bold is not an option\./)
  await assert.rejects(() => write([{ type: 'bullets', items: [] }]), /Block 1 \(bullets\): items must be a list of 1 to 200 texts\./)
  await assert.rejects(() => write([{ type: 'numbered', items: ['a', 2] }]), /Block 1 \(numbered\): item 2 must be text\./)
  await assert.rejects(() => write([{ type: 'table', header: [], rows: [] }]), /Block 1 \(table\): header must be a list of 1 to 20 texts\./)
  await assert.rejects(() => write([{ type: 'table', header: ['a'], rows: [[true]] }]), /Block 1 \(table\): row 1, cell 1 must be text or a number\./)
  await assert.rejects(() => write([{ type: 'table', header: ['a'], rows: [[Infinity]] }]), /cell 1 must be text or a number/)
  await assert.rejects(() => write([]), /Supply 1 to 2000 blocks\./)
  await assert.rejects(() => write('x'), /Supply 1 to 2000 blocks\./)
  await assert.rejects(() => write(Array(2001).fill(ok)), /Supply 1 to 2000 blocks\./)
  assert.equal(data.size, 0)
})

test('a table row longer than the header is refused; a shorter one is padded', async () => {
  const { call } = workspace()
  await assert.rejects(
    () => call('write_docx', { output: 'o.docx', blocks: [{ type: 'paragraph', text: 'x' }, { type: 'table', header: ['A', 'B'], rows: [['1', '2'], ['1', '2', '3']] }] }),
    /^Error: Block 2 \(table\): row 2 has 3 cells but the header has 2\. Shorten the row or add a header column\.$/,
  )
  const { parts } = await roundTrip([{ type: 'table', header: ['A', 'B', 'C'], rows: [['1']] }])
  const rows = part(parts, 'word/document.xml').match(/<w:tr>.*?<\/w:tr>/gs)
  assert.equal(rows.length, 2)
  assert.equal(rows[1].match(/<w:tc>/g).length, 3)
})

test('each numbered list starts again at 1, bullets share one list', async () => {
  const { parts } = await roundTrip([
    { type: 'numbered', items: ['a', 'b'] },
    { type: 'paragraph', text: 'between' },
    { type: 'numbered', items: ['c'] },
    { type: 'bullets', items: ['x'] },
    { type: 'bullets', items: ['y'] },
  ])
  const doc = part(parts, 'word/document.xml'), numbering = part(parts, 'word/numbering.xml')
  const used = [...doc.matchAll(/<w:pStyle w:val="(ListNumber|ListBullet)"\/><w:numPr><w:ilvl w:val="0"\/><w:numId w:val="(\d+)"\/>/g)].map(m => [m[1], m[2]])
  assert.equal(used.length, 5)
  const [a, b, c] = used.slice(0, 3).map(u => u[1])
  assert.equal(a, b)
  assert.notEqual(a, c)
  assert.equal(new Set(used.slice(3).map(u => u[1])).size, 1)
  // Quick Look ignores a restart override, so every numbered list is its own definition that starts at 1.
  const abstractOf = id => new RegExp(`<w:num w:numId="${id}"><w:abstractNumId w:val="(\\d+)"/>`).exec(numbering)[1]
  assert.notEqual(abstractOf(a), abstractOf(c))
  for (const id of [a, c]) {
    assert.match(numbering, new RegExp(`<w:abstractNum w:abstractNumId="${abstractOf(id)}">.*?<w:start w:val="1"/><w:numFmt w:val="decimal"/>`, 's'))
  }
  assert.equal(abstractOf(a), abstractOf(b))
  assert.match(numbering, /<w:numFmt w:val="decimal"\/>/)
  assert.match(numbering, /<w:numFmt w:val="bullet"\/>/)
})

test('the package has the parts Word, LibreOffice and Quick Look need', async () => {
  const { parts } = await roundTrip([
    { type: 'heading', level: 1, text: 'T' }, { type: 'heading', level: 2, text: 'T' }, { type: 'heading', level: 3, text: 'T' },
    { type: 'table', header: ['Name', 'Amount'], rows: [['a', 1], ['b', 'text']] },
  ])
  assert.equal([...parts.keys()][0], '[Content_Types].xml')
  assert.deepEqual([...parts.keys()].sort(), [
    '[Content_Types].xml', '_rels/.rels', 'docProps/app.xml', 'docProps/core.xml', 'word/_rels/document.xml.rels',
    'word/document.xml', 'word/numbering.xml', 'word/settings.xml', 'word/styles.xml',
  ])
  const types = part(parts, '[Content_Types].xml')
  for (const name of ['document', 'styles', 'numbering', 'settings']) assert.match(types, new RegExp(`PartName="/word/${name}\\.xml" ContentType="application/vnd\\.openxmlformats-officedocument\\.wordprocessingml\\.${name === 'document' ? 'document\\.main' : name}\\+xml"`))
  assert.match(types, /PartName="\/docProps\/core\.xml" ContentType="application\/vnd\.openxmlformats-package\.core-properties\+xml"/)
  assert.match(types, /PartName="\/docProps\/app\.xml"/)
  const rels = part(parts, '_rels/.rels')
  for (const target of ['word/document.xml', 'docProps/core.xml', 'docProps/app.xml']) assert.match(rels, new RegExp(`Target="${target}"`))
  const docRels = part(parts, 'word/_rels/document.xml.rels')
  for (const target of ['styles.xml', 'numbering.xml', 'settings.xml']) assert.match(docRels, new RegExp(`Target="${target}"`))
  const doc = part(parts, 'word/document.xml')
  assert.match(doc, /<w:pgSz w:w="11906" w:h="16838"\/>/)
  for (const level of [1, 2, 3]) assert.match(doc, new RegExp(`<w:pStyle w:val="Heading${level}"/>`))
  const styles = part(parts, 'word/styles.xml')
  for (const id of ['Normal', 'Heading1', 'Heading2', 'Heading3', 'ListBullet', 'ListNumber']) assert.match(styles, new RegExp(`<w:style w:type="paragraph"[^>]* w:styleId="${id}"`))
  // The header row is bold, shaded and repeats; numbers are right-aligned, text is not.
  const [head, ...body] = doc.match(/<w:tr>.*?<\/w:tr>/gs)
  assert.match(head, /<w:tblHeader\/>/)
  assert.match(head, /<w:shd [^>]*w:fill="[0-9A-F]{6}"/)
  assert.equal(head.match(/<w:b\/>/g).length, 2)
  assert.doesNotMatch(body.join(''), /<w:tblHeader\/>/)
  assert.match(body[0], /<w:jc w:val="right"\/><\/w:pPr><w:r><w:t xml:space="preserve">1<\/w:t>/)
  assert.doesNotMatch(body[0].split('</w:tc>')[0], /w:jc/)
  assert.doesNotMatch(body[1], /w:jc/) // a column with text in it is left-aligned
  assert.match(doc, /<w:tblBorders>/)
})

// The paragraphs of each table cell in the first table, as {text, right, bold}, row by row.
function cells(parts) {
  const doc = part(parts, 'word/document.xml')
  return doc.match(/<w:tr>.*?<\/w:tr>/gs).map(row => row.match(/<w:tc>.*?<\/w:tc>/gs).map(tc => ({
    text: [...tc.matchAll(/<w:t [^>]*>(.*?)<\/w:t>/g)].map(m => m[1]).join(''),
    right: /<w:jc w:val="right"\/>/.test(tc),
    bold: /<w:b\/>/.test(tc),
    xml: tc,
  })))
}

test('text that is a formatted number is right-aligned like a number; other text is not', async () => {
  const yes = ['520,000,000', '1.150', '12,75%', '-3.5', '+7', '1 200 000', '0', '5%']
  const no = ['DEN-02', 'Wed 16 Dec', '#1', '', '1.2 kg', '%', '-', '.', '1e5', '12/05', '1-2', '10:30', '5 %%', '--3']
  const { parts } = await roundTrip([{ type: 'table', header: ['A'], rows: [...yes, ...no].map(v => [v]) }])
  const [, ...body] = cells(parts)
  body.forEach(([c], i) => assert.equal(c.right, i < yes.length, JSON.stringify(c.text)))
})

test('a column heading is right-aligned when every non-empty cell below it is a number or numeric text', async () => {
  const { parts } = await roundTrip([{
    type: 'table', header: ['Mixed', 'Money', 'Text', 'Blank', 'Padded'],
    rows: [['DEN-02', '520,000,000', 'a', '', 5], ['3', 1, 'b', '', ''], ['x', '-3.5']],
    footer: ['Total', '12,75%', '', ''],
  }])
  const [head] = cells(parts)
  assert.deepEqual(head.map(c => c.right), [false, true, false, false, true])
})

test('empty cells do not stop a numeric column, and a column with no value at all stays left', async () => {
  const { parts } = await roundTrip([{ type: 'table', header: ['A', 'B'], rows: [['1', ''], ['', '']] }])
  assert.deepEqual(cells(parts)[0].map(c => c.right), [true, false])
})

test('footer is the last row: bold, padded, a heavier top border, not repeated, aligned like the rows', async () => {
  const blocks = [
    { type: 'table', header: ['Item', 'Amount', 'Share'], rows: [['Lamp', '520,000,000', 50], ['Desk', '1.150', 25]], footer: ['Total', '521,001,150'] },
    { type: 'paragraph', text: 'End' },
  ]
  const { parts, text } = await roundTrip(blocks)
  assert.equal(text, ['Item | Amount | Share', 'Lamp | 520,000,000 | 50', 'Desk | 1.150 | 25', 'Total | 521,001,150 | ', 'End'].join('\n'))
  const doc = part(parts, 'word/document.xml')
  const trs = doc.match(/<w:tr>.*?<\/w:tr>/gs)
  assert.equal(trs.length, 4)
  assert.equal(doc.match(/<w:tblHeader\/>/g).length, 1)
  const [, ...rows] = cells(parts)
  const footer = rows[2]
  assert.equal(footer.length, 3)
  assert.deepEqual(footer.map(c => c.bold), [true, true, true])
  assert.deepEqual(footer.map(c => c.right), [false, true, false])
  assert.deepEqual(rows[0].map(c => c.bold), [false, false, false])
  for (const c of footer) assert.match(c.xml, /<w:tcBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="808080"\/><\/w:tcBorders>/)
  assert.doesNotMatch(trs.slice(0, 3).join(''), /w:sz="8"/)
  assert.doesNotMatch(trs[3], /<w:tblHeader\/>/)
})

test('a footer works with no rows, and a table without one is as before', async () => {
  const { text } = await roundTrip([{ type: 'table', header: ['A', 'B'], rows: [], footer: ['Total', 1] }])
  assert.equal(text, 'A | B\nTotal | 1\n')
  const { parts } = await roundTrip([{ type: 'table', header: ['A'], rows: [['x']] }])
  assert.doesNotMatch(part(parts, 'word/document.xml'), /tcBorders/)
})

test('a footer longer than the header or with a bad cell is refused', async () => {
  const { call, data } = workspace()
  const write = footer => call('write_docx', { output: 'o.docx', blocks: [{ type: 'paragraph', text: 'x' }, { type: 'table', header: ['A', 'B'], rows: [['1', '2']], footer }] })
  await assert.rejects(() => write(['a', 'b', 'c']), /^Error: Block 2 \(table\): footer has 3 cells but the header has 2\. Shorten the footer or add a header column\.$/)
  await assert.rejects(() => write('Total'), /^Error: Block 2 \(table\): footer must be a list of cells\.$/)
  await assert.rejects(() => write([true]), /^Error: Block 2 \(table\): footer, cell 1 must be text or a number\.$/)
  await assert.rejects(() => write(['a\x01']), /Block 2 \(table\).*control character/)
  assert.equal(data.size, 0)
  await assert.doesNotReject(() => write(['Total']))
})

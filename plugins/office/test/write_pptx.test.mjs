import assert from 'node:assert/strict'
import { test } from 'node:test'
import { makeTools } from '../dev.openagentd/_tools.ts'
import { unpack } from '../dev.openagentd/_archive.ts'
import { readRows } from '../dev.openagentd/_sheet.ts'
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

// Writes the slides, reads the file back with read_pptx and returns its slides and the parts.
async function roundTrip(slides) {
  const { call, data } = workspace()
  await call('write_pptx', { output: 'out.pptx', slides })
  const read = JSON.parse(await call('read_pptx', { path: 'out.pptx' }))
  return { slides: read.slides, parts: unpack(data.get('out.pptx')), data, call }
}
const part = (parts, name) => decode(parts.get(name))

test('write_pptx round trips titles, bullets, table rows, notes and chart series', async () => {
  const chart = { type: 'column', title: 'Revenue', categories: ['Q1', 'Q2', 'Q3'], series: [{ name: 'North', values: [1, 2.5, null] }, { name: 'South', values: [3, 4, 5] }] }
  const { slides } = await roundTrip([
    { title: 'Quarterly review', subtitle: 'Sales team' },
    { title: 'Highlights', bullets: ['Revenue up', '- not special', '  nor this'], notes: 'Say hello.\nThen the numbers.' },
    { title: 'Prices', table: { header: ['Item', 'Qty', 'Price'], rows: [['Lamp', 2, 150000], ['Desk', 1, '3.5'], ['Short']], footer: ['Total', 3, '150,003.5'] } },
    { title: 'Revenue by quarter', chart, notes: 'Chart notes' },
    { title: 'Thank you' },
  ])
  assert.deepEqual(slides, [
    { slide: 1, title: 'Quarterly review', text: 'Sales team' },
    { slide: 2, title: 'Highlights', text: 'Revenue up\n- not special\n  nor this', notes: 'Say hello.\nThen the numbers.' },
    { slide: 3, title: 'Prices', text: 'Item | Qty | Price\nLamp | 2 | 150000\nDesk | 1 | 3.5\nShort |  | \nTotal | 3 | 150,003.5' },
    { slide: 4, title: 'Revenue by quarter', text: '', notes: 'Chart notes', charts: [{ title: 'Revenue', series: [
      { name: 'North', categories: ['Q1', 'Q2', 'Q3'], values: [1, 2.5, null] },
      { name: 'South', categories: ['Q1', 'Q2', 'Q3'], values: [3, 4, 5] },
    ] }] },
    { slide: 5, title: 'Thank you', text: '' },
  ])
})

test('every chart type is written with cached values and reads back', async () => {
  const base = { categories: ['A', 'B'], series: [{ name: 'S', values: [10, 20] }] }
  const { slides, parts } = await roundTrip(['bar', 'column', 'line', 'pie'].map(type => ({ title: type, chart: { type, ...base } })))
  assert.deepEqual(slides.map(s => s.charts), Array(4).fill([{ series: [{ name: 'S', categories: ['A', 'B'], values: [10, 20] }] }]))
  const xml = n => part(parts, `ppt/charts/chart${n}.xml`)
  assert.match(xml(1), /<c:barChart><c:barDir val="bar"\/>/)
  assert.match(xml(2), /<c:barChart><c:barDir val="col"\/>/)
  assert.match(xml(3), /<c:lineChart>/)
  assert.match(xml(4), /<c:pieChart>/)
  for (let n = 1; n <= 4; n++) {
    assert.match(xml(n), /<c:strCache><c:ptCount val="2"\/><c:pt idx="0"><c:v>A<\/c:v><\/c:pt>/)
    assert.match(xml(n), /<c:numCache><c:formatCode>General<\/c:formatCode><c:ptCount val="2"\/><c:pt idx="0"><c:v>10<\/c:v>/)
    assert.match(xml(n), /<c:autoTitleDeleted val="1"\/>/) // no title: not the series name
  }
  assert.doesNotMatch(xml(1), /<c:legend>/) // one series needs none
  assert.match(xml(4), /<c:legend>/) // a pie names its slices
  assert.match(xml(4), /<c:dPt>/)
  // The relationship and content type of the chart are in place.
  assert.match(part(parts, 'ppt/slides/_rels/slide1.xml.rels'), /Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/chart" Target="\.\.\/charts\/chart1\.xml"/)
  assert.match(part(parts, '[Content_Types].xml'), /PartName="\/ppt\/charts\/chart1\.xml" ContentType="application\/vnd\.openxmlformats-officedocument\.drawingml\.chart\+xml"/)
})

test('the first slide of a deck with only a title is a title slide; slides with content use their own layouts', async () => {
  const { parts } = await roundTrip([
    { title: 'Deck', subtitle: 'Sub' },
    { title: 'Bullets', bullets: ['a'] },
    { title: 'Table', table: { header: ['A'], rows: [['1']] } },
    { title: 'Chart', chart: { type: 'bar', categories: ['A'], series: [{ name: 'S', values: [1] }] } },
    { title: 'Closing' },
  ])
  const layout = n => /slideLayouts\/(slideLayout\d)\.xml/.exec(part(parts, `ppt/slides/_rels/slide${n}.xml.rels`))[1]
  const type = name => /<p:sldLayout [^>]*type="(\w+)"/.exec(part(parts, `ppt/slideLayouts/${name}.xml`))[1]
  assert.deepEqual([1, 2, 3, 4, 5].map(n => type(layout(n))), ['title', 'obj', 'titleOnly', 'titleOnly', 'title'])
  assert.match(part(parts, 'ppt/slides/slide1.xml'), /<p:ph type="ctrTitle"\/>.*<p:ph type="subTitle" idx="1"\/>/s)
  assert.match(part(parts, 'ppt/slides/slide2.xml'), /<p:ph type="title"\/>.*<p:ph idx="1"\/>/s)
})

test('the package is 16:9 with a master, its layouts, a theme, properties and content types, and every relationship resolves', async () => {
  const { parts } = await roundTrip([
    { title: 'A', notes: 'n' },
    { title: 'B', bullets: ['x'], notes: 'n2' },
    { title: 'C', chart: { type: 'pie', categories: ['A'], series: [{ name: 'S', values: [1] }] } },
  ])
  assert.equal([...parts.keys()][0], '[Content_Types].xml')
  for (const [name, data] of parts) if (/\.(xml|rels)$/.test(name)) parse(decode(data), {})
  const types = part(parts, '[Content_Types].xml')
  const overrides = new Set([...types.matchAll(/<Override PartName="\/([^"]+)"/g)].map(m => m[1]))
  for (const name of parts.keys()) if (name !== '[Content_Types].xml' && !/\.(rels|xlsx)$/.test(name)) assert.ok(overrides.has(name), `${name} has a content type`)
  for (const name of overrides) assert.ok(parts.has(name), `${name} exists`)
  // Every internal relationship points to a part, and ids are unique in a file.
  for (const [name, data] of parts) {
    if (!name.endsWith('.rels')) continue
    const owner = name.replace('_rels/', '').replace(/\.rels$/, '')
    const ids = []
    parse(decode(data), { open(tag, attrs) {
      if (tag !== 'Relationship') return
      ids.push(attrs.Id)
      const path = (attrs.Target.startsWith('/') ? [] : owner.split('/').slice(0, -1))
      for (const seg of attrs.Target.split('/')) seg === '..' ? path.pop() : seg && path.push(seg)
      assert.ok(parts.has(path.join('/')), `${name}: ${attrs.Target} exists`)
    } })
    assert.equal(new Set(ids).size, ids.length)
  }
  assert.match(types, /<Default Extension="xlsx" ContentType="application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.sheet"\/>/)
  const pres = part(parts, 'ppt/presentation.xml')
  assert.match(pres, /<p:sldSz cx="12192000" cy="6858000"\/>/)
  assert.match(pres, /<p:notesMasterIdLst>/)
  assert.equal(pres.match(/<p:sldId /g).length, 3)
  for (const name of ['slideMasters/slideMaster1', 'theme/theme1', 'notesMasters/notesMaster1', 'theme/theme2', 'slideLayouts/slideLayout1', 'slideLayouts/slideLayout2', 'slideLayouts/slideLayout3', 'presProps', 'viewProps', 'tableStyles'])
    assert.ok(parts.has(`ppt/${name}.xml`), name)
  assert.ok(parts.has('docProps/core.xml') && parts.has('docProps/app.xml'))
  assert.match(part(parts, 'ppt/theme/theme1.xml'), /<a:latin typeface="Arial"\/>/)
  assert.ok(parts.has('ppt/notesSlides/notesSlide1.xml') && parts.has('ppt/notesSlides/notesSlide2.xml') && !parts.has('ppt/notesSlides/notesSlide3.xml'))
})

test('a deck with no notes has no notes master or notes slide', async () => {
  const { parts } = await roundTrip([{ title: 'A' }, { title: 'B', bullets: ['x'] }])
  assert.deepEqual([...parts.keys()].filter(name => /notes/i.test(name)), [])
  assert.doesNotMatch(part(parts, 'ppt/presentation.xml'), /notesMaster/)
  assert.equal([...parts.keys()].filter(name => name.startsWith('ppt/theme/')).length, 1)
})

test('XML specials survive, Vietnamese is written whole and composed, line breaks in notes and cells', async () => {
  const special = `A & B < C > "D" 'E' &amp; <a:t/> ]]>`
  const composed = 'Biên bản họp: Nguyễn Thị Hương — 1.200.000 ₫'
  const decomposed = composed.normalize('NFD')
  assert.notEqual(composed, decomposed)
  const { slides, parts } = await roundTrip([
    { title: special, bullets: [special, decomposed], notes: `${special}\r\nline two\rline three` },
    { title: decomposed, table: { header: [special, 'two'], rows: [['one\ntwo', decomposed]] } },
  ])
  assert.deepEqual(slides, [
    { slide: 1, title: special, text: `${special}\n${composed}`, notes: `${special}\nline two\nline three` },
    { slide: 2, title: composed, text: `${special} | two\none\ntwo | ${composed}` },
  ])
  for (const [name, data] of parts) if (/\.(xml|rels)$/.test(name)) assert.equal(decode(data), decode(data).normalize('NFC'))
})

test('write_pptx never replaces a file, and the output must be a new .pptx in the workspace', async () => {
  const { call, data } = workspace({ 'deck.pptx': 'Keep' })
  const slides = [{ title: 'x' }]
  await assert.rejects(() => call('write_pptx', { output: 'deck.pptx', slides }), /^Error: deck\.pptx already exists\. Choose a new filename\.$/)
  assert.equal(data.get('deck.pptx'), 'Keep')
  for (const output of ['../a.pptx', 'C:\\a.pptx', 'a.docx', 'a.ppt', 'a']) {
    await assert.rejects(() => call('write_pptx', { output, slides }), /workspace|Choose a \.pptx file\./)
  }
  assert.equal(data.size, 1)
  assert.deepEqual(JSON.parse(await call('write_pptx', { output: 'decks/a.pptx', slides })), { output: 'decks/a.pptx' })
})

test('a bad slide says which slide and what to use instead', async () => {
  const { call, data } = workspace()
  const write = slides => call('write_pptx', { output: 'o.pptx', slides })
  const ok = { title: 'x' }
  const chart = { type: 'bar', categories: ['A'], series: [{ name: 'S', values: [1] }] }
  await assert.rejects(() => write([]), /^Error: Supply 1 to 100 slides\.$/)
  await assert.rejects(() => write('x'), /^Error: Supply 1 to 100 slides\.$/)
  await assert.rejects(() => write(Array(101).fill(ok)), /^Error: Supply 1 to 100 slides\.$/)
  await assert.rejects(() => write([ok, 'x']), /^Error: Slide 2 must be an object with a title\.$/)
  await assert.rejects(() => write([{}]), /^Error: Slide 1: title must be text\.$/)
  await assert.rejects(() => write([{ title: ' ' }]), /^Error: Slide 1: title must not be empty\.$/)
  await assert.rejects(() => write([ok, { title: 'a\nb' }]), /^Error: Slide 2: title must be one line\.$/)
  await assert.rejects(() => write([{ title: 'x'.repeat(151) }]), /Slide 1: title is longer than 150 characters\./)
  await assert.rejects(() => write([{ title: 'a\x01' }]), /^Error: Slide 1 has a control character\. Use plain text; a line break \(\\n\) is fine\.$/)
  await assert.rejects(() => write([{ title: 'x', color: 'red' }]), /^Error: Slide 1: color is not an option\.$/)
  await assert.rejects(() => write([{ title: 'x', bullets: ['a'], subtitle: 's' }]), /^Error: Slide 1: subtitle is only for a slide with no bullets, table or chart\. Use a bullet instead\.$/)
  await assert.rejects(() => write([ok, { title: 'x', bullets: ['a'], chart }]), /^Error: Slide 2 has more than one of bullets, table and chart \(bullets, chart\)\. Put each on its own slide\.$/)
  await assert.rejects(() => write([{ title: 'x', bullets: [] }]), /^Error: Slide 1: bullets must be a list of 1 to 30 texts\.$/)
  await assert.rejects(() => write([{ title: 'x', bullets: Array(31).fill('a') }]), /bullets must be a list of 1 to 30 texts/)
  await assert.rejects(() => write([{ title: 'x', bullets: ['a', 2] }]), /^Error: Slide 1: bullet 2 must be text\.$/)
  await assert.rejects(() => write([{ title: 'x', bullets: ['a\nb'] }]), /^Error: Slide 1: bullet 1 must be one line\.$/)
  await assert.rejects(() => write([{ title: 'x', bullets: [' '] }]), /^Error: Slide 1: bullet 1 must not be empty\.$/)
  await assert.rejects(() => write([{ title: 'x', notes: 5 }]), /^Error: Slide 1: notes must be text\.$/)
  await assert.rejects(() => write([{ title: 'x', notes: 'a'.repeat(10001) }]), /notes is longer than 10000 characters/)
  assert.equal(data.size, 0)
})

test('table rules are those of write_docx: limits, padding, bad cells, footer', async () => {
  const { call, data } = workspace()
  const write = table => call('write_pptx', { output: 'o.pptx', slides: [{ title: 'x' }, { title: 'T', table }] })
  await assert.rejects(() => write({ header: [], rows: [] }), /^Error: Slide 2 \(table\): header must be a list of 1 to 20 texts\.$/)
  await assert.rejects(() => write({ header: Array(21).fill('a'), rows: [] }), /header must be a list of 1 to 20 texts/)
  await assert.rejects(() => write({ header: ['a'], rows: Array(31).fill(['1']) }), /^Error: Slide 2 \(table\): rows must be a list of at most 30 rows\.$/)
  await assert.rejects(() => write({ header: ['a'] }), /rows must be a list of at most 30 rows/)
  await assert.rejects(() => write({ header: [1], rows: [] }), /^Error: Slide 2 \(table\): header 1 must be text\.$/)
  await assert.rejects(() => write({ header: ['A', 'B'], rows: [['1', '2'], ['1', '2', '3']] }), /^Error: Slide 2 \(table\): row 2 has 3 cells but the header has 2\. Shorten the row or add a header column\.$/)
  await assert.rejects(() => write({ header: ['A'], rows: [[true]] }), /^Error: Slide 2 \(table\): row 1, cell 1 must be text or a number\.$/)
  await assert.rejects(() => write({ header: ['A'], rows: [[Infinity]] }), /cell 1 must be text or a number/)
  await assert.rejects(() => write({ header: ['A', 'B'], rows: [], footer: ['a', 'b', 'c'] }), /^Error: Slide 2 \(table\): footer has 3 cells but the header has 2\. Shorten the footer or add a header column\.$/)
  await assert.rejects(() => write({ header: ['A'], rows: [], footer: 'Total' }), /^Error: Slide 2 \(table\): footer must be a list of cells\.$/)
  await assert.rejects(() => write({ header: ['A'], rows: [['a\x02']] }), /Slide 2 \(table\).*control character/)
  await assert.rejects(() => write({ header: ['A'], rows: [], extra: 1 }), /^Error: Slide 2 \(table\): extra is not an option\.$/)
  assert.equal(data.size, 0)
  await assert.doesNotReject(() => write({ header: Array(20).fill('a'), rows: Array(30).fill(Array(20).fill('1')), footer: ['Total'] }))
})

// The cells of the first table of a slide, row by row, as {text, right, bold, size}.
function cells(parts, n = 1) {
  const xml = part(parts, `ppt/slides/slide${n}.xml`)
  return xml.match(/<a:tr .*?<\/a:tr>/gs).map(row => row.match(/<a:tc>.*?<\/a:tc>/gs).map(tc => ({
    text: [...tc.matchAll(/<a:t>(.*?)<\/a:t>/g)].map(m => m[1]).join(''),
    right: /<a:pPr algn="r"\/>/.test(tc),
    bold: /<a:(?:rPr|endParaRPr) [^>]*b="1"/.test(tc),
    size: Number(/sz="(\d+)"/.exec(tc)?.[1]),
    xml: tc,
  })))
}

test('table: header row is filled and bold, numbers are right-aligned, the footer is bold under a heavier line', async () => {
  const { parts } = await roundTrip([{ title: 'T', table: {
    header: ['Name', 'Amount', 'Blank'], rows: [['Lamp', '520,000,000', ''], ['Desk', 12.5, ''], ['DEN-02', '-3.5']], footer: ['Total', '12,75%'],
  } }])
  const [head, ...body] = cells(parts)
  assert.deepEqual(head.map(c => c.bold), [true, true, true])
  assert.deepEqual(head.map(c => c.right), [false, true, false])
  assert.match(head[0].xml, /<a:tcPr [^>]*><a:solidFill><a:schemeClr val="accent1"\/><\/a:solidFill><\/a:tcPr>/)
  assert.deepEqual(body[0].map(c => c.right), [false, true, false])
  assert.deepEqual(body[2].map(c => c.right), [false, true, false])
  assert.deepEqual(body[3].map(c => c.bold), [true, true, true])
  assert.deepEqual(body[3].map(c => c.right), [false, true, false])
  assert.deepEqual(body[0].map(c => c.bold), [false, false, false])
  assert.match(body[3][0].xml, /<a:lnT w="19050"/)
  assert.doesNotMatch(body[0][0].xml, /<a:lnT/)
  const xml = part(parts, 'ppt/slides/slide1.xml')
  // The columns add up to the table's width, and the rows fit under the title.
  const frame = /<p:xfrm><a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(xml).slice(1).map(Number)
  assert.equal([...xml.matchAll(/<a:gridCol w="(\d+)"/g)].reduce((n, m) => n + Number(m[1]), 0), frame[2])
  assert.equal([...xml.matchAll(/<a:tr h="(\d+)"/g)].reduce((n, m) => n + Number(m[1]), 0), frame[3])
  assert.ok(frame[1] + frame[3] <= 6858000 - 400000)
})

test('a big table gets a smaller font and still fits under the title; a table that cannot fit is refused', async () => {
  const row = c => Array.from({ length: 4 }, (_, i) => `Cell ${c} ${i}`)
  const size = async rows => {
    const { parts } = await roundTrip([{ title: 'T', table: { header: ['A', 'B', 'C', 'D'], rows: Array.from({ length: rows }, (_, i) => row(i)) } }])
    const xml = part(parts, 'ppt/slides/slide1.xml')
    const frame = /<p:xfrm><a:off x="\d+" y="(\d+)"\/><a:ext cx="\d+" cy="(\d+)"\/>/.exec(xml).slice(1).map(Number)
    assert.ok(frame[0] + frame[1] <= 6858000 - 400000, `${rows} rows fit`)
    return cells(parts)[1][0].size
  }
  const [small, mid, big] = [await size(2), await size(20), await size(30)]
  assert.ok(small > mid && mid > big && big >= 600, `${small} ${mid} ${big}`)
  const { call } = workspace()
  const long = 'word '.repeat(40).trim()
  await assert.rejects(() => call('write_pptx', { output: 'o.pptx', slides: [{ title: 'x' }, { title: 'T', table: { header: Array(20).fill('h'), rows: Array(30).fill(Array(20).fill(long)) } }] }),
    /^Error: Slide 2: the table has too much text for one slide\. Shorten the cells or put some rows on another slide\.$/)
})

test('bullets get a font that fits: smaller for many or long ones, two columns for the most', async () => {
  const sizeOf = async bullets => {
    const { parts, slides } = await roundTrip([{ title: 'T', bullets }])
    const xml = part(parts, 'ppt/slides/slide1.xml')
    return { size: Number(/<a:rPr sz="(\d+)"\/><a:t>/.exec(xml.split('idx="1"')[1])[1]), columns: /name="Content 3"/.test(xml) ? 2 : 1, text: slides.at(-1).text }
  }
  const few = await sizeOf(['a', 'b'])
  const bullets = Array.from({ length: 30 }, (_, i) => `Bullet ${i + 1} of about sixty characters, which is plenty here ok`)
  const many = await sizeOf(bullets)
  assert.deepEqual({ ...few, text: undefined }, { size: 2800, columns: 1, text: undefined })
  assert.equal(many.columns, 2)
  assert.equal(many.text, bullets.join('\n')) // both boxes, in order
  assert.ok(many.size >= 1000 && many.size < few.size)
  const { call } = workspace()
  await assert.rejects(() => call('write_pptx', { output: 'o.pptx', slides: [{ title: 'x', bullets: Array(30).fill('word '.repeat(60).trim()) }] }),
    /^Error: Slide 1: the bullets do not fit on one slide\. Shorten them or put some on another slide\.$/)
})

test('a long title gets a smaller font so it stays within its box', async () => {
  const { parts } = await roundTrip([{ title: 'Short' }, { title: 'x'.repeat(10) + ' word'.repeat(26), bullets: ['a'] }, { title: 'Short', bullets: ['a'] }])
  const size = n => Number(/<p:ph type="(?:ctrTitle|title)"\/>.*?<a:rPr sz="(\d+)"/s.exec(part(parts, `ppt/slides/slide${n}.xml`))[1])
  assert.ok(size(1) > 3200 && size(3) === 3200 && size(2) < 3200 && size(2) >= 2000, `${size(1)} ${size(2)} ${size(3)}`)
})

test('chart rules: type, categories, series, values and title', async () => {
  const { call, data } = workspace()
  const ok = { type: 'bar', categories: ['A', 'B'], series: [{ name: 'S', values: [1, 2] }] }
  let count = 0
  const write = chart => call('write_pptx', { output: `o${++count}.pptx`, slides: [{ title: 'x' }, { title: 'C', chart: { ...ok, ...chart } }] })
  await assert.rejects(() => write({ type: 'radar' }), /^Error: Slide 2 \(chart\): type must be bar, column, line or pie\.$/)
  await assert.rejects(() => write({ categories: [] }), /^Error: Slide 2 \(chart\): categories must be a list of 1 to 50 texts\.$/)
  await assert.rejects(() => write({ categories: Array(51).fill('a'), series: [{ name: 'S', values: Array(51).fill(1) }] }), /categories must be a list of 1 to 50 texts/)
  await assert.rejects(() => write({ categories: ['A', 1], series: [{ name: 'S', values: [1, 2] }] }), /^Error: Slide 2 \(chart\): category 2 must be text\.$/)
  await assert.rejects(() => write({ series: [] }), /^Error: Slide 2 \(chart\): series must be a list of 1 to 6 series\.$/)
  await assert.rejects(() => write({ series: Array(7).fill({ name: 'S', values: [1, 2] }) }), /series must be a list of 1 to 6 series/)
  await assert.rejects(() => write({ series: [{ name: 'S', values: [1] }] }), /^Error: Slide 2 \(chart\): series 1 has 1 values but there are 2 categories\.$/)
  await assert.rejects(() => write({ series: [{ name: 'S', values: [1, '2'] }] }), /^Error: Slide 2 \(chart\): series 1, value 2 must be a number or null\.$/)
  await assert.rejects(() => write({ series: [{ name: 'S', values: [1, NaN] }] }), /series 1, value 2 must be a number or null/)
  await assert.rejects(() => write({ series: [{ values: [1, 2] }] }), /^Error: Slide 2 \(chart\): series 1: name must be text\.$/)
  await assert.rejects(() => write({ series: [{ name: 'S', values: [1, 2], color: 'red' }] }), /^Error: Slide 2 \(chart\): series 1: color is not an option\.$/)
  await assert.rejects(() => write({ type: 'pie', series: [{ name: 'S', values: [1, 2] }, { name: 'T', values: [1, 2] }] }), /^Error: Slide 2 \(chart\): a pie chart has exactly 1 series\.$/)
  await assert.rejects(() => write({ title: 'a\nb' }), /Slide 2 \(chart\): title must be one line/)
  await assert.rejects(() => write({ legend: true }), /^Error: Slide 2 \(chart\): legend is not an option\.$/)
  assert.equal(data.size, 0)
  await assert.doesNotReject(() => write({ type: 'pie' }))
  await assert.doesNotReject(() => write({ type: 'line', categories: Array(50).fill('a'), series: Array(6).fill({ name: 'S', values: Array(50).fill(null) }) }))
})

test('each chart embeds a workbook with its data, so Edit Data works and Quick Look can draw it', async () => {
  const { parts } = await roundTrip([{ title: 'C', chart: { type: 'column', categories: ['Q1', '2024', 'Q3'], series: [{ name: 'One', values: [1, null, 3] }, { name: 'Two', values: [4, 5, 6.5] }] } }])
  assert.match(part(parts, 'ppt/charts/chart1.xml'), /<c:externalData r:id="rId1"><c:autoUpdate val="0"\/><\/c:externalData>/)
  assert.match(part(parts, 'ppt/charts/_rels/chart1.xml.rels'), /Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/package" Target="\.\.\/embeddings\/Microsoft_Excel_Sheet1\.xlsx"/)
  assert.deepEqual(readRows(parts.get('ppt/embeddings/Microsoft_Excel_Sheet1.xlsx'), 'xlsx'), [[null, 'One', 'Two'], ['Q1', 1, 4], ['2024', null, 5], ['Q3', 3, 6.5]])
  assert.match(part(parts, 'ppt/charts/chart1.xml'), /<c:f>Sheet1!\$B\$2:\$B\$4<\/c:f>/)
})

test('a multi-series chart has a legend, a null value is left out of the cache, and the first bar category is on top', async () => {
  const { parts } = await roundTrip([{ title: 'C', chart: { type: 'bar', title: 'Sales', categories: ['A', 'B'], series: [{ name: 'One', values: [1, null] }, { name: 'Two', values: [null, 2] }] } }])
  const xml = part(parts, 'ppt/charts/chart1.xml')
  assert.match(xml, /<c:legend><c:legendPos val="b"\/>/)
  assert.doesNotMatch(xml, /<c:pt idx="1"><c:v>null/)
  assert.match(xml, /<c:ptCount val="2"\/><c:pt idx="0"><c:v>1<\/c:v><\/c:pt><\/c:numCache>/)
  assert.match(xml, /<c:autoTitleDeleted val="0"\/>/)
  assert.match(xml, /<c:orientation val="maxMin"\/>/)
})

test('a deck of 100 slides with tables is written in one call and a deck written here can be filled by fill_pptx', async () => {
  const slides = Array.from({ length: 100 }, (_, i) => ({ title: `Slide ${i + 1}`, table: { header: ['Item', 'Qty', 'Price'], rows: Array.from({ length: 10 }, (_, r) => [`Item ${r}`, r, r * 1000]) }, notes: `Note ${i + 1}` }))
  const { slides: read } = await roundTrip(slides)
  assert.equal(read.length, 100)
  assert.equal(read[99].notes, 'Note 100')
  const { call, data } = workspace()
  await call('write_pptx', { output: 'a.pptx', slides: [{ title: 'Hello {{name}}', subtitle: 'for {{ team }}', notes: 'ask {{name}}' }, { title: 'Next', bullets: ['{{name}}'] }] })
  await call('fill_pptx', { template: 'a.pptx', output: 'b.pptx', values: { name: 'An', team: 'Sales' } })
  const filled = JSON.parse(await call('read_pptx', { path: 'b.pptx' }))
  assert.deepEqual(filled.slides, [
    { slide: 1, title: 'Hello An', text: 'for Sales', notes: 'ask An' },
    { slide: 2, title: 'Next', text: 'An' },
  ])
  assert.ok(data.has('b.pptx'))
  await call('write_pptx', { output: 'c.pptx', slides: [{ title: 'Sales for {{team}}', chart: { type: 'column', categories: ['Q1', 'Q2'], series: [{ name: 'Sales', values: [1, 2] }] } }] })
  await call('fill_pptx', { template: 'c.pptx', output: 'd.pptx', values: { team: 'North' } })
  const charted = JSON.parse(await call('read_pptx', { path: 'd.pptx' }))
  assert.equal(charted.slides[0].title, 'Sales for North')
  assert.deepEqual(charted.slides[0].charts[0].series[0].values, [1, 2])
})

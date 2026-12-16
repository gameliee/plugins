// Builders shared by the tests. Not a test file: `node --test test/*.test.mjs` skips it.
import { pack } from '../dev.openagentd/_archive.ts'
import { encode } from '../dev.openagentd/_xml.ts'

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const pkg = 'http://schemas.openxmlformats.org/package/2006/relationships'

const cell = (value, row, column) => {
  const ref = String.fromCharCode(64 + column) + row
  if (value === null) return `<c r="${ref}"/>`
  if (typeof value === 'object') return `<c r="${ref}" t="e"><v>${value.error}</v></c>`
  return typeof value === 'number' ? `<c r="${ref}"><v>${value}</v></c>` : `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`
}

// An XLSX with one entry per item: { name, kind: 'worksheet' | 'chartsheet', state, rows }.
export function workbook(sheets) {
  const parts = new Map([
    ['[Content_Types].xml', encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')],
    ['_rels/.rels', encode(`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)],
  ])
  const entries = [], rels = []
  sheets.forEach(({ name, kind = 'worksheet', state, rows = [] }, i) => {
    const n = i + 1, folder = kind === 'chartsheet' ? 'chartsheets' : 'worksheets'
    entries.push(`<sheet name="${name}" sheetId="${n}"${state ? ` state="${state}"` : ''} r:id="rId${n}"/>`)
    rels.push(`<Relationship Id="rId${n}" Type="${rel}/${kind}" Target="${folder}/sheet${n}.xml"/>`)
    const data = rows.map((row, r) => `<row r="${r + 1}">${row.map((v, c) => cell(v, r + 1, c + 1)).join('')}</row>`).join('')
    parts.set(`xl/${folder}/sheet${n}.xml`, encode(kind === 'chartsheet' ? `<chartsheet xmlns="${main}"/>` : `<worksheet xmlns="${main}"><sheetData>${data}</sheetData></worksheet>`))
  })
  parts.set('xl/workbook.xml', encode(`<workbook xmlns="${main}" xmlns:r="${rel}"><sheets>${entries.join('')}</sheets></workbook>`))
  parts.set('xl/_rels/workbook.xml.rels', encode(`<Relationships xmlns="${pkg}">${rels.join('')}</Relationships>`))
  return pack(parts)
}

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

// The text of every <w:t> run in this WordprocessingML, joined, with entities left as written.
export const wordText = xml => [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map(m => m[1]).join('')

// A DOCX whose body holds one paragraph per text.
export const docx = (...paragraphs) => docxBody(paragraphs.map(text => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`).join(''))

// A DOCX with this WordprocessingML as its body.
export function docxBody(body) {
  return pack(new Map([
    ['[Content_Types].xml', encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['word/document.xml', encode(`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`)],
  ]))
}

// The inline drawing that shows the n-th chart (from 1) of a Word part, as Word writes it.
export const wordChart = n =>
  `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1" cy="1"/><a:graphic xmlns:a="${dml}"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${rel}" r:id="rIdC${n}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`

// A DOCX with this WordprocessingML as its body and `charts`, the XML of chart parts, the n-th one related
// to the body as rIdC<n> (see wordChart). `others` maps another part ("header1", "footer1") to
// { body, charts } in the same way; its XML is <w:hdr> or <w:ftr> around the body.
export function docxCharts(body, charts = [], others = {}) {
  const parts = new Map(), types = []
  let count = 0
  const add = (name, root, inner, xmls) => {
    parts.set(`word/${name}.xml`, encode(`<w:${root} xmlns:w="${ns}">${inner}</w:${root}>`))
    types.push(`<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name === 'document' ? 'document.main' : name.replace(/\d+$/, '')}+xml"/>`)
    const rels = xmls.map((xml, n) => {
      parts.set(`word/charts/chart${++count}.xml`, encode(xml))
      types.push(`<Override PartName="/word/charts/chart${count}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`)
      return `<Relationship Id="rIdC${n + 1}" Type="${rel}/chart" Target="charts/chart${count}.xml"/>`
    })
    if (rels.length) parts.set(`word/_rels/${name}.xml.rels`, encode(`<Relationships xmlns="${pkg}">${rels.join('')}</Relationships>`))
  }
  add('document', 'document', `<w:body>${body}</w:body>`, charts)
  for (const [name, other] of Object.entries(others)) add(name, name.startsWith('header') ? 'hdr' : 'ftr', other.body, other.charts ?? [])
  parts.set('[Content_Types].xml', encode(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${types.join('')}</Types>`))
  return pack(parts)
}

const pml = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const dml = 'http://schemas.openxmlformats.org/drawingml/2006/main'

// A PPTX from slides in presentation order: { file, show, shapes, notes, charts }. `file` names the part
// (slide<n> by position when omitted), `show: false` hides the slide, `shapes` is the XML of its shape
// tree, `notes` the XML of its notes slide's shape tree and `charts` the XML of chart parts, the n-th
// one related to the slide as rIdC<n> (see chartFrame). The slides are listed in presentation.xml in
// the order given, with relationship ids that do not follow that order.
export function pptx(slides) {
  const parts = new Map()
  const ids = [], rels = []
  let charts = 0
  const types = []
  slides.forEach(({ file, show, shapes = '', notes, charts: chartParts = [] }, i) => {
    const name = file ?? `slide${i + 1}`, id = `rId${slides.length - i + 10}`
    ids.push(`<p:sldId id="${256 + i}" r:id="${id}"/>`)
    rels.push(`<Relationship Id="${id}" Type="${rel}/slide" Target="slides/${name}.xml"/>`)
    parts.set(`ppt/slides/${name}.xml`, encode(`<p:sld xmlns:p="${pml}" xmlns:a="${dml}" xmlns:r="${rel}"${show === false ? ' show="0"' : ''}><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:sld>`))
    const slideRels = []
    if (notes !== undefined) {
      parts.set(`ppt/notesSlides/notes${name}.xml`, encode(`<p:notes xmlns:p="${pml}" xmlns:a="${dml}"><p:cSld><p:spTree>${notes}</p:spTree></p:cSld></p:notes>`))
      slideRels.push(`<Relationship Id="rId1" Type="${rel}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`, `<Relationship Id="rId2" Type="${rel}/notesSlide" Target="../notesSlides/notes${name}.xml"/>`)
    }
    chartParts.forEach((xml, n) => {
      parts.set(`ppt/charts/chart${++charts}.xml`, encode(xml))
      types.push(`<Override PartName="/ppt/charts/chart${charts}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`)
      slideRels.push(`<Relationship Id="rIdC${n + 1}" Type="${rel}/chart" Target="../charts/chart${charts}.xml"/>`)
    })
    if (slideRels.length) parts.set(`ppt/slides/_rels/${name}.xml.rels`, encode(`<Relationships xmlns="${pkg}">${slideRels.join('')}</Relationships>`))
  })
  parts.set('[Content_Types].xml', encode(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>${types.join('')}</Types>`))
  parts.set('ppt/presentation.xml', encode(`<p:presentation xmlns:p="${pml}" xmlns:r="${rel}"><p:sldMasterIdLst/><p:sldIdLst>${ids.join('')}</p:sldIdLst></p:presentation>`))
  parts.set('ppt/_rels/presentation.xml.rels', encode(`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/slideMaster" Target="slideMasters/slideMaster1.xml"/>${rels.join('')}</Relationships>`))
  return pack(parts)
}

// A text shape: `ph` is its placeholder type (none for a plain text box); each text is one paragraph.
export const shape = (ph, ...paragraphs) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr>${ph ? `<p:ph type="${ph}"/>` : ''}</p:nvPr></p:nvSpPr><p:txBody><a:bodyPr/>${paragraphs.map(t => `<a:p><a:r><a:rPr lang="en"/><a:t>${t}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp>`

// The frame that shows the n-th chart (from 1) of a slide.
export const chartFrame = n =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdC${n}"/></a:graphicData></a:graphic></p:graphicFrame>`

// The cached points of a c:strCache or c:numCache: `values` by position, null for a point that is not written.
const pts = values => `<c:ptCount val="${values.length}"/>${values.map((v, i) => v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`

// A c:ser: `name`, `cats` (strings) and `vals` (numbers or null), as PowerPoint writes them with a cache.
export const ser = (name, cats, vals) =>
  `<c:ser><c:idx val="0"/><c:order val="0"/>${name === undefined ? '' : `<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>${pts([name])}</c:strCache></c:strRef></c:tx>`}` +
  `<c:cat><c:strRef><c:f>Sheet1!$A$2</c:f><c:strCache>${pts(cats)}</c:strCache></c:strRef></c:cat>` +
  `<c:val><c:numRef><c:f>Sheet1!$B$2</c:f><c:numCache><c:formatCode>General</c:formatCode>${pts(vals)}</c:numCache></c:numRef></c:val></c:ser>`

// A chart part: an optional title and plots, each [element name, series XML...] such as ['c:barChart', ser(...)].
export const chart = (title, ...plots) =>
  `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="${dml}"><c:chart>` +
  (title === undefined ? '<c:autoTitleDeleted val="1"/>' : `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title>`) +
  `<c:plotArea>${plots.map(([tag, ...sers]) => `<${tag}>${sers.join('')}</${tag}>`).join('')}<c:catAx><c:title><c:tx><c:rich><a:p><a:r><a:t>Axis title</a:t></a:r></a:p></c:rich></c:tx></c:title></c:catAx></c:plotArea></c:chart></c:chartSpace>`

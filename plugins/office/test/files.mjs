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

// A DOCX whose body holds one paragraph per text.
export const docx = (...paragraphs) => docxBody(paragraphs.map(text => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`).join(''))

// A DOCX with this WordprocessingML as its body.
export function docxBody(body) {
  return pack(new Map([
    ['[Content_Types].xml', encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['word/document.xml', encode(`<w:document xmlns:w="${ns}"><w:body>${body}</w:body></w:document>`)],
  ]))
}

const pml = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const dml = 'http://schemas.openxmlformats.org/drawingml/2006/main'

// A PPTX from slides in presentation order: { file, show, shapes, notes }. `file` names the part
// (slide<n> by position when omitted), `show: false` hides the slide, `shapes` is the XML of its shape
// tree and `notes` the XML of its notes slide's shape tree. The slides are listed in presentation.xml in
// the order given, with relationship ids that do not follow that order.
export function pptx(slides) {
  const parts = new Map([
    ['[Content_Types].xml', encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>')],
  ])
  const ids = [], rels = []
  slides.forEach(({ file, show, shapes = '', notes }, i) => {
    const name = file ?? `slide${i + 1}`, id = `rId${slides.length - i + 10}`
    ids.push(`<p:sldId id="${256 + i}" r:id="${id}"/>`)
    rels.push(`<Relationship Id="${id}" Type="${rel}/slide" Target="slides/${name}.xml"/>`)
    parts.set(`ppt/slides/${name}.xml`, encode(`<p:sld xmlns:p="${pml}" xmlns:a="${dml}" xmlns:r="${rel}"${show === false ? ' show="0"' : ''}><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:sld>`))
    if (notes !== undefined) {
      parts.set(`ppt/notesSlides/notes${name}.xml`, encode(`<p:notes xmlns:p="${pml}" xmlns:a="${dml}"><p:cSld><p:spTree>${notes}</p:spTree></p:cSld></p:notes>`))
      parts.set(`ppt/slides/_rels/${name}.xml.rels`, encode(`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="${rel}/notesSlide" Target="../notesSlides/notes${name}.xml"/></Relationships>`))
    }
  })
  parts.set('ppt/presentation.xml', encode(`<p:presentation xmlns:p="${pml}" xmlns:r="${rel}"><p:sldMasterIdLst/><p:sldIdLst>${ids.join('')}</p:sldIdLst></p:presentation>`))
  parts.set('ppt/_rels/presentation.xml.rels', encode(`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/slideMaster" Target="slideMasters/slideMaster1.xml"/>${rels.join('')}</Relationships>`))
  return pack(parts)
}

// A text shape: `ph` is its placeholder type (none for a plain text box); each text is one paragraph.
export const shape = (ph, ...paragraphs) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr>${ph ? `<p:ph type="${ph}"/>` : ''}</p:nvPr></p:nvSpPr><p:txBody><a:bodyPr/>${paragraphs.map(t => `<a:p><a:r><a:rPr lang="en"/><a:t>${t}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp>`

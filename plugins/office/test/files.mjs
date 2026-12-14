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

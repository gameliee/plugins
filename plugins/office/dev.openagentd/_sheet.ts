import { decode, encode, escape, parse } from './_xml.ts'
import { pack, unpack } from './_archive.ts'

export type Cell = string | number | boolean | null | { formula: true }
// requireSheet: for an XLSX with several visible worksheets, refuse to guess; the caller must name one.
// onSheets: receives the workbook's worksheets in order (XLSX only); hidden is set only for hidden ones.
export type SheetName = { name: string, hidden?: true }
type Selection = { sheet?: string, start?: number, count?: number, requireSheet?: boolean, onSheets?: (sheets: SheetName[]) => void }

const maxRows = 5000
const maxCells = 100_000
const maxColumn = 16_384
const maxRow = 1_048_576
const maxBytes = 10 * 1024 * 1024

type Append = (number: number, row: Cell[]) => void

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const packageNs = 'http://schemas.openxmlformats.org/package/2006'
const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

// Cell styles in the stylesheet written by writeXlsx.
const HEADING = 1, WHOLE = 2, DECIMAL = 3

const stylesXml = `<styleSheet xmlns="${spreadsheet}">
  <fonts count="2"><font><sz val="11"/><color rgb="FF1F2A30"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>
  <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F2A30"/><bgColor indexed="64"/></patternFill></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`

function cellXml(value: Cell, row: number, column: number, heading = false): string {
  let ref = String(row)
  for (let i = column; i; i = Math.floor((i - 1) / 26)) ref = String.fromCharCode(65 + (i - 1) % 26) + ref
  const style = heading ? HEADING : typeof value === 'number' ? (Number.isInteger(value) ? WHOLE : DECIMAL) : 0
  const cell = `<c r="${ref}"${style ? ` s="${style}"` : ''}`
  if (value === null) return `${cell}/>`
  if (typeof value === 'boolean') return `${cell} t="b"><v>${Number(value)}</v></c>`
  if (typeof value === 'string' && value.length <= 32767) {
    // A leading = must remain text, and Excel reserves _xHHHH_ for escaped characters.
    const text = escape(value).replace(/_(?=x[\da-f]{4}_)/gi, '_x005F_')
    return `${cell} t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`
  }
  if (typeof value === 'number' && Number.isFinite(value) && Math.abs(value) < 1e15) {
    return `${cell}><v>${value}</v></c>`
  }
  throw Error(`Use plain text up to 32,767 characters or a number under 15 whole digits in ${ref}.`)
}

// Plain look applied to every new workbook: a dark heading row (when the first row is all text) that
// stays in view, thousands separators on numbers, and columns wide enough for their contents.
export function writeXlsx(rows: Cell[][]): Uint8Array {
  if (!Array.isArray(rows) || !rows.length || rows.length > maxRows) throw Error('Supply 1 to 5,000 rows.')
  const heading = Array.isArray(rows[0]) && rows[0].length > 0 && rows[0].every(value => value === null || typeof value === 'string')
    && rows[0].some(value => typeof value === 'string' && value.trim() !== '')
  const widths: number[] = []
  let count = 0, size = 0
  const data = rows.map((row, i) => {
    if (!Array.isArray(row) || row.length > maxColumn || (count += row.length) > maxCells) {
      throw Error('Use row arrays with at most 16,384 columns and 100,000 cells in total.')
    }
    const cells = row.map((value, j) => {
      const xml = cellXml(value, i + 1, j + 1, heading && i === 0)
      if ((size += xml.length) > maxBytes) throw Error('Split this spreadsheet into smaller files.')
      // Display width: the longest text line, or a number with its thousands separators.
      const digits = typeof value === 'number' ? String(Math.trunc(Math.abs(value))).length : 0
      const width = typeof value === 'number' ? String(value).length + Math.floor((digits - 1) / 3)
        : typeof value === 'string' ? Math.max(...value.split('\n').map(line => [...line].length)) : 0
      widths[j] = Math.max(widths[j] ?? 0, width)
      return xml
    })
    return `<row r="${i + 1}">${cells.join('')}</row>`
  })
  const relationship = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${office}/${type}" Target="${target}"/>`
  const rels = (...items: string[]) => `<Relationships xmlns="${packageNs}/relationships">${items.join('')}</Relationships>`
  const columns = widths.map((width, j) => `<col min="${j + 1}" max="${j + 1}" width="${Math.min(Math.max(width + 3, 9), 60)}" customWidth="1"/>`)
  const view = heading
    ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
    : ''
  return pack(new Map([
    ['[Content_Types].xml', encode(`<Types xmlns="${packageNs}/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/xl/workbook.xml" ContentType="${mime}.sheet.main+xml"/>
      <Override PartName="/xl/styles.xml" ContentType="${mime}.styles+xml"/>
      <Override PartName="/xl/worksheets/sheet1.xml" ContentType="${mime}.worksheet+xml"/></Types>`)],
    ['_rels/.rels', encode(rels(relationship('rId1', 'officeDocument', 'xl/workbook.xml')))],
    ['xl/_rels/workbook.xml.rels', encode(rels(relationship('rId1', 'worksheet', 'worksheets/sheet1.xml'), relationship('rId2', 'styles', 'styles.xml')))],
    ['xl/workbook.xml', encode(`<workbook xmlns="${spreadsheet}" xmlns:r="${office}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`)],
    ['xl/styles.xml', encode(stylesXml)],
    ['xl/worksheets/sheet1.xml', encode(`<worksheet xmlns="${spreadsheet}">${view}${columns.length ? `<cols>${columns.join('')}</cols>` : ''}<sheetData>${data.join('')}</sheetData></worksheet>`)],
  ]))
}

export function readRows(bytes: Uint8Array, format: 'xlsx' | 'csv', options: Selection = {}): Cell[][] {
  if (bytes.length > maxBytes) throw Error('Choose a file up to 10 MiB.')
  const { start = 1, count = maxRows, sheet } = options
  if (!Number.isInteger(start) || start < 1 || start > maxRow) throw Error('Choose a valid starting row, beginning at 1.')
  if (!Number.isInteger(count) || count < 1 || count > maxRows) throw Error('Choose between 1 and 5,000 rows.')
  const rows: Cell[][] = []
  let cells = 0, characters = 0
  const append: Append = (number, row) => {
    if (number < start) return
    // Empty rows are formatting left behind; they are neither counted nor, at the end, returned.
    const empty = isEmpty(row)
    if (number >= start + count && options.count === undefined && !empty) throw Error('More than 5,000 rows. Select a smaller range.')
    while (rows.length < Math.min(number - start, count)) rows.push([])
    if (rows.length === count) return
    for (const value of row) {
      const message = typeof value === 'object' && value ? errors.get(value) : undefined
      if (message) throw Error(message)
    }
    if (empty) { rows.push(Array.from(row, value => value ?? null)); return }
    cells += row.length
    if (cells > maxCells) throw Error('More than 100,000 cells. Select fewer rows.')
    for (const value of row) if (typeof value === 'string') characters += value.length
    if (characters > maxBytes) throw Error('Too much text. Select fewer rows.')
    rows.push(Array.from(row, value => value ?? null))
  }
  if (format === 'csv') {
    if (sheet !== undefined) throw Error('CSV files have no sheet names.')
    readCsv(decode(bytes).replace(/^\uFEFF/, ''), append)
  } else if (format === 'xlsx') readXlsx(bytes, sheet, options.requireSheet === true, append, options.onSheets)
  else throw Error('Unsupported spreadsheet format.')
  while (rows.length && isEmpty(rows[rows.length - 1])) rows.pop()
  return rows
}

const isEmpty = (row: Cell[]) => row.every(value => value == null || value === '')

function readCsv(text: string, append: Append) {
  if (text.includes('\0')) throw Error('Save this file as UTF-8 CSV.')
  // Excel in some locales (such as Vietnamese) separates fields with ; because , is the decimal mark.
  let quoted = false, semicolon = false, comma = false
  scan: for (const ch of text) {
    if (ch === '"') quoted = !quoted
    else if (quoted) continue
    else if (ch === ';') semicolon = true
    else if (ch === ',') comma = true
    else if (ch === '\n' || ch === '\r') break scan
  }
  const delimiter = semicolon && !comma ? ';' : ','
  const field = new RegExp(`(?:"((?:[^"]|"")*)"|([^${delimiter}"\\r\\n]*))(${delimiter}|\\r\\n?|\\n|$)`, 'y')
  let row: Cell[] = [], number = 1
  while (field.lastIndex < text.length || row.length) {
    const match = field.exec(text)
    if (!match) throw Error(`Check the quotes in CSV row ${number}.`)
    if (row.length === maxColumn) throw Error('Too many CSV columns.')
    row.push(match[1] === undefined ? match[2] : match[1].replace(/""/g, '"'))
    if (match[3] !== delimiter) {
      append(number++, row)
      row = []
    }
  }
}

const localName = (name: string) => name.slice(name.lastIndexOf(':') + 1)
const damaged = () => Error('This is not a readable XLSX workbook. Save a new copy from Excel and try again.')
const unescapeText = (text: string) => text.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)))

function part(parts: Map<string, Uint8Array>, name: string): string {
  const bytes = parts.get(name)
  if (!bytes) throw damaged()
  return decode(bytes)
}

function relationships(xml: string, base: string): Map<string, { type: string, path: string }> {
  const result = new Map<string, { type: string, path: string }>()
  parse(xml, {
    open(name, a) {
      if (localName(name) !== 'Relationship') return
      if (!a.Id || !a.Type || !a.Target || a.TargetMode === 'External' || result.has(a.Id)) throw damaged()
      const segments = a.Target.startsWith('/') ? [] : base.split('/')
      for (const segment of a.Target.split('/')) {
        if (segment === '..') segments.pop()
        else if (segment && segment !== '.') segments.push(segment)
      }
      result.set(a.Id, { type: a.Type, path: segments.join('/') })
    },
  })
  return result
}

function sharedStrings(xml: string): string[] {
  const strings: string[] = []
  let current = '', inItem = false, inText = false, skipped = 0
  parse(xml, {
    open(tag) {
      const name = localName(tag)
      if (name === 'si') { inItem = true; current = '' }
      else if (inItem && (name === 'rPh' || name === 'phoneticPr')) skipped++
      else if (inItem && name === 't' && !skipped) inText = true
    },
    text(value) { if (inText) current += value },
    close(tag) {
      const name = localName(tag)
      if (name === 'si') { strings.push(unescapeText(current)); inItem = false }
      else if (name === 'rPh' || name === 'phoneticPr') skipped--
      else if (name === 't') inText = false
    },
  })
  return strings
}

function number(text: string): number {
  const match = /^[+-]?(?:(\d+)\.?(\d*)|\.(\d+))(?:[eE][+-]?\d+)?$/.exec(text.trim())
  if (!match) throw Error('A spreadsheet number is not valid. Re-enter it as a plain number.')
  const value = Number(text)
  const digits = ((match[1] ?? '') + (match[2] ?? '') + (match[3] ?? '')).replace(/^0+|0+$/g, '')
  const tooPrecise = () => Error('A spreadsheet number is too large, too small or too precise to read exactly.')
  if (!Number.isFinite(value)) throw tooPrecise()
  // Rounding a calculated decimal to what Excel shows is safe; rounding to 15
  // significant digits when the whole-number part already has 16 would turn it
  // into another whole number, which could change a price or a code.
  if (Math.abs(value) >= 1e15) {
    throw Error('A spreadsheet number has more than 15 digits before the decimal point. Store long codes as text.')
  }
  if (digits.length > 17 || (digits && value === 0)) throw tooPrecise()
  // Excel shows 15 significant digits; it stores 17 for calculated values.
  return Number(value.toPrecision(15))
}

const builtinDates = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47])

function isDateFormat(code: string): boolean {
  if (/\[(h+|m+|s+)\]/i.test(code)) return false // elapsed time, not a calendar date
  const bare = code.replace(/"[^"]*"|\\.|\[[^\]]*\]|_.|\*./g, '')
  return /[dmyhs]/i.test(bare)
}

// Which cell style numbers (the s attribute) show a date or time.
function dateStyles(xml: string): Set<number> {
  const formats = new Map<number, string>()
  const styles = new Set<number>()
  let inXfs = false, index = 0
  parse(xml, {
    open(tag, a) {
      const name = localName(tag)
      if (name === 'numFmt') formats.set(Number(a.numFmtId), a.formatCode ?? '')
      else if (name === 'cellXfs') { inXfs = true; index = 0 }
      else if (name === 'xf' && inXfs) {
        const id = Number(a.numFmtId ?? 0)
        const code = formats.get(id)
        if (code === undefined ? builtinDates.has(id) : isDateFormat(code)) styles.add(index)
        index++
      }
    },
    close(tag) { if (localName(tag) === 'cellXfs') inXfs = false },
  })
  return styles
}

function isoDate(serial: number, is1904: boolean, ref: string): string {
  const bad = () => Error(`The date in cell ${ref} is not valid. Re-enter it in Excel.`)
  if (!(serial >= 0) || serial >= 2958466) throw bad()
  let days = Math.floor(serial)
  let seconds = Math.round((serial - days) * 86400)
  if (seconds === 86400) { days++; seconds = 0 }
  const time = new Date(seconds * 1000).toISOString().slice(11, 19)
  if (!is1904) {
    if (days === 60) throw bad() // Excel's 1900 leap-year bug: 29 February 1900 never existed
    if (days < 1) return time // a time of day with no date
  }
  // Excel counts 1900 as a leap year, so serials before 61 sit one day later.
  const epoch = is1904 ? Date.UTC(1904, 0, 1) : days < 60 ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30)
  const date = new Date(epoch + days * 86400000).toISOString().slice(0, 10)
  return seconds ? `${date}T${time}` : date
}

const columnName = (column: number) => {
  let name = ''
  for (let i = column; i; i = Math.floor((i - 1) / 26)) name = String.fromCharCode(65 + (i - 1) % 26) + name
  return name
}

function readXlsx(bytes: Uint8Array, sheet: string | undefined, requireSheet: boolean, append: Append, onSheets?: (sheets: SheetName[]) => void) {
  const parts = unpack(bytes)
  const rels = relationships(part(parts, 'xl/_rels/workbook.xml.rels'), 'xl')
  const sheets: { name: string, hidden: boolean, kind: 'worksheet' | 'chart' | 'other', path: string }[] = []
  let is1904 = false
  parse(part(parts, 'xl/workbook.xml'), {
    open(tag, a) {
      const name = localName(tag)
      if (name === 'workbookPr') is1904 = a.date1904 === '1' || a.date1904 === 'true'
      if (name !== 'sheet') return
      const id = a['r:id'] ?? Object.entries(a).find(([key]) => key.endsWith(':id'))?.[1]
      if (!a.name || !id) throw damaged()
      const target = rels.get(id)
      if (!target) throw damaged()
      const kind = target.type.endsWith('/worksheet') ? 'worksheet' : target.type.endsWith('/chartsheet') ? 'chart' : 'other'
      sheets.push({ name: a.name, hidden: a.state === 'hidden' || a.state === 'veryHidden', kind, path: target.path })
    },
  })
  // Chart sheets and other entries that are not tables are never chosen by default.
  const tables = sheets.filter(item => item.kind === 'worksheet')
  onSheets?.(tables.map(item => item.hidden ? { name: item.name, hidden: true } : { name: item.name }))
  const quoted = (items: typeof sheets) => items.map(item => `"${item.name}"${item.hidden ? ' (hidden)' : ''}`).join(', ')
  let chosen = tables.find(item => !item.hidden)
  if (sheet !== undefined) {
    chosen = sheets.find(item => item.name === sheet)
    if (!chosen) throw Error(`No sheet named "${sheet}" in this workbook. ${tables.length ? `Sheets with rows: ${quoted(tables)}.` : 'It has no worksheets.'}`)
    if (chosen.kind !== 'worksheet') {
      throw Error(`"${sheet}" is ${chosen.kind === 'chart' ? 'a chart' : 'not a worksheet'}, not a table. ${tables.length ? `Sheets with rows: ${quoted(tables)}.` : ''}`.trim())
    }
  } else if (!chosen) {
    throw Error(tables.length ? 'Every worksheet in this workbook is hidden. Name the sheet to read.' : 'This workbook has no worksheet with rows.')
  } else if (requireSheet) {
    const visible = tables.filter(item => !item.hidden)
    if (visible.length > 1) throw Error(`This workbook has several sheets: ${quoted(visible)}. Ask which one holds the approved prices, then name it in sheet.`)
  }
  const strings = [...rels.values()].find(rel => rel.type.endsWith('/sharedStrings'))
  const shared = strings && parts.has(strings.path) ? sharedStrings(part(parts, strings.path)) : []
  const styleRel = [...rels.values()].find(rel => rel.type.endsWith('/styles'))
  const dates = styleRel && parts.has(styleRel.path) ? dateStyles(part(parts, styleRel.path)) : new Set<number>()

  let rowNumber = 0, row: Cell[] = [], column = 0
  let type = '', style = -1, formula = false, value: string | undefined, text = '', hasText = false
  let inCell = false, inValue = false, inText = false, skipped = 0, rowOpen = false
  parse(part(parts, chosen.path), {
    open(tag, a) {
      const name = localName(tag)
      if (name === 'row') {
        const next = a.r === undefined ? rowNumber + 1 : /^[1-9]\d*$/.test(a.r) ? Number(a.r) : 0
        if (next <= rowNumber || next > maxRow) throw Error('Worksheet rows must be numbered in increasing order.')
        rowNumber = next; row = []; column = 0; rowOpen = true
      } else if (name === 'c' && rowOpen) {
        let next = column + 1
        if (a.r !== undefined) {
          const ref = /^([A-Z]{1,3})([1-9]\d*)$/.exec(a.r)
          if (!ref || Number(ref[2]) !== rowNumber) throw Error(`Worksheet cell ${a.r} is not in its row.`)
          next = [...ref[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0)
        }
        if (next <= column || next > maxColumn) throw Error('Worksheet cells must be in increasing column order, within column XFD.')
        column = next; type = a.t ?? 'n'; style = a.s === undefined ? -1 : Number(a.s)
        formula = false; value = undefined; text = ''; hasText = false; inCell = true
      } else if (!inCell) return
      else if (name === 'f') {
        if (a.t === 'array' || a.t === 'dataTable') throw Error('Array formulas are not supported. Replace them with plain values.')
        formula = true
      } else if (name === 'v') { inValue = true; value = '' }
      else if (name === 'rPh' || name === 'phoneticPr') skipped++
      else if (name === 't' && type === 'inlineStr' && !skipped) { inText = true; hasText = true }
    },
    text(chunk) {
      if (inValue) value += chunk
      else if (inText) text += chunk
    },
    close(tag) {
      const name = localName(tag)
      if (name === 'v') inValue = false
      else if (name === 't') inText = false
      else if (name === 'rPh' || name === 'phoneticPr') skipped--
      else if (name === 'c' && inCell) {
        inCell = false
        let cell: Cell
        const ref = columnName(column) + rowNumber
        if (formula || type === 'str') cell = { formula: true }
        else if (type === 'inlineStr') cell = hasText ? unescapeText(text) : null
        else if (value === undefined || (value === '' && type === 'n')) cell = null
        else if (type === 'n') {
          const n = number(value)
          cell = dates.has(style) ? isoDate(n, is1904, ref) : n
        } else if (type === 'b') {
          if (value !== '0' && value !== '1') throw Error('A spreadsheet yes/no cell is not valid.')
          cell = value === '1'
        } else if (type === 's') {
          if (!/^\d+$/.test(value) || Number(value) >= shared.length) throw Error('A spreadsheet text cell points to missing shared text.')
          cell = shared[Number(value)]
        } else if (type === 'e') cell = errorCell(ref, value)
        else throw Error('The worksheet has a cell type that is not supported. Save plain text or numbers.')
        row[column - 1] = cell
      } else if (name === 'row' && rowOpen) {
        rowOpen = false
        append(rowNumber, row)
      }
    },
  })
}

// An Excel error is only a problem when its row is selected, so reading is deferred to readRows.
const errors = new WeakMap<object, string>()
function errorCell(ref: string, value: string): Cell {
  const cell = { formula: true } as { formula: true }
  errors.set(cell, `Cell ${ref} has an Excel error (${value.trim()}). Fix it in Excel and try again.`)
  return cell
}

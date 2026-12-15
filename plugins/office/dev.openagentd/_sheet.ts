import { decodeCodePage, ENCODINGS, type Encoding } from './_codepage.ts'
import { decode, encode, escape, parse, parseSteps, STOP } from './_xml.ts'
import { packSteps, unpackSteps } from './_archive.ts'
import { parseFormula } from './_formula.ts'
import { listed, shown } from './_names.ts'
import { finish, SLICE, type Job } from './_job.ts'
import { calculate, type Formula, type Grid, type Value } from './_calc.ts'

// A formula cell holds the formula text without the leading = ('' when the file keeps it elsewhere, as for a
// shared formula) and, when the file stores one, the cached result.
export type Cell = string | number | boolean | null | { formula: string, value?: number | string | boolean }
// requireSheet: for an XLSX with several visible worksheets, refuse to guess; the caller must name one.
// onSheets: receives the workbook's worksheets in order (XLSX only); hidden is set only for hidden ones.
export type SheetName = { name: string, hidden?: true }
// each: receives every row from `start` on, as read, instead of collecting rows (so count and the limits on
// rows and cells do not apply, and none is returned); the file's own limit still does. A row may be sparse.
export type Selection = { sheet?: string, start?: number, count?: number, requireSheet?: boolean, encoding?: Encoding, onSheets?: (sheets: SheetName[]) => void, each?: Append }

const maxRows = 5000
const maxCells = 100_000
const maxColumn = 16_384
const maxRow = 1_048_576
const maxBytes = 10 * 1024 * 1024

export type Append = (number: number, row: Cell[]) => void

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const packageNs = 'http://schemas.openxmlformats.org/package/2006'
const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

// Cell styles in the stylesheet written by writeXlsx.
const HEADING = 1, WHOLE = 2, DECIMAL = 3, PERCENT = 4, DATE = 5, TEXT = 6, NUMBER = 7
// A percent cell uses the style with 0, 1 or 2 decimals, whichever its column needs (see percentDecimals).
const PERCENTS = [PERCENT, 8, 9]

const stylesXml = `<styleSheet xmlns="${spreadsheet}">
  <numFmts count="4"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/><numFmt numFmtId="165" formatCode="#,##0.00"/><numFmt numFmtId="166" formatCode="0.0%"/><numFmt numFmtId="167" formatCode="0.00%"/></numFmts>
  <fonts count="2"><font><sz val="11"/><color rgb="FF1F2A30"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>
  <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F2A30"/><bgColor indexed="64"/></patternFill></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="10"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`

export type Format = 'text' | 'number' | 'integer' | 'money' | 'percent' | 'date'
export type SheetInput = { name: string, rows: Cell[][], formats?: (Format | null)[] }
const formatNames = ['text', 'number', 'integer', 'money', 'percent', 'date']
const maxSheets = 20

const letters: string[] = []
const columnLetters = (column: number) => {
  let name = letters[column]
  if (name === undefined) {
    name = ''
    for (let i = column; i; i = Math.floor((i - 1) / 26)) name = String.fromCharCode(65 + (i - 1) % 26) + name
    letters[column] = name
  }
  return name
}
const at = (ref: string, sheet: string) => `${ref} on sheet "${sheet}"`

// Excel serial of an ISO date, or undefined when the text is not a real date from 1900-03-01 on.
function dateSerial(text: unknown): number | undefined {
  const match = typeof text === 'string' ? /^(\d{4})-(\d{2})-(\d{2})$/.exec(text) : null
  if (!match) return undefined
  const time = Date.UTC(+match[1], +match[2] - 1, +match[3])
  const date = new Date(time)
  if (date.toISOString().slice(0, 10) !== text || time < Date.UTC(1900, 2, 1)) return undefined
  return Math.round((time - Date.UTC(1899, 11, 30)) / 86400000)
}

function checkSheetName(name: unknown): string {
  if (typeof name !== 'string' || !name.trim() || name.length > 31 || /[[\]:*?/\\\x00-\x1f]/.test(name) || name.startsWith("'") || name.endsWith("'")) {
    throw Error('A sheet name must be 1 to 31 characters, not blank, with none of [ ] : * ? / \\ and no apostrophe at its start or end.')
  }
  return name
}

// A written cell: its XML (for a formula, a function of the calculated result, which may be missing; for a
// percent cell, also of the decimals its column shows), the length of the XML without a result, its width in
// characters, and what _calc.ts sees in it: the value, null for an empty cell, or the formula.
type Written = { xml: string | ((result: Value | undefined, decimals: number) => string), size: number, width: number, calc: Value | null | Formula }

// The decimals (0, 1 or 2) that show a fraction as a percent: 0.07 needs none, 0.025 one, 0.1275 two, and
// anything finer is shown with two. The tolerance absorbs float noise (0.07 * 100 is 7.000000000000001).
const percentDecimals = (fraction: number) => {
  const percent = fraction * 100
  for (let decimals = 0; decimals < 2; decimals++) {
    const scaled = percent * 10 ** decimals
    if (Math.abs(scaled - Math.round(scaled)) < 1e-7 * Math.max(1, Math.abs(scaled))) return decimals
  }
  return 2
}

// The number of characters in a line of text (a character outside the BMP counts once).
const characters = (line: string) => /[\ud800-\udfff]/.test(line) ? [...line].length : line.length

// One cell. `format` is the column's format, `sheet` the name of its sheet.
function cellXml(value: Cell, ref: string, sheet: string, format: Format | null, heading: boolean, sheets: string[]): Written {
  if (heading) format = null
  const open = (style: number) => `<c r="${ref}"${style ? ` s="${style}"` : ''}`
  const plain = (xml: string, width: number, calc: Value | null): Written => ({ xml, size: xml.length, width, calc })
  if (value === null) return plain(`${open(heading ? HEADING : 0)}/>`, 0, null)
  if (typeof value === 'object') {
    if (Array.isArray(value) || typeof value.formula !== 'string' || Object.keys(value).some(key => key !== 'formula' && key !== 'value')) {
      throw Error(`Cell ${at(ref, sheet)} must be text, a number, true or false, empty, or {"formula": "..."}.`)
    }
    let parsed: ReturnType<typeof parseFormula>
    try { parsed = parseFormula(value.formula, sheets) } catch (error) {
      throw Error(`Cell ${at(ref, sheet)} has a formula that is not allowed: ${(error as Error).message}. Use only numbers, cell references, + - * / ^ & comparisons, and SUM, SUMIF, SUMIFS, COUNT, COUNTA, COUNTIF, COUNTIFS, AVERAGE, AVERAGEIF, MIN, MAX, ROUND, ROUNDUP, ROUNDDOWN, ABS, IF, IFERROR, AND, OR, NOT.`)
    }
    const fixed = { number: NUMBER, integer: WHOLE, money: WHOLE, date: DATE }[format as string] ?? 0
    const f = `<f>${escape(parsed.text)}</f>`
    const xml = (result: Value | undefined, decimals: number) => {
      const style = format === 'percent' ? PERCENTS[decimals] : fixed
      return typeof result === 'number' ? `${open(style)}>${f}<v>${result}</v></c>`
        : typeof result === 'boolean' ? `${open(style)} t="b">${f}<v>${Number(result)}</v></c>`
        : typeof result === 'string' ? `${open(style)} t="str">${f}<v>${escape(result)}</v></c>`
        : `${open(style)}>${f}</c>`
    }
    return { xml, size: xml(undefined, 0).length, width: 12, calc: { ast: parsed.ast } }
  }
  if (typeof value === 'boolean') return plain(`${open(0)} t="b"><v>${Number(value)}</v></c>`, 5, value)
  if (format === 'date') {
    const serial = dateSerial(value)
    if (serial === undefined) throw Error(`Cell ${at(ref, sheet)} is in a date column, so write it as a real date, YYYY-MM-DD, from 1900-03-01 to 9999-12-31.`)
    return plain(`${open(DATE)}><v>${serial}</v></c>`, 10, serial)
  }
  if (typeof value === 'number' && Number.isFinite(value) && Math.abs(value) < 1e15) {
    if (format === 'text') value = String(value)
    else {
      if ((format === 'integer' || format === 'money') && !Number.isInteger(value)) {
        throw Error(`Cell ${at(ref, sheet)} is ${value}, but ${format} columns show whole numbers. Round it, or use the number format.`)
      }
      const style = format === 'integer' || format === 'money' ? WHOLE
        : Number.isInteger(value) ? WHOLE : format === 'number' ? NUMBER : DECIMAL
      // Width: the digits, a thousands separator for each group of three, and any sign or decimals.
      const digits = String(Math.trunc(Math.abs(value))).length
      const width = String(value).length + Math.floor((digits - 1) / 3)
      if (format === 'percent') {
        const xml = (_: Value | undefined, decimals: number) => `${open(PERCENTS[decimals])}><v>${value}</v></c>`
        return { xml, size: xml(undefined, 0).length, width, calc: value }
      }
      return plain(`${open(style)}><v>${value}</v></c>`, width, value)
    }
  }
  if (typeof value === 'string' && value.length <= 32767) {
    // A leading = must remain text, and Excel reserves _xHHHH_ for escaped characters.
    const escaped = escape(value)
    const text = escaped.includes('_') ? escaped.replace(/_(?=x[\da-f]{4}_)/gi, '_x005F_') : escaped
    const width = value.includes('\n') ? Math.max(...value.split('\n').map(characters)) : characters(value)
    return plain(`${open(heading ? HEADING : format === 'text' ? TEXT : 0)} t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`, width, value)
  }
  throw Error(`Use plain text up to 32,767 characters or a number under 15 whole digits in cell ${at(ref, sheet)}.`)
}

// Plain look applied to every new workbook: per sheet, a dark heading row (when the first row is all text)
// that stays in view, number formats, and columns wide enough for their contents. Each formula is stored with
// its calculated result when that can be known exactly (see _calc.ts), and the workbook asks Excel to calculate
// them again when it opens.
export const writeXlsx = (sheets: SheetInput[]): Uint8Array => finish(writeXlsxSteps(sheets))

// The same, as a job that yields every few thousand cells and between the parts of the file (see _job.ts).
export function* writeXlsxSteps(sheets: SheetInput[]): Job<Uint8Array> {
  if (!Array.isArray(sheets) || !sheets.length || sheets.length > maxSheets) throw Error('Supply 1 to 20 sheets.')
  const names = sheets.map(sheet => checkSheetName(sheet?.name))
  const unique = new Set(names.map(name => name.toLowerCase()))
  if (unique.size !== names.length) throw Error('Sheet names must be unique, ignoring capitals.')
  let count = 0, size = 0, total = 0, formulas = false, pending = 0
  const grids: Grid[] = []
  const layouts: { view: string, filter: string, cols: string[], data: { number: number, cells: Written[] }[], formats?: (Format | null)[] }[] = []
  for (const { name, rows, formats } of sheets) {
    if (!Array.isArray(rows) || !rows.length) throw Error(`Sheet "${name}" needs rows: a list with at least one row.`)
    if ((total += rows.length) > maxRows) throw Error('Supply at most 5,000 rows in total.')
    const columns = Math.max(...rows.map(row => Array.isArray(row) ? row.length : 0))
    if (formats !== undefined && (!Array.isArray(formats) || formats.length > columns || formats.some(f => f !== null && !formatNames.includes(f as string)))) {
      throw Error(`The formats of sheet "${name}" must be a list with one entry per column (${columns}), each one of ${formatNames.join(', ')} or null.`)
    }
    const heading = Array.isArray(rows[0]) && rows[0].length > 0 && rows[0].every(value => value === null || typeof value === 'string')
      && rows[0].some(value => typeof value === 'string' && value.trim() !== '')
    const widths: number[] = []
    const grid: Grid = []
    grids.push(grid)
    const data: { number: number, cells: Written[] }[] = []
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i]
      if (!Array.isArray(row) || row.length > maxColumn || (count += row.length) > maxCells) {
        throw Error('Use row arrays with at most 16,384 columns and 100,000 cells in total.')
      }
      const calcs: Grid[number] = []
      const cells = row.map((value, j) => {
        const ref = columnLetters(j + 1) + (i + 1)
        const written = cellXml(value, ref, name, formats?.[j] ?? null, heading && i === 0, names)
        const { width, calc } = written
        if ((size += written.size) > maxBytes) throw Error('Split this spreadsheet into smaller files.')
        if (typeof value === 'object' && value) formulas = true
        widths[j] = Math.max(widths[j] ?? 0, width)
        calcs[j] = calc
        return written
      })
      grid.push(calcs)
      data.push({ number: i + 1, cells })
      if ((pending += row.length) >= SLICE) { pending = 0; yield }
    }
    const cols = widths.map((width, j) => `<col min="${j + 1}" max="${j + 1}" width="${Math.min(Math.max(width + 3, 9), 60)}" customWidth="1"/>`)
    const view = heading
      ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
      : ''
    layouts.push({ view, filter: heading && rows.length > 1 ? `A1:${columnLetters(columns)}${rows.length}` : '', cols, data, formats })
  }
  yield
  const results = calculate(names.map((name, i) => ({ name, rows: grids[i] })))
  // The decimals of each percent column: the most any of its numbers needs, a formula counting by its result.
  const decimals = grids.map((grid, i) => {
    const needed: number[] = []
    for (const row of grid) {
      row.forEach((calc, j) => {
        if (layouts[i].formats?.[j] !== 'percent') return
        const value = typeof calc === 'object' && calc !== null ? results.get(calc as Formula) : calc
        if (typeof value === 'number') needed[j] = Math.max(needed[j] ?? 0, percentDecimals(value))
      })
    }
    return needed
  })
  yield
  const parts = new Map<string, Uint8Array>()
  const relationship = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${office}/${type}" Target="${target}"/>`
  const rels = (...items: string[]) => `<Relationships xmlns="${packageNs}/relationships">${items.join('')}</Relationships>`
  const n = sheets.length
  const each = (make: (i: number) => string) => Array.from({ length: n }, (_, i) => make(i + 1)).join('')
  parts.set('[Content_Types].xml', encode(`<Types xmlns="${packageNs}/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/xl/workbook.xml" ContentType="${mime}.sheet.main+xml"/>
      <Override PartName="/xl/styles.xml" ContentType="${mime}.styles+xml"/>${each(i => `
      <Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="${mime}.worksheet+xml"/>`)}</Types>`))
  parts.set('_rels/.rels', encode(rels(relationship('rId1', 'officeDocument', 'xl/workbook.xml'))))
  parts.set('xl/_rels/workbook.xml.rels', encode(rels(...Array.from({ length: n }, (_, i) => relationship(`rId${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`)), relationship(`rId${n + 1}`, 'styles', 'styles.xml'))))
  // Excel keeps a hidden _FilterDatabase name beside each autoFilter.
  const absolute = (ref: string) => ref.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')
  const filtered = layouts.flatMap(({ filter }, i) => filter ? [`<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${escape(`'${names[i].replace(/'/g, "''")}'!${absolute(filter)}`)}</definedName>`] : [])
  const definedNames = filtered.length ? `<definedNames>${filtered.join('')}</definedNames>` : ''
  parts.set('xl/workbook.xml', encode(`<workbook xmlns="${spreadsheet}" xmlns:r="${office}"><sheets>${each(i => `<sheet name="${escape(names[i - 1])}" sheetId="${i}" r:id="rId${i}"/>`)}</sheets>${definedNames}${formulas ? '<calcPr fullCalcOnLoad="1"/>' : ''}</workbook>`))
  parts.set('xl/styles.xml', encode(stylesXml))
  for (let i = 0; i < layouts.length; i++) {
    const { view, filter, cols, data } = layouts[i]
    const rows: string[] = []
    for (const { number, cells } of data) {
      rows.push(`<row r="${number}">${cells.map(({ xml, calc }, j) => typeof xml === 'string' ? xml : xml(results.get(calc as Formula), decimals[i][j] ?? 0)).join('')}</row>`)
      if ((pending += cells.length) >= SLICE) { pending = 0; yield }
    }
    const xml = `<worksheet xmlns="${spreadsheet}">${view}${cols.length ? `<cols>${cols.join('')}</cols>` : ''}<sheetData>${rows.join('')}</sheetData>${filter ? `<autoFilter ref="${filter}"/>` : ''}</worksheet>`
    yield
    parts.set(`xl/worksheets/sheet${i + 1}.xml`, encode(xml))
    yield
  }
  return yield* packSteps(parts)
}

export const readRows = (bytes: Uint8Array, format: 'xlsx' | 'csv', options: Selection = {}): Cell[][] => finish(readRowsSteps(bytes, format, options))

// The same, as a job that yields while it expands and reads a workbook (see _job.ts).
export function* readRowsSteps(bytes: Uint8Array, format: 'xlsx' | 'csv', options: Selection = {}): Job<Cell[][]> {
  if (bytes.length > maxBytes) throw Error('Choose a file up to 10 MiB.')
  const { start = 1, count = maxRows, sheet, encoding, each } = options
  if (encoding !== undefined && !ENCODINGS.includes(encoding)) throw Error('Choose encoding "utf-8", "windows-1252" or "windows-1258".')
  if (encoding !== undefined && format !== 'csv') throw Error('The encoding option applies to .csv files only.')
  if (!Number.isInteger(start) || start < 1 || start > maxRow) throw Error('Choose a valid starting row, beginning at 1.')
  if (!Number.isInteger(count) || count < 1 || count > maxRows) throw Error('Choose between 1 and 5,000 rows.')
  const rows: Cell[][] = []
  let cells = 0, characters = 0
  const collect: Append = (number, row) => {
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
  const append: Append = each ? (number, row) => { if (number >= start) each(number, row) } : collect
  if (format === 'csv') {
    if (sheet !== undefined) throw Error('CSV files have no sheet names.')
    yield* readCsv(decodeCsv(bytes, encoding), append)
  } else if (format === 'xlsx') yield* readXlsxSteps(bytes, sheet, options.requireSheet === true, append, options.onSheets, start, options.count === undefined ? Infinity : start + count)
  else throw Error('Unsupported spreadsheet format.')
  while (rows.length && isEmpty(rows[rows.length - 1])) rows.pop()
  return rows
}

// Without an encoding (the price list of a quotation) the text must be UTF-8, with the plain refusal of decode.
function decodeCsv(bytes: Uint8Array, encoding?: Encoding): string {
  if (encoding === undefined) return decode(bytes).replace(/^\uFEFF/, '')
  if (encoding !== 'utf-8') return decodeCodePage(bytes, encoding)
  try {
    return decode(bytes).replace(/^\uFEFF/, '')
  } catch {
    throw Error('This file is not UTF-8. A CSV saved by Excel on Windows is often in a Windows code page: read it again with encoding "windows-1258" for Vietnamese or "windows-1252" for Western European languages, and check that accented letters look right.')
  }
}

const isEmpty = (row: Cell[]) => row.every(value => value == null || value === '')

// Excel's own limit for the text of a cell.
const maxCell = 32767
const cellTooLarge = () => Error(`A cell in this CSV is larger than ${maxCell.toLocaleString('en-US')} characters, the most a spreadsheet cell holds. Check that a quote is not missing, or split the text.`)

function* readCsv(text: string, append: Append): Job<void> {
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
  // A quoted field is read with indexOf, not a regular expression: a long one would overflow the regex stack.
  const plain = new RegExp(`[^${delimiter}"\\r\\n]*`, 'y')
  let row: Cell[] = [], number = 1, at = 0
  let fields = 0
  while (at < text.length || row.length) {
    let value: string
    if (text[at] === '"') {
      value = ''
      for (let from = at + 1; ; from = at + 1) {
        at = text.indexOf('"', from)
        if (at < 0) throw Error(`Check the quotes in CSV row ${number}.`)
        value += text.slice(from, at)
        if (value.length > maxCell) throw cellTooLarge()
        if (text[at + 1] !== '"') break
        value += '"'
        at++
      }
      at++
    } else {
      plain.lastIndex = at
      value = plain.exec(text)![0]
      at = plain.lastIndex
      if (value.length > maxCell) throw cellTooLarge()
    }
    let last = true
    if (at < text.length) {
      const ch = text[at]
      if (ch === delimiter) last = false
      else if (ch !== '\r' && ch !== '\n') throw Error(`Check the quotes in CSV row ${number}.`)
      at += ch === '\r' && text[at + 1] === '\n' ? 2 : 1
    }
    if (row.length === maxColumn) throw Error('Too many CSV columns.')
    row.push(value)
    if (++fields % SLICE === 0) yield
    if (last) {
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

function* sharedStrings(xml: string): Job<string[]> {
  const strings: string[] = []
  let current = '', inItem = false, inText = false, skipped = 0
  yield* parseSteps(xml, {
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
  // The longest number Excel stores is far shorter; the cap also keeps the pattern from running long on a hostile cell.
  const trimmed = text.trim()
  const match = trimmed.length <= 64 ? /^[+-]?(\d*)\.?(\d*)(?:[eE][+-]?\d+)?$/.exec(trimmed) : null
  if (!match || !/\d/.test(match[1] + match[2])) throw Error('A spreadsheet number is not valid. Re-enter it as a plain number.')
  const value = Number(text)
  const digits = (match[1] + match[2]).replace(/^0+|0+$/g, '')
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
  if (code.length > 255) return false // Excel allows no more; not a date format
  if (/\[(h+|m+|s+)\]/i.test(code)) return false // elapsed time, not a calendar date
  const bare = code.replace(/"[^"]*"|\\.|\[[^\]\[]*\]|_.|\*./g, '')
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

const columnName = columnLetters

const attribute = String.raw`\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*')`
const sheetDataTag = new RegExp(String.raw`<([\w.-]+:)?sheetData(?:${attribute})*\s*(/?)>`)
const rowStart = /<(?:[\w.-]+:)?row(?=[\s>/])/g
const rowTag = new RegExp(String.raw`<(?:[\w.-]+:)?row((?:${attribute})*)\s*/?>`, 'y')
const attributes = new RegExp(String.raw`\s+([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')`, 'g')

// The worksheet XML without the rows before the first one numbered `start` or more, and the number of the row
// just before it, so that parsing does not begin at the top of a sheet of thousands of rows. The part before
// the rows (the root element with its namespaces) stays. It numbers the rows as the parser does, and gives up
// (the whole XML, row 0) for any XML it is not sure of: a comment, CDATA, an unusual tag or a bad row number,
// which the parser then answers as before.
function skipRows(xml: string, start: number): { xml: string, before: number } {
  const whole = { xml, before: 0 }
  if (start === 1 || xml.includes('<![CDATA[') || xml.includes('<!--') || xml.indexOf('<?', 2) >= 0) return whole
  const data = sheetDataTag.exec(xml)
  if (!data || data[2]) return whole
  const head = data.index + data[0].length
  const close = xml.indexOf(`</${data[1] ?? ''}sheetData>`, head)
  if (close < 0) return whole
  let before = 0
  rowStart.lastIndex = head
  for (let found = rowStart.exec(xml); found && found.index < close; found = rowStart.exec(xml)) {
    rowTag.lastIndex = found.index
    const tag = rowTag.exec(xml)
    if (!tag) return whole
    let r: string | undefined
    for (const [, name, double, single] of tag[1].matchAll(attributes)) if (name === 'r') r = double ?? single
    const next = r === undefined ? before + 1 : /^[1-9]\d*$/.test(r) ? Number(r) : 0
    if (next <= before || next > maxRow) return whole
    if (next >= start) return { xml: xml.slice(0, head) + xml.slice(found.index), before }
    before = next
  }
  // No row is wanted: only the end of the sheet data is left to parse.
  return { xml: xml.slice(0, head) + xml.slice(close), before }
}

// The rows from `start` up to, not including, `end` are wanted.
function* readXlsxSteps(bytes: Uint8Array, sheet: string | undefined, requireSheet: boolean, append: Append, onSheets: ((sheets: SheetName[]) => void) | undefined, start: number, end: number): Job<void> {
  const parts = yield* unpackSteps(bytes)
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
  const quoted = (items: typeof sheets) => listed(items.map(item => `"${shown(item.name)}"${item.hidden ? ' (hidden)' : ''}`), text => text)
  let chosen = tables.find(item => !item.hidden)
  if (sheet !== undefined) {
    chosen = sheets.find(item => item.name === sheet)
    if (!chosen) throw Error(`No sheet named "${shown(sheet)}" in this workbook. ${tables.length ? `Sheets with rows: ${quoted(tables)}.` : 'It has no worksheets.'}`)
    if (chosen.kind !== 'worksheet') {
      throw Error(`"${shown(sheet)}" is ${chosen.kind === 'chart' ? 'a chart' : 'not a worksheet'}, not a table. ${tables.length ? `Sheets with rows: ${quoted(tables)}.` : ''}`.trim())
    }
  } else if (!chosen) {
    throw Error(tables.length ? 'Every worksheet in this workbook is hidden. Name the sheet to read.' : 'This workbook has no worksheet with rows.')
  } else if (requireSheet) {
    const visible = tables.filter(item => !item.hidden)
    if (visible.length > 1) throw Error(`This workbook has several sheets: ${quoted(visible)}. Ask which one holds the approved prices, then name it in sheet.`)
  }
  const strings = [...rels.values()].find(rel => rel.type.endsWith('/sharedStrings'))
  const shared = strings && parts.has(strings.path) ? yield* sharedStrings(part(parts, strings.path)) : []
  const styleRel = [...rels.values()].find(rel => rel.type.endsWith('/styles'))
  const dates = styleRel && parts.has(styleRel.path) ? dateStyles(part(parts, styleRel.path)) : new Set<number>()

  let rowNumber = 0, row: Cell[] = [], column = 0
  let type = '', style = -1, formula: string | undefined, value: string | undefined, text = '', hasText = false
  let inCell = false, inFormula = false, inValue = false, inText = false, skipped = 0, rowOpen = false
  // The value stored in the current cell, as plain data.
  const plain = (ref: string): Cell => {
    if (type === 'inlineStr') return hasText ? unescapeText(text) : null
    if (value === undefined || (value === '' && type === 'n')) return null
    if (type === 'n') {
      const n = number(value)
      return dates.has(style) ? isoDate(n, is1904, ref) : n
    }
    if (type === 'b') {
      if (value !== '0' && value !== '1') throw Error('A spreadsheet yes/no cell is not valid.')
      return value === '1'
    }
    if (type === 's') {
      if (!/^\d+$/.test(value) || Number(value) >= shared.length) throw Error('A spreadsheet text cell points to missing shared text.')
      return shared[Number(value)]
    }
    throw Error('The worksheet has a cell type that is not supported. Save plain text or numbers.')
  }
  yield
  const from = skipRows(part(parts, chosen.path), start)
  rowNumber = from.before
  yield* parseSteps(from.xml, {
    open(tag, a) {
      const name = localName(tag)
      if (name === 'row') {
        const next = a.r === undefined ? rowNumber + 1 : /^[1-9]\d*$/.test(a.r) ? Number(a.r) : 0
        if (next <= rowNumber || next > maxRow) throw Error('Worksheet rows must be numbered in increasing order.')
        // Nothing from here on is returned (without `count`, a later row with data is an error, so that read goes on).
        if (next >= end) throw STOP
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
        formula = undefined; value = undefined; text = ''; hasText = false; inCell = true
      } else if (!inCell) return
      else if (name === 'f') {
        if (a.t === 'array' || a.t === 'dataTable') throw Error('Array formulas are not supported. Replace them with plain values.')
        formula = ''; inFormula = true
      } else if (name === 'v') { inValue = true; value = '' }
      else if (name === 'rPh' || name === 'phoneticPr') skipped++
      else if (name === 't' && type === 'inlineStr' && !skipped) { inText = true; hasText = true }
    },
    text(chunk) {
      if (inFormula) formula += chunk
      else if (inValue) value += chunk
      else if (inText) text += chunk
    },
    close(tag) {
      const name = localName(tag)
      if (name === 'v') inValue = false
      else if (name === 'f') inFormula = false
      else if (name === 't') inText = false
      else if (name === 'rPh' || name === 'phoneticPr') skipped--
      else if (name === 'c' && inCell) {
        inCell = false
        let cell: Cell
        const ref = columnName(column) + rowNumber
        if (type === 'e' && value !== undefined) cell = errorCell(ref, value, formula)
        else if (formula === undefined && type !== 'str') cell = plain(ref)
        else {
          cell = { formula: formula ?? '' }
          // A cached result that cannot be read exactly is left out; the formula is what matters.
          try {
            const cached = type === 'str' ? (value === undefined ? undefined : unescapeText(value)) : plain(ref)
            if (cached !== null && cached !== undefined) cell.value = cached as string | number | boolean
          } catch { /* no cached value */ }
        }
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
function errorCell(ref: string, value: string, formula = ''): Cell {
  const cell = { formula }
  errors.set(cell, `Cell ${ref} has an Excel error (${value.trim()}). Fix it in Excel and try again.`)
  return cell
}

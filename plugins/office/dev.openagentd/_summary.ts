import type { Encoding } from './_codepage.ts'
import type { Job } from './_job.ts'
import { readRowsSteps, type Cell } from './_sheet.ts'

// Totals, counts and groups over every row of a sheet, read as a stream so that no row is kept.

export const CONDITION_OPS = ['=', '<>', '>', '>=', '<', '<=', 'contains', 'empty', 'not_empty']
export const VALUE_OPS = ['count', 'count_distinct', 'sum', 'average', 'min', 'max']
const maxGroups = 5000
const maxDistinct = 100_000
const maxRow = 1_048_576

export type Condition = { column: string, op: string, value?: string | number }
export type Measure = { column?: string, op: string }
export type SummarySpec = { headerRow?: number, where?: Condition[], groupBy?: string[], values: Measure[] }
export type Summary = {
  header_row: number, rows_read: number, rows_matched: number,
  groups: { key: (string | number | boolean | null)[], values: (number | string | null)[] }[],
  skipped?: number[], truncated?: true,
}

// A cell as plain data: a formula cell is its stored result, which is undefined when the file has none.
type Plain = string | number | boolean | null | undefined
const plain = (cell: Cell | undefined): Plain => typeof cell === 'object' && cell ? cell.value : cell ?? null
const blank = (value: Plain) => value === null || (typeof value === 'string' && value.trim() === '')
const clean = (value: Plain) => value == null ? '' : String(value).normalize('NFC').trim()
const lower = (value: Plain) => clean(value).toLowerCase()

// A number cell, or text that is a plain number (no thousands separators, no exponent, under 15 digits).
const plainNumber = /^[+-]?(?:\d+\.?\d*|\.\d+)$/
function numeric(value: Plain): number | undefined {
  const n = typeof value === 'number' ? value : typeof value === 'string' && plainNumber.test(value.trim()) ? Number(value) : undefined
  return n !== undefined && Math.abs(n) < 1e15 ? n : undefined
}

// A date as read_rows returns it: YYYY-MM-DD, or YYYY-MM-DDThh:mm:ss. Such text orders correctly as text.
const isoDate = /^\d{4}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\d|3[01])(?:T(?:[01]\d|2[0-3]):[0-5]\d:[0-5]\d)?$/
const isDate = (value: Plain): value is string => typeof value === 'string' && isoDate.test(value)

// How a cell compares with the wanted value: negative, 0 or positive, or undefined when they cannot be compared.
// Numbers compare as numbers when either side is a number cell or value, and, for < > <= >=, when both are plain
// number text (as in a CSV); everything else compares as text, which orders YYYY-MM-DD dates correctly.
function compare(cell: Plain, wanted: string | number, ordering: boolean): number | undefined {
  const a = numeric(cell), b = numeric(wanted)
  const real = typeof cell === 'number' || typeof wanted === 'number'
  if (a !== undefined && b !== undefined && (real || ordering)) return a - b
  if (real) return undefined
  const x = lower(cell), y = lower(wanted)
  return x < y ? -1 : x > y ? 1 : 0
}

function predicate({ op, value }: Condition): (cell: Plain) => boolean {
  if (op === 'empty') return blank
  if (op === 'not_empty') return cell => !blank(cell)
  if (op === 'contains') { const part = lower(value); return cell => lower(cell).includes(part) }
  const ordering = op !== '=' && op !== '<>'
  const test: (diff: number) => boolean = { '=': (d: number) => d === 0, '<>': (d: number) => d !== 0, '>': (d: number) => d > 0, '>=': (d: number) => d >= 0, '<': (d: number) => d < 0, '<=': (d: number) => d <= 0 }[op]!
  return cell => {
    if (ordering && blank(cell)) return false
    const diff = compare(cell, value!, ordering)
    return diff === undefined ? op === '<>' : test(diff)
  }
}

// Validates the arguments before any file is read.
export function checkSummary(spec: SummarySpec): void {
  const list = (name: string, items: unknown, min: number, max: number) => {
    if (items === undefined && min === 0) return []
    if (!Array.isArray(items) || items.length < min || items.length > max) throw Error(`${name} must be a list of ${min} to ${max} items.`)
    return items
  }
  const { headerRow = 1 } = spec
  if (!Number.isInteger(headerRow) || headerRow < 1 || headerRow > maxRow) throw Error('header_row must be a whole number from 1: the row that holds the headings.')
  const name = (value: unknown, what: string) => {
    if (typeof value !== 'string' || !value.trim()) throw Error(`${what} needs a column: the heading text.`)
  }
  list('where', spec.where, 0, 10).forEach((item: Condition, i) => {
    name(item?.column, `where ${i + 1}`)
    if (!CONDITION_OPS.includes(item.op)) throw Error(`where ${i + 1}: op must be one of ${CONDITION_OPS.join(', ')}.`)
    const needsValue = item.op !== 'empty' && item.op !== 'not_empty'
    if (needsValue && typeof item.value !== 'string' && !(typeof item.value === 'number' && Number.isFinite(item.value))) throw Error(`where ${i + 1}: op ${item.op} needs a value, text or a number.`)
  })
  list('group_by', spec.groupBy, 0, 3).forEach((column, i) => name(column, `group_by ${i + 1}`))
  list('values', spec.values, 1, 10).forEach((item: Measure, i) => {
    if (!VALUE_OPS.includes(item?.op)) throw Error(`values ${i + 1}: op must be count, count_distinct, sum, average, min or max.`)
    if (item.column !== undefined) name(item.column, `values ${i + 1}`)
    else if (item.op !== 'count') throw Error(`values ${i + 1}: op ${item.op} needs a column.`)
  })
}

// The Neumaier sum keeps the error of each addition, so whole numbers add exactly and decimals without drift.
type Total = { n: number, sum: number, error: number, min: number, max: number, first?: string, last?: string, seen?: Set<Plain> }
const total = (): Total => ({ n: 0, sum: 0, error: 0, min: Infinity, max: -Infinity })
// What a measure met over all matched rows: numbers, dates and other non-empty cells. min and max compare dates
// only when there are no numbers and no other cells.
type Kinds = { numbers: number, dates: number, other: number }
// A result shown to the 15 significant digits that Excel keeps, so that 0.1 + 0.2 is 0.3.
const tidy = (value: number) => Number.isInteger(value) ? value : Number(value.toPrecision(15))

const headingList = (headings: string[]) => headings.filter(Boolean).slice(0, 60).map(h => `"${h}"`).join(', ') + (headings.length > 60 ? ', ...' : '')

export function* summarizeSteps(bytes: Uint8Array, format: 'xlsx' | 'csv', spec: SummarySpec, options: { sheet?: string, encoding?: Encoding } = {}): Job<Summary> {
  checkSummary(spec)
  const { headerRow = 1, where = [], groupBy = [], values: measures } = spec
  let headings: string[] | undefined
  let tests: ((row: Cell[]) => boolean)[] = [], keys: number[] = [], columns: (number | undefined)[] = []
  let rowsRead = 0, rowsMatched = 0, truncated = false
  const kinds: Kinds[] = measures.map(() => ({ numbers: 0, dates: 0, other: 0 }))
  let distinct = 0
  const groups = new Map<string, { key: (string | number | boolean | null)[], totals: Total[] }>()
  const group = (key: Summary['groups'][number]['key']) => ({ key, totals: measures.map(total) })
  if (!groupBy.length) groups.set('', group([]))

  const findColumn = (column: string) => {
    const wanted = column.normalize('NFC').trim()
    const found = headings!.flatMap((heading, i) => heading === wanted ? [i] : [])
    if (found.length === 1) return found[0]
    throw Error(found.length
      ? `The heading "${wanted}" appears ${found.length} times in row ${headerRow}, so it does not name one column. Headings: ${headingList(headings!)}.`
      : `No column headed "${wanted}" in row ${headerRow}. Headings: ${headingList(headings!)}.`)
  }

  const each = (number: number, row: Cell[]) => {
    if (!headings) {
      if (number > headerRow || row.every(cell => blank(plain(cell)))) throw Error(`Row ${headerRow} is empty, so there are no headings. Set header_row to the row that holds them.`)
      headings = Array.from(row, cell => clean(plain(cell)))
      tests = where.map(item => {
        const index = findColumn(item.column), match = predicate(item)
        return (cells: Cell[]) => match(plain(cells[index]))
      })
      keys = groupBy.map(findColumn)
      columns = measures.map(item => item.column === undefined ? undefined : findColumn(item.column))
      return
    }
    if (row.every(cell => blank(plain(cell)))) return
    rowsRead++
    if (!tests.every(test => test(row))) return
    rowsMatched++
    let id = '', key: Summary['groups'][number]['key'] = []
    if (keys.length) {
      const cells = keys.map(index => plain(row[index]))
      id = cells.map(lower).join('\0')
      key = cells.map(cell => blank(cell) ? null : typeof cell === 'string' ? clean(cell) : cell ?? null)
    }
    let target = groups.get(id)
    if (!target) {
      if (groups.size >= maxGroups) { truncated = true; return }
      groups.set(id, target = group(key))
    }
    measures.forEach(({ op }, k) => {
      const t = target!.totals[k], index = columns[k]
      if (index === undefined) { t.n++; return }
      const cell = plain(row[index])
      if (blank(cell)) return
      if (op === 'count') { t.n++; return }
      if (op === 'count_distinct') {
        if (cell === undefined) { kinds[k].other++; return } // a formula with no stored result has no value to compare
        const seen = t.seen ??= new Set()
        if (!seen.has(cell)) {
          if (++distinct > maxDistinct) throw Error(`count_distinct found more than ${maxDistinct.toLocaleString('en-US')} distinct values, so it cannot give an exact number. Narrow the rows with where, or count the values of a smaller column.`)
          seen.add(cell)
        }
        return
      }
      const x = numeric(cell), kind = kinds[k]
      if (x === undefined) {
        if ((op === 'min' || op === 'max') && isDate(cell)) {
          kind.dates++
          if (t.first === undefined || cell < t.first) t.first = cell
          if (t.last === undefined || cell > t.last) t.last = cell
        } else kind.other++
        return
      }
      kind.numbers++
      t.n++
      const next = t.sum + x
      t.error += Math.abs(t.sum) >= Math.abs(x) ? t.sum - next + x : x - next + t.sum
      t.sum = next
      if (x < t.min) t.min = x
      if (x > t.max) t.max = x
    })
  }

  yield* readRowsSteps(bytes, format, { start: headerRow, sheet: options.sheet, encoding: options.encoding, each })
  if (!headings) throw Error(`The sheet has no row ${headerRow}. Set header_row to the row that holds the headings.`)
  const dateColumn = (k: number) => (measures[k].op === 'min' || measures[k].op === 'max') && kinds[k].dates > 0 && !kinds[k].numbers && !kinds[k].other
  const result: Summary = {
    header_row: headerRow, rows_read: rowsRead, rows_matched: rowsMatched,
    groups: [...groups.values()].map(({ key, totals }) => ({
      key,
      values: measures.map(({ op }, k) => {
        const t = totals[k], sum = t.sum + t.error
        if (op === 'count') return t.n
        if (op === 'count_distinct') return t.seen?.size ?? 0
        if (op === 'sum') return tidy(sum)
        if (dateColumn(k)) return op === 'min' ? t.first ?? null : t.last ?? null
        return !t.n ? null : op === 'average' ? tidy(sum / t.n) : op === 'min' ? t.min : t.max
      }),
    })),
  }
  const skipped = measures.map((_, k) => dateColumn(k) ? 0 : kinds[k].dates + kinds[k].other)
  if (skipped.some(Boolean)) result.skipped = skipped
  if (truncated) result.truncated = true
  return result
}

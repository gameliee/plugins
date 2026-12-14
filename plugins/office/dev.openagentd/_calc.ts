// Calculates the formulas write_xlsx stores, so that the file carries each result next to its formula and
// previews (Quick Look, Mail, phones) and read_rows can show it. Excel still recalculates when it opens the file.
//
// The rule is to be exact or to say nothing. Anything that Excel might compute differently (a circular
// reference, a wildcard in a criterion, text that may or may not read as a number, a locale-dependent sort
// order, an error nothing catches, a result that is not a plain number, text or boolean) leaves the cell
// without a result, and so does every cell that depends on it.

import { lastColumn, lastRow, type Node } from './_formula.ts'

export type Value = number | string | boolean
// A formula cell of the grid. The object itself is the key of the result.
export type Formula = { ast: Node }
export type Grid = (Value | null | Formula | undefined)[][]
export type Book = { name: string, rows: Grid }[]

class Err { code: string; constructor(code: string) { this.code = code } }
// A value that cannot be known exactly.
class Unknown {}
const UNKNOWN = new Unknown()
class Range { sheet: number; row1: number; col1: number; row2: number; col2: number
  constructor(sheet: number, row1: number, col1: number, row2: number, col2: number) { this.sheet = sheet; this.row1 = row1; this.col1 = col1; this.row2 = row2; this.col2 = col2 }
}
// null is an empty cell.
type Scalar = Value | null | Err | Unknown
const DIV0 = new Err('#DIV/0!'), VALUE = new Err('#VALUE!'), NUM = new Err('#NUM!')

class Budget extends Error {}
// Cell visits before it gives up: about half a second in the plugin runtime, which is 15 to 20 times slower than
// Node and cannot yield inside a calculation. (A SUMIF in each of n rows over n rows costs 2 n^2.)
const maxWork = 2_000_000
const maxEdges = 1_000_000
const maxText = 32767

const isBad = (v: unknown): v is Err | Unknown => v instanceof Err || v instanceof Unknown
// An error wins over an unknown: whatever the unknown value is, the error stays.
const worst = (...values: unknown[]): Err | Unknown | undefined => values.find(v => v instanceof Err) as Err | undefined ?? values.find(v => v instanceof Unknown) as Unknown | undefined

// What Excel reads from text in arithmetic: only plain whole numbers are certain, because decimal marks,
// dates and currency depend on the language of the computer. null means the text is certainly not a number.
const monthStart = /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i
function textNumber(text: string): number | null | Unknown {
  if (/^[+-]?\d{1,15}$/.test(text)) return Number(text)
  if (!/\d/.test(text)) return null
  if (/^[A-Za-z]/.test(text) && !monthStart.test(text)) return null
  return UNKNOWN
}

const toNumber = (v: Scalar): number | Err | Unknown => {
  if (typeof v === 'number') return v
  if (v === null) return 0
  if (typeof v === 'boolean') return v ? 1 : 0
  if (typeof v === 'string') { const n = textNumber(v); return n === null ? VALUE : n }
  return v
}

// Excel shows a number as text with up to 15 significant digits. Very large and very small numbers switch to
// exponent notation at limits that are not certain, so they are left out.
function numberText(n: number): string | Unknown {
  if (n === 0) return '0'
  const size = Math.abs(n)
  if (size >= 1e15 || size < 1e-4) return UNKNOWN
  return String(Number(n.toPrecision(15)))
}
const toText = (v: Scalar): string | Err | Unknown => {
  if (v === null) return ''
  if (typeof v === 'string') return v
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  if (typeof v === 'number') return numberText(v)
  return v
}
const toBool = (v: Scalar): boolean | Err | Unknown => {
  if (typeof v === 'boolean') return v
  if (v === null) return false
  if (typeof v === 'number') return v !== 0
  if (typeof v === 'string') { const t = v.toLowerCase(); return t === 'true' ? true : t === 'false' ? false : VALUE }
  return v
}

// Two numbers within a few units of the 15th digit might be equal in Excel; say so only when they are far apart.
function compareNumbers(a: number, b: number): -1 | 0 | 1 | undefined {
  if (a === b) return 0
  if (Math.abs(a - b) <= 1e-14 * Math.max(Math.abs(a), Math.abs(b))) return undefined
  return a < b ? -1 : 1
}
// The order of two texts. Only letters and digits have an order that does not depend on the language.
function compareText(a: string, b: string): -1 | 0 | 1 | undefined {
  a = a.toLowerCase(); b = b.toLowerCase()
  if (a === b) return 0
  if (!/^[a-z0-9]*$/.test(a) || !/^[a-z0-9]*$/.test(b)) return undefined
  return a < b ? -1 : 1
}
const rank = (v: number | string | boolean) => typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : 3

// Excel orders numbers before text before booleans; an empty cell takes the type of the other side.
function compare(a: Scalar, b: Scalar, op: string): boolean | Err | Unknown {
  const bad = worst(a, b)
  if (bad) return bad
  const empty = (other: Value | null): Value => typeof other === 'string' ? '' : typeof other === 'boolean' ? false : 0
  const left = a as Value | null, right = b as Value | null
  const x: Value = left ?? empty(right), y: Value = right ?? empty(left)
  let order: -1 | 0 | 1 | undefined
  if (rank(x) !== rank(y)) order = rank(x) < rank(y) ? -1 : 1
  else if (typeof x === 'number') order = compareNumbers(x, y as number)
  else if (typeof x === 'string') {
    // Equality needs no order, so it also works for text that has none.
    const same = x.toLowerCase() === (y as string).toLowerCase()
    order = same ? 0 : op === '=' || op === '<>' ? 1 : compareText(x, y as string)
  } else order = x === y ? 0 : x ? 1 : -1
  if (order === undefined) return UNKNOWN
  return op === '=' ? order === 0 : op === '<>' ? order !== 0 : op === '<' ? order < 0 : op === '>' ? order > 0 : op === '<=' ? order <= 0 : order >= 0
}

// Excel rounds to what it shows, 15 significant digits, so the digits are shifted as decimal text and a
// value with more than 15 digits is rounded only when both readings of it give the same result.
function roundTo(x: number, digits: number, mode: 'round' | 'up' | 'down'): number | undefined {
  const one = (v: number): number | undefined => {
    if (v === 0) return 0
    const [mantissa, exponent] = Math.abs(v).toExponential().split('e')
    const shifted = Number(`${mantissa}e${Number(exponent) + digits}`)
    if (!(shifted < 1e15)) return undefined
    const floor = Math.floor(shifted)
    const whole = mode === 'up' ? Math.ceil(shifted) : mode === 'down' ? floor : shifted - floor >= 0.5 ? floor + 1 : floor
    const result = Number(`${whole}e${-digits}`)
    return v < 0 ? -result : result
  }
  const short = Number(x.toPrecision(15))
  const a = one(short)
  return x === short || a === undefined ? a : a === one(x) ? a : undefined
}

type Criterion = { kind: 'number', op: string, number: number } | { kind: 'text', op: string, text: string } | { kind: 'boolean', op: string, flag: boolean }

// A criterion of COUNTIF, SUMIF and the like. Wildcards, blank criteria and criteria Excel may read as dates
// or decimals in the user's language are not calculated.
function criterion(v: Scalar): Criterion | Unknown {
  if (typeof v === 'number') return { kind: 'number', op: '=', number: v }
  if (typeof v === 'boolean') return { kind: 'boolean', op: '=', flag: v }
  if (typeof v !== 'string') return UNKNOWN
  const [, op = '=', rest] = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(v)!
  if (rest === '' || /[*?~]|^[#<>=]/.test(rest) || /^(true|false)$/i.test(rest)) return UNKNOWN
  const n = textNumber(rest)
  if (n instanceof Unknown) return UNKNOWN
  return n === null ? { kind: 'text', op, text: rest.toLowerCase() } : { kind: 'number', op, number: n }
}

// Whether a cell meets a criterion; undefined when that cannot be told exactly.
function matches(cell: Scalar, c: Criterion): boolean | undefined {
  if (isBad(cell)) return undefined
  const unequal = c.op === '<>'
  if (c.kind === 'number') {
    if (typeof cell === 'number') {
      const order = compareNumbers(cell, c.number)
      return order === undefined ? undefined : test(c.op, order)
    }
    if (typeof cell === 'string' && textNumber(cell) !== null) return undefined
    return unequal
  }
  if (c.kind === 'boolean') {
    if (typeof cell !== 'boolean') return unequal
    return c.op === '=' ? cell === c.flag : c.op === '<>' ? cell !== c.flag : undefined
  }
  if (typeof cell !== 'string') return unequal
  // Equality needs no order: texts that differ, with or without a certain order, are unequal.
  if (c.op === '=' || c.op === '<>') return ((cell as string).toLowerCase() === c.text) !== unequal
  const order = compareText(cell, c.text)
  // Texts that differ and have no certain order still differ.
  if (order === undefined) return c.op === '=' ? false : unequal ? true : undefined
  return test(c.op, order)
}
const test = (op: string, order: number) => op === '=' ? order === 0 : op === '<>' ? order !== 0 : op === '<' ? order < 0 : op === '>' ? order > 0 : op === '<=' ? order <= 0 : order >= 0

type Item = { formula: Formula, sheet: number, row: number, col: number, waiting: number, users: Item[] }

// Returns the exact result of each formula that has one, as a plain number, text or boolean.
export function calculate(book: Book): Map<Formula, Value> {
  try { return run(book) } catch (error) {
    if (error instanceof Budget) return new Map()
    throw error
  }
}

function run(book: Book): Map<Formula, Value> {
  const sheetIndex = new Map(book.map((sheet, i) => [sheet.name.toLowerCase(), i]))
  const widths = book.map(sheet => sheet.rows.reduce((n, row) => Math.max(n, row.length), 0))
  const results = new Map<Formula, Scalar>()
  let work = 0, edges = 0
  const spend = (n: number) => { if ((work += n) > maxWork) throw new Budget() }

  // Dependencies: every formula cell inside a range or cell a formula mentions, whether or not an IF takes that branch.
  const items: Item[] = []
  const columns = book.map(() => new Map<number, Item[]>())
  book.forEach((sheet, s) => sheet.rows.forEach((row, r) => row.forEach((cell, c) => {
    if (cell === null || cell === undefined || typeof cell !== 'object') return
    const item: Item = { formula: cell, sheet: s, row: r + 1, col: c + 1, waiting: 0, users: [] }
    items.push(item)
    const list = columns[s].get(c + 1)
    if (list) list.push(item); else columns[s].set(c + 1, [item])
  })))

  const refs = (node: Node, out: Node[]) => {
    if (node.kind === 'ref') out.push(node)
    else if (node.kind === 'call') node.args.forEach(arg => refs(arg, out))
    else if (node.kind === 'binary') { refs(node.left, out); refs(node.right, out) }
    else if (node.kind === 'unary' || node.kind === 'percent') refs(node.operand, out)
  }
  for (const item of items) {
    const found: Node[] = []
    refs(item.formula.ast, found)
    const sources = new Set<Item>()
    for (const ref of found) {
      if (ref.kind !== 'ref') continue
      const s = ref.sheet === undefined ? item.sheet : sheetIndex.get(ref.sheet)!
      const before = sources.size
      for (let col = ref.col1; col <= Math.min(ref.col2, widths[s]); col++) {
        const list = columns[s].get(col)
        if (!list) continue
        let lo = 0, hi = list.length
        while (lo < hi) { const mid = (lo + hi) >> 1; if (list[mid].row < ref.row1) lo = mid + 1; else hi = mid }
        for (; lo < list.length && list[lo].row <= ref.row2; lo++) sources.add(list[lo])
        spend(1)
      }
      spend(sources.size - before)
    }
    if ((edges += sources.size) > maxEdges) throw new Budget()
    for (const source of sources) { source.users.push(item); item.waiting++ }
  }

  let here = 0
  const rawAt = (sheet: number, row: number, col: number) => book[sheet].rows[row - 1]?.[col - 1]
  const value = (raw: Value | null | Formula | undefined): Scalar => {
    if (raw === undefined || raw === null) return null
    if (typeof raw === 'object') return results.get(raw) ?? UNKNOWN
    return raw
  }
  const sheetOf = (ref: { sheet?: string }) => ref.sheet === undefined ? here : sheetIndex.get(ref.sheet)!
  const toRange = (ref: Extract<Node, { kind: 'ref' }>) => new Range(sheetOf(ref), ref.row1, ref.col1, ref.row2, ref.col2)

  // Calls visit for each cell that exists in the range; the rest of the range is empty.
  const walk = (range: Range, visit: (raw: Value | null | Formula | undefined) => void) => {
    const rows = book[range.sheet].rows
    for (let r = range.row1; r <= Math.min(range.row2, rows.length); r++) {
      const row = rows[r - 1]
      const end = Math.min(range.col2, row.length)
      spend(Math.max(end - range.col1 + 2, 1))
      for (let c = range.col1; c <= end; c++) visit(row[c - 1])
    }
  }

  const returnsRef = (node: Node): boolean => node.kind === 'ref'
    || (node.kind === 'call' && (node.name === 'IF' || node.name === 'IFERROR') && node.args.slice(node.name === 'IF' ? 1 : 0).some(returnsRef))

  // An argument that may be a reference. A range stays a range; anything else is its value.
  const arg = (node: Node): Scalar | Range => {
    if (node.kind === 'ref') return toRange(node)
    if (returnsRef(node)) return UNKNOWN
    return ev(node)
  }
  const number = (node: Node) => toNumber(ev(node))

  // Collects numbers for SUM, AVERAGE, MIN, MAX and COUNT. Numbers in ranges count; text, booleans and empty
  // cells in ranges do not. Direct arguments are converted as Excel does.
  function numbers(args: Node[], counting: boolean): { values: number[], bad?: Err | Unknown } {
    const values: number[] = []
    let err: Err | undefined, unknown: Unknown | undefined
    const note = (v: Err | Unknown) => { if (v instanceof Err) err ??= v; else unknown = v }
    for (const node of args) {
      const v = arg(node)
      if (v instanceof Range) {
        walk(v, raw => {
          const cell = value(raw)
          if (typeof cell === 'number') values.push(cell)
          else if (cell instanceof Unknown) note(cell)
          else if (cell instanceof Err && !counting) note(cell)
        })
      } else if (typeof v === 'number') values.push(v)
      else if (typeof v === 'boolean') values.push(v ? 1 : 0)
      else if (typeof v === 'string') {
        const n = textNumber(v)
        if (n instanceof Unknown) note(n)
        else if (n !== null) values.push(n)
        else if (!counting) note(VALUE)
      } else if (v === null || (counting && v instanceof Err)) note(UNKNOWN)
      else note(v)
    }
    return { values, bad: err ?? unknown }
  }
  const total = (values: number[]): number | Unknown => {
    let sum = 0, size = 0
    for (const v of values) { sum += v; size += Math.abs(v) }
    return sum !== 0 && Math.abs(sum) < 1e-14 * size ? UNKNOWN : sum
  }
  const finite = (n: number | Err | Unknown): number | Err | Unknown => typeof n === 'number' && !Number.isFinite(n) ? NUM : n

  function logic(args: Node[], all: boolean): Scalar {
    let found = false, result = all, err: Err | undefined, unknown: Unknown | undefined
    const note = (v: Err | Unknown) => { if (v instanceof Err) err ??= v; else unknown = v }
    const add = (flag: boolean) => { found = true; result = all ? result && flag : result || flag }
    for (const node of args) {
      const v = arg(node)
      if (v instanceof Range) {
        walk(v, raw => {
          const cell = value(raw)
          if (typeof cell === 'boolean') add(cell)
          else if (typeof cell === 'number') add(cell !== 0)
          else if (isBad(cell)) note(cell)
        })
      } else if (v === null) note(UNKNOWN)
      else {
        const flag = toBool(v)
        if (typeof flag === 'boolean') add(flag); else note(flag)
      }
    }
    return err ?? unknown ?? (found ? result : VALUE)
  }

  // COUNTIF, COUNTIFS, SUMIF, SUMIFS and AVERAGEIF: the criteria ranges must have one size; the value range
  // (if any) is resized to it. Cells outside the used part of every range are empty and are counted at once.
  function conditional(name: string, args: Node[]): Scalar {
    const sum = name === 'SUMIF' || name === 'SUMIFS' || name === 'AVERAGEIF'
    let valueNode: Node | undefined, pairs: [Node, Node][] = []
    const rest = args.slice()
    if (name === 'SUMIFS') valueNode = rest.shift()
    else if (name === 'SUMIF' || name === 'AVERAGEIF') { pairs = [[rest[0], rest[1]]]; valueNode = rest[2] ?? rest[0] }
    if (name !== 'SUMIF' && name !== 'AVERAGEIF') for (let i = 0; i < rest.length; i += 2) pairs.push([rest[i], rest[i + 1]])
    const ranges: Range[] = [], criteria: Criterion[] = []
    for (const [rangeNode, criterionNode] of pairs) {
      const r = arg(rangeNode)
      if (!(r instanceof Range)) return isBad(r) ? r : VALUE
      ranges.push(r)
      const criterionValue = arg(criterionNode)
      const cv = criterionValue instanceof Range
        ? (criterionValue.row1 === criterionValue.row2 && criterionValue.col1 === criterionValue.col2 ? value(rawAt(criterionValue.sheet, criterionValue.row1, criterionValue.col1)) : UNKNOWN)
        : criterionValue
      const parsed = criterion(cv)
      if (parsed instanceof Unknown) return UNKNOWN
      criteria.push(parsed)
    }
    const h = ranges[0].row2 - ranges[0].row1 + 1, w = ranges[0].col2 - ranges[0].col1 + 1
    if (ranges.some(r => r.row2 - r.row1 + 1 !== h || r.col2 - r.col1 + 1 !== w)) return VALUE
    let target: Range | undefined
    if (sum && valueNode) {
      const v = arg(valueNode)
      if (!(v instanceof Range)) return isBad(v) ? v : VALUE
      if (v.row1 + h - 1 > lastRow || v.col1 + w - 1 > lastColumn) return UNKNOWN
      target = new Range(v.sheet, v.row1, v.col1, v.row1 + h - 1, v.col1 + w - 1)
    }
    // The rectangle of positions where any range has a cell.
    const all = target ? [...ranges, target] : ranges
    let usedRows = 0, usedCols = 0
    for (const r of all) {
      usedRows = Math.max(usedRows, Math.min(h, book[r.sheet].rows.length - r.row1 + 1))
      usedCols = Math.max(usedCols, Math.min(w, widths[r.sheet] - r.col1 + 1))
    }
    usedRows = Math.max(usedRows, 0); usedCols = Math.max(usedCols, 0)
    spend(usedRows * usedCols * all.length)
    let count = 0, sumValue = 0, sumSize = 0, hitErr: Err | undefined, hitUnknown = false
    for (let i = 0; i < usedRows; i++) {
      for (let j = 0; j < usedCols; j++) {
        let hit = true
        for (let k = 0; k < ranges.length && hit; k++) {
          const m = matches(value(rawAt(ranges[k].sheet, ranges[k].row1 + i, ranges[k].col1 + j)), criteria[k])
          if (m === undefined) return UNKNOWN
          hit = m
        }
        if (!hit) continue
        if (!sum) { count++; continue }
        const cell = value(rawAt(target!.sheet, target!.row1 + i, target!.col1 + j))
        if (typeof cell === 'number') { count++; sumValue += cell; sumSize += Math.abs(cell) }
        else if (cell instanceof Err) hitErr ??= cell
        else if (cell instanceof Unknown) hitUnknown = true
      }
    }
    if (hitErr) return hitErr
    if (hitUnknown) return UNKNOWN
    if (!sum) {
      // Positions where every range is empty.
      const outside = h * w - usedRows * usedCols
      if (outside > 0) {
        for (const c of criteria) {
          const m = matches(null, c)
          if (m === undefined) return UNKNOWN
          if (!m) return count
        }
        count += outside
      }
      return count
    }
    if (sumValue !== 0 && Math.abs(sumValue) < 1e-14 * sumSize) return UNKNOWN
    if (name === 'AVERAGEIF') return count === 0 ? DIV0 : sumValue / count
    return sumValue
  }

  function call(name: string, args: Node[]): Scalar {
    switch (name) {
      case 'SUM': case 'AVERAGE': case 'MIN': case 'MAX': case 'COUNT': {
        const { values, bad } = numbers(args, name === 'COUNT')
        if (bad) return bad
        if (name === 'COUNT') return values.length
        if (name === 'MIN') return values.reduce((a, b) => Math.min(a, b), values[0] ?? 0)
        if (name === 'MAX') return values.reduce((a, b) => Math.max(a, b), values[0] ?? 0)
        if (name === 'AVERAGE' && !values.length) return DIV0
        const sum = total(values)
        if (typeof sum !== 'number') return sum
        return name === 'SUM' ? sum : sum / values.length
      }
      case 'COUNTA': {
        let count = 0
        for (const node of args) {
          const v = arg(node)
          if (v instanceof Range) walk(v, raw => { if (raw !== null && raw !== undefined) count++ })
          else count++
        }
        return count
      }
      case 'SUMIF': case 'SUMIFS': case 'COUNTIF': case 'COUNTIFS': case 'AVERAGEIF': return conditional(name, args)
      case 'ROUND': case 'ROUNDUP': case 'ROUNDDOWN': {
        const x = number(args[0]), d = number(args[1])
        const bad = worst(x, d)
        if (bad) return bad
        const digits = Math.trunc(d as number)
        if (Math.abs(digits) > 100) return UNKNOWN
        return roundTo(x as number, digits, name === 'ROUND' ? 'round' : name === 'ROUNDUP' ? 'up' : 'down') ?? UNKNOWN
      }
      case 'ABS': { const x = number(args[0]); return typeof x === 'number' ? Math.abs(x) : x }
      case 'IF': {
        const test = toBool(ev(args[0]))
        if (typeof test !== 'boolean') return test
        return test ? ev(args[1]) : args.length > 2 ? ev(args[2]) : false
      }
      case 'IFERROR': {
        const v = ev(args[0])
        return v instanceof Err ? ev(args[1]) : v
      }
      case 'AND': return logic(args, true)
      case 'OR': return logic(args, false)
      case 'NOT': { const v = toBool(ev(args[0])); return typeof v === 'boolean' ? !v : v }
    }
    return UNKNOWN
  }

  function ev(node: Node): Scalar {
    switch (node.kind) {
      case 'number': return node.value
      case 'text': return node.value
      case 'bool': return node.value
      case 'ref':
        // A range where one value is expected is left to Excel.
        return node.row1 === node.row2 && node.col1 === node.col2 ? value(rawAt(sheetOf(node), node.row1, node.col1)) : UNKNOWN
      case 'call': return call(node.name, node.args)
      case 'unary': {
        const v = ev(node.operand)
        if (node.op === '+') return v
        const n = toNumber(v)
        return typeof n === 'number' ? 0 - n : n
      }
      case 'percent': {
        const n = toNumber(ev(node.operand))
        return typeof n === 'number' ? n / 100 : n
      }
      case 'binary': {
        const left = ev(node.left), right = ev(node.right)
        const op = node.op
        if (op === '&') {
          const a = toText(left), b = toText(right)
          const bad = worst(a, b)
          if (bad) return bad
          const joined = (a as string) + (b as string)
          return joined.length > maxText ? VALUE : joined
        }
        if (op !== '+' && op !== '-' && op !== '*' && op !== '/' && op !== '^') return compare(left, right, op)
        const a = toNumber(left), b = toNumber(right)
        const bad = worst(a, b)
        if (bad) return bad
        const x = a as number, y = b as number
        if (op === '+' || op === '-') {
          const r = op === '+' ? x + y : x - y
          // Excel treats a tiny difference of two nearly equal numbers as zero; only a clear result is stored.
          if (r !== 0 && Math.abs(r) < 1e-14 * Math.max(Math.abs(x), Math.abs(y))) return UNKNOWN
          return finite(r)
        }
        if (op === '*') return finite(x * y)
        if (op === '/') return y === 0 ? DIV0 : finite(x / y)
        if (x === 0 && y === 0) return NUM
        if (x === 0 && y < 0) return DIV0
        if (x < 0 && !Number.isInteger(y)) return NUM
        return finite(x ** y)
      }
    }
  }

  // Evaluate in dependency order. A formula in a cycle, or after one, never becomes ready and has no result.
  const ready = items.filter(item => item.waiting === 0)
  for (let i = 0; i < ready.length; i++) {
    const item = ready[i]
    here = item.sheet
    const v = ev(item.formula.ast)
    results.set(item.formula, v === null ? 0 : v)
    for (const user of item.users) if (--user.waiting === 0) ready.push(user)
  }

  const out = new Map<Formula, Value>()
  for (const [formula, v] of results) {
    if (typeof v === 'number') { if (Number.isFinite(v) && Math.abs(v) < 1e15) out.set(formula, v === 0 ? 0 : v) }
    else if (typeof v === 'boolean') out.set(formula, v)
    else if (typeof v === 'string' && storable(v)) out.set(formula, v)
  }
  return out
}

// Text that goes into the file as it is: no control characters, no spaces at the ends (a reader may trim them),
// nothing Excel would read as an escape such as _x0041_, and no half of a surrogate pair.
function storable(text: string): boolean {
  if (text.length > maxText || text !== text.trim() || /[\x00-\x1f\x7f-\x9f\ufffe\uffff]|_x[0-9a-fA-F]{4}_/.test(text)) return false
  try { encodeURIComponent(text) } catch { return false }
  return true
}

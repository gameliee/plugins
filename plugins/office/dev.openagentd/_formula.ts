// A strict allowlist for the formulas write_xlsx stores. Only the syntax below is accepted; everything
// else (other functions, defined names, other workbooks, DDE, @) is refused rather than escaped.
// parseFormula also returns the syntax tree, which _calc.ts evaluates to store a result with the formula.

const maxLength = 2000
const maxString = 255

// Allowed functions and their argument counts.
const functions = new Map<string, [number, number]>([
  ['SUM', [1, 255]], ['SUMIF', [2, 3]], ['SUMIFS', [3, 255]], ['COUNT', [1, 255]], ['COUNTA', [1, 255]],
  ['COUNTIF', [2, 2]], ['COUNTIFS', [2, 254]], ['AVERAGE', [1, 255]], ['AVERAGEIF', [2, 3]], ['MIN', [1, 255]],
  ['MAX', [1, 255]], ['ROUND', [2, 2]], ['ROUNDUP', [2, 2]], ['ROUNDDOWN', [2, 2]], ['ABS', [1, 1]],
  ['IF', [2, 3]], ['IFERROR', [2, 2]], ['AND', [1, 255]], ['OR', [1, 255]], ['NOT', [1, 1]],
])

// The parsed formula. A ref covers a cell or a range, with 1-based rows and columns; a column range such as
// A:A runs from row 1 to the last row. sheet is the lower-case name as written, or undefined for the same sheet.
export type Node =
  | { kind: 'number', value: number }
  | { kind: 'text', value: string }
  | { kind: 'bool', value: boolean }
  | { kind: 'ref', sheet?: string, row1: number, col1: number, row2: number, col2: number }
  | { kind: 'call', name: string, args: Node[] }
  | { kind: 'binary', op: string, left: Node, right: Node }
  | { kind: 'unary', op: '-' | '+', operand: Node }
  | { kind: 'percent', operand: Node }

export const lastRow = 1_048_576
export const lastColumn = 16384

type Token = { kind: 'string' | 'number' | 'word' | 'sheet' | 'op', text: string }

const lexer = /[ \t]+|("(?:[^"]|"")*")|('(?:[^']|'')+')(?=!)|(\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+(?:[eE][+-]?\d+)?)|([$A-Za-z_][$A-Za-z0-9_.]*)|(<>|<=|>=|[-+*/^&%=<>(),:!])/y

function tokenize(formula: string): Token[] {
  const tokens: Token[] = []
  lexer.lastIndex = 0
  while (lexer.lastIndex < formula.length) {
    const at = lexer.lastIndex
    const match = lexer.exec(formula)
    if (!match) throw Error(`the character ${JSON.stringify(formula[at])} is not allowed`)
    if (match[1] !== undefined) {
      if (match[1].length - 2 - (match[1].slice(1, -1).split('""').length - 1) > maxString) throw Error(`text in quotes is longer than ${maxString} characters`)
      tokens.push({ kind: 'string', text: match[1] })
    } else if (match[2] !== undefined) tokens.push({ kind: 'sheet', text: match[2] })
    else if (match[3] !== undefined) tokens.push({ kind: 'number', text: match[3] })
    else if (match[4] !== undefined) tokens.push({ kind: 'word', text: match[4] })
    else if (match[5] !== undefined) tokens.push({ kind: 'op', text: match[5] })
  }
  return tokens
}

const POWER = ['^'], PRODUCT = ['*', '/'], SUM = ['+', '-'], JOIN = ['&'], COMPARE = ['=', '<>', '<', '>', '<=', '>=']
const cellRef = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/
const columnRef = /^\$?([A-Za-z]{1,3})$/
const columnNumber = (letters: string) => {
  let n = 0
  for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) & 31)
  return n
}
// The row and column of a word that is a cell within the sheet, otherwise undefined.
const cellOf = (word: string) => {
  const match = cellRef.exec(word)
  if (!match) return undefined
  const col = columnNumber(match[1]), row = Number(match[2])
  return col <= lastColumn && row <= lastRow ? { row, col } : undefined
}
const validColumn = (word: string) => {
  const match = columnRef.exec(word)
  return !!match && columnNumber(match[1]) <= lastColumn
}

// Returns the formula in the form Excel stores it: no leading =, no spaces, capital letters in
// functions and cell references, together with its syntax tree. Throws a short reason (no cell name) for
// anything not allowed.
export function parseFormula(formula: string, sheets: string[]): { text: string, ast: Node } {
  if (typeof formula !== 'string') throw Error('a formula must be text')
  const source = formula.replace(/^=/, '')
  if (!source.trim()) throw Error('the formula is empty')
  if (source.length > maxLength) throw Error(`it is longer than ${maxLength} characters`)
  const known = new Set(sheets.map(name => name.toLowerCase()))
  const tokens = tokenize(source)
  let at = 0
  let out = ''
  const peek = (offset = 0) => tokens[at + offset]
  const isOp = (text: string, offset = 0) => peek(offset)?.kind === 'op' && peek(offset).text === text
  const take = (text: string) => {
    if (!isOp(text)) throw Error(peek() ? `expected "${text}" but found "${peek().text}"` : `expected "${text}" at the end`)
    out += text; at++
  }

  function sheetPrefix(): string {
    const token = tokens[at]
    const name = token.kind === 'sheet' ? token.text.slice(1, -1).replaceAll("''", "'") : token.text
    if (token.kind === 'word' && (/^\d/.test(name) || !/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) || cellRef.test(name) || /^[rc]\d*(?:[rc]\d*)?$/i.test(name))) {
      throw Error(`the sheet name "${name}" needs single quotes, as in '${name}'!A1`)
    }
    if (!known.has(name.toLowerCase())) throw Error(`there is no sheet named "${name}" in this workbook`)
    out += token.text + '!'
    at += 2
    return name.toLowerCase()
  }

  function reference(sheet?: string): Node {
    const first = peek()
    if (first?.kind !== 'word') throw Error('expected a cell such as A1 after the sheet name')
    const from = cellOf(first.text)
    if (from) {
      out += first.text.toUpperCase(); at++
      let to = from
      if (isOp(':')) {
        out += ':'; at++
        const end = peek()?.kind === 'word' ? cellOf(peek().text) : undefined
        if (!end) throw Error('a range needs a cell such as B9 after the colon')
        out += peek().text.toUpperCase()
        to = end; at++
      }
      return { kind: 'ref', sheet, row1: Math.min(from.row, to.row), col1: Math.min(from.col, to.col), row2: Math.max(from.row, to.row), col2: Math.max(from.col, to.col) }
    }
    if (validColumn(first.text)) {
      out += first.text.toUpperCase(); at++
      take(':')
      if (peek()?.kind !== 'word' || !validColumn(peek().text)) throw Error('a column range looks like A:A')
      out += peek().text.toUpperCase()
      const a = columnNumber(first.text), b = columnNumber(peek().text); at++
      return { kind: 'ref', sheet, row1: 1, col1: Math.min(a, b), row2: lastRow, col2: Math.max(a, b) }
    }
    throw Error(`"${first.text}" is not a cell, a range or an allowed function`)
  }

  function primary(): Node {
    const token = peek()
    if (!token) throw Error('the formula ends too early')
    if (token.kind === 'number') { out += token.text; at++; return { kind: 'number', value: Number(token.text) } }
    if (token.kind === 'string') { out += token.text; at++; return { kind: 'text', value: token.text.slice(1, -1).replaceAll('""', '"') } }
    if (token.kind === 'sheet' || (token.kind === 'word' && isOp('!', 1))) {
      if (!isOp('!', 1)) throw Error('a quoted sheet name must be followed by !')
      return reference(sheetPrefix())
    }
    if (token.kind === 'word') {
      const upper = token.text.toUpperCase()
      if (isOp('(', 1)) {
        const arity = functions.get(upper)
        if (!arity) throw Error(`the function ${upper} is not allowed`)
        out += upper + '('; at += 2
        const args: Node[] = []
        for (;;) {
          args.push(expression())
          if (isOp(',')) { out += ','; at++; continue }
          break
        }
        take(')')
        if (args.length < arity[0] || args.length > arity[1]) throw Error(`${upper} takes ${arity[0] === arity[1] ? arity[0] : `${arity[0]} to ${arity[1]}`} arguments, not ${args.length}`)
        return { kind: 'call', name: upper, args }
      }
      if (upper === 'TRUE' || upper === 'FALSE') { out += upper; at++; return { kind: 'bool', value: upper === 'TRUE' } }
      return reference()
    }
    if (isOp('(')) { out += '('; at++; const inner = expression(); take(')'); return inner }
    throw Error(`unexpected "${token.text}"`)
  }

  // Operators of one precedence level, applied from left to right as in Excel.
  function level(operators: string[], next: () => Node): Node {
    let left = next()
    while (peek()?.kind === 'op' && operators.includes(peek().text)) {
      const op = peek().text
      out += op; at++
      left = { kind: 'binary', op, left, right: next() }
    }
    return left
  }
  const percent = (): Node => {
    let node = primary()
    while (isOp('%')) { out += '%'; at++; node = { kind: 'percent', operand: node } }
    return node
  }
  const sign = (): Node => {
    const signs: ('-' | '+')[] = []
    while (isOp('-') || isOp('+')) { signs.push(peek().text as '-' | '+'); out += peek().text; at++ }
    return signs.reduceRight<Node>((operand, op) => ({ kind: 'unary', op, operand }), percent())
  }
  const power = () => level(POWER, sign)
  const product = () => level(PRODUCT, power)
  const sum = () => level(SUM, product)
  const join = () => level(JOIN, sum)
  const expression = (): Node => level(COMPARE, join)

  const ast = expression()
  if (at < tokens.length) throw Error(`unexpected "${tokens[at].text}"`)
  return { text: out, ast }
}

export const checkFormula = (formula: string, sheets: string[]): string => parseFormula(formula, sheets).text

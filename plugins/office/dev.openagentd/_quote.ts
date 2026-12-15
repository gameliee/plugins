import { PLACEHOLDER, invalidName, placeholderName, strayBraces } from './_docx.ts'
import { listed, shown } from './_names.ts'
import type { Cell } from './_sheet.ts'

const unsafeText = /[\p{Cc}\p{Cf}\u2028\u2029]/u

// Spaces at the ends are ignored; a line break there is still refused.
const strip = (text: string) => text.replace(/^ +| +$/g, '')

// The agent reads the customer's email and passes the customer and the items. Check them here as
// strictly as a form: a wrong SKU or quantity must be refused, not repaired.
function checkRequest(customer: unknown, items: unknown): { customer: string, items: { sku: string, quantity: number }[] } {
  const name = typeof customer === 'string' ? strip(customer) : ''
  if (!name || name.length > 120 || unsafeText.test(name)) {
    throw new Error('Give the customer name on one line, 1 to 120 characters, without control or hidden characters.')
  }
  if (!Array.isArray(items) || items.length < 1 || items.length > 50) throw new Error('Give 1 to 50 items, each with a sku and a quantity.')
  const seen = new Set<string>()
  const checked = items.map((entry: unknown, i) => {
    const where = `Item ${i + 1}`
    if (!entry || typeof entry !== 'object' || Array.isArray(entry)) throw new Error(`${where} must have a sku and a quantity.`)
    const { sku: given, quantity } = entry as Record<string, unknown>
    const sku = typeof given === 'string' ? strip(given) : ''
    if (!/^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$/.test(sku)) {
      throw new Error(`${where} needs a SKU of one code with letters, digits, dots, dashes or underscores, without spaces.`)
    }
    if (typeof quantity !== 'number' || !Number.isSafeInteger(quantity) || quantity <= 0) {
      throw new Error(`${where} (${sku}) needs a quantity that is a positive whole number.`)
    }
    if (seen.has(sku)) throw new Error(`${sku} is listed twice; combine the quantities.`)
    seen.add(sku)
    return { sku, quantity }
  })
  return { customer: name, items: checked }
}

export type Options = { currency?: unknown, numberFormat?: unknown, taxRate?: unknown }

const FORMATS = ['1,234.56', '1.234,56']

// Money is counted in integer hundredths (cents) and written from them, so no sum or rounding goes through a float.
// `decimals` shows two decimals; without it every amount is a whole number of units.
function amount(cents: number | bigint, decimals: boolean, format: string) {
  const [group, point] = format === FORMATS[1] ? ['.', ','] : [',', '.']
  const digits = String(cents).padStart(3, '0')
  const whole = digits.slice(0, -2).replace(/\B(?=(\d{3})+(?!\d))/g, group)
  return decimals ? whole + point + digits.slice(-2) : whole
}

// The most a line, the total or the total with tax may be: whole units that are safe integers, in cents.
const LIMIT = BigInt(Number.MAX_SAFE_INTEGER) * 100n
const badPrice = (sku: string) => `Enter a positive price for ${sku} with at most 2 decimals, as a plain number without separators, a currency symbol or a formula.`
const tooLarge = () => new Error('The total is too large to quote exactly. Check quantities and unit prices.')

function checkOptions({ currency, numberFormat, taxRate }: Options) {
  let code: string | undefined
  if (currency !== undefined) {
    code = typeof currency === 'string' ? strip(currency) : ''
    if (!code || code.length > 10 || unsafeText.test(code)) throw new Error('Give currency on one line, 1 to 10 characters, without control or hidden characters.')
  }
  const format = numberFormat === undefined ? FORMATS[0] : numberFormat
  if (typeof format !== 'string' || !FORMATS.includes(format)) throw new Error(`number_format must be "${FORMATS[0]}" or "${FORMATS[1]}".`)
  // The rate in hundredths of a percent.
  let rate: number | undefined
  if (taxRate !== undefined) {
    rate = typeof taxRate === 'number' ? Math.round(taxRate * 100) : NaN
    if (!(rate >= 0 && rate <= 10000 && rate / 100 === taxRate)) throw new Error('tax_rate must be a number from 0 to 100 with at most 2 decimals.')
  }
  return { code, format, rate }
}

// Per item, in this order. A table row (DOCX) or a line (reply) that uses one of them is repeated for each item.
export const ITEM_FIELDS = ['sku', 'product', 'quantity', 'unit_price', 'amount']
const GLOBAL_FIELDS = ['customer', 'total', 'item_count']
// Only there when the matching option is given.
const OPTIONAL_FIELDS: Record<string, string> = { currency: 'currency', tax: 'tax_rate', total_with_tax: 'tax_rate' }

// A template that uses a field whose option was not given is refused, saying which option to give.
export function checkOptional(names: Iterable<string>, fields: Fields, where: string) {
  for (const name of names) {
    const option = OPTIONAL_FIELDS[name]
    if (option && !Object.hasOwn(fields, name)) throw new Error(`${where} uses {{${name}}}, but no ${option} was given. Give ${option} or remove {{${name}}}.`)
  }
}

type Fields = Record<string, string>

function fillReply(template: string, fields: Fields, items: Fields[]) {
  if (template.length > 20000) throw new Error('The reply template is over 20,000 characters. Shorten it.')
  for (const m of template.matchAll(PLACEHOLDER)) if (placeholderName(m[1]) === null) throw invalidName(m[0], 'the reply template')
  const stray = strayBraces(template, 'the reply template')
  if (stray) throw stray
  const used = new Set<string>()
  const fill = (line: string, values: Fields, outside: boolean) => line.replace(PLACEHOLDER, (_, inner: string) => {
    const name = placeholderName(inner)!
    checkOptional([name], values, 'The reply template')
    if (!Object.hasOwn(values, name)) throw new Error(`The reply template uses {{${shown(name)}}}, which is not a field. Use ${[...GLOBAL_FIELDS, ...Object.keys(OPTIONAL_FIELDS), ...ITEM_FIELDS].join(', ')}.`)
    if (outside) used.add(name)
    return values[name]
  })
  const lines = template.split('\n').map(line => {
    const repeated = [...line.matchAll(PLACEHOLDER)].some(m => ITEM_FIELDS.includes(placeholderName(m[1])!))
    return repeated ? items.map(item => fill(line, { ...fields, ...item }, false)).join('\n') : fill(line, fields, true)
  })
  for (const name of ['customer', 'total']) {
    if (!used.has(name)) throw new Error(`The reply template must include {{${name}}} outside the lines that list the items.`)
  }
  return lines.join('\n')
}

export type Columns = { sku?: string, product?: string, price?: string }
export type Quote = { fields: Fields, items: Fields[], reply?: string }

export function quote(customerName: unknown, requested: unknown, rows: Cell[][], replyTemplate: string | undefined, columns: Columns = {}, options: Options = {}): Quote {
  const { customer, items: wanted } = checkRequest(customerName, requested)
  const { code, format, rate } = checkOptions(options)
  const [header, ...priced] = rows
  // A company's own price list keeps its headings; the caller names them.
  const names = [columns.sku ?? 'sku', columns.product ?? 'product', columns.price ?? 'price_vnd']
  // The same heading can be typed with composed or combined accents, and with stray spaces.
  const clean = (text: string) => text.normalize('NFC').trim()
  if (names.some(n => typeof n !== 'string' || !n.trim() || n.length > 100) || new Set(names.map(clean)).size !== 3) {
    throw new Error('Name three different columns for the SKU, product and price.')
  }
  const headings = (header ?? []).map(cell => typeof cell === 'string' ? clean(cell) : null)
  const [id, name, price] = names.map(column => {
    const wanted = clean(column)
    const index = headings.indexOf(wanted)
    if (index < 0 || headings.lastIndexOf(wanted) !== index) {
      throw new Error(`Include the column "${shown(wanted)}" once in the first row of the price list. Its headings are: ${listed(headings.filter(Boolean) as string[]) || 'none'}.`)
    }
    return index
  })
  const codes = priced.map((row, i) => {
    const code = row[id]
    if (code != null && typeof code !== 'string') throw new Error('Use literal text for SKU codes, not numbers or formulas.')
    return { row, number: i + 2, code: code == null ? null : code.trim() }
  })

  let total = 0n
  const lines = wanted.map(({ sku, quantity }) => {
    // Compare codes ignoring spaces at the ends and capitals; only an exact code may be quoted.
    const similar = codes.filter(entry => entry.code?.toLowerCase() === sku.toLowerCase())
    if (similar.length > 1) {
      const numbers = similar.map(match => match.number)
      throw new Error(`Duplicate SKU ${sku} in rows ${numbers.slice(0, -1).join(', ')} and ${numbers[numbers.length - 1]} of the price list. Keep one approved price.`)
    }
    if (!similar.length) throw new Error(`No exact match for ${sku}. Check the SKU and price list.`)
    if (similar[0].code !== sku) {
      throw new Error(`No exact match for ${sku}. Row ${similar[0].number} has a code that differs only in capital letters. Check the SKU and price list.`)
    }
    const { row } = similar[0]
    const product = row[name]
    if (typeof product !== 'string' || !product.trim() || product.length > 120 || unsafeText.test(product)) {
      throw new Error(`Enter a product name for ${sku} on one line.`)
    }
    const value = row[price]
    if (typeof value === 'object' && value) {
      throw new Error(`The price for ${sku} is a formula. Type the approved before-tax price as a plain number in the price list and try again.`)
    }
    // A whole number or one with 1 or 2 decimals, as a number or as plain text (a CSV cell).
    const unit = typeof value === 'string' && /^(0|[1-9][0-9]*)(\.[0-9]{1,2})?$/.test(value) ? Number(value) : value
    const cents = typeof unit === 'number' ? Math.round(unit * 100) : NaN
    if (!(cents > 0 && Number.isFinite(cents))) throw new Error(badPrice(sku))
    if (!Number.isSafeInteger(cents)) throw tooLarge()
    if (cents / 100 !== unit) throw new Error(badPrice(sku))
    const line = BigInt(quantity) * BigInt(cents)
    total += line
    if (line > LIMIT || total > LIMIT) throw tooLarge()
    return { sku, product, quantity: String(quantity), cents, line }
  })
  // Two decimals everywhere when any quoted price has cents.
  const decimals = lines.some(line => line.cents % 100 !== 0)
  const items = lines.map(({ sku, product, quantity, cents, line }) => ({
    sku, product, quantity, unit_price: amount(cents, decimals, format), amount: amount(line, decimals, format),
  }))
  const fields: Fields = { customer, total: amount(total, decimals, format), item_count: String(lines.length) }
  if (code !== undefined) fields.currency = code
  if (rate !== undefined) {
    // The tax is rounded half up to the unit shown: a cent, or a whole unit when no amount has cents.
    const step = decimals ? 1n : 100n
    const divisor = 10000n * step
    const tax = ((total * BigInt(rate) * 2n + divisor) / (2n * divisor)) * step
    const withTax = total + tax
    if (withTax > LIMIT) throw tooLarge()
    fields.tax = amount(tax, decimals, format)
    fields.total_with_tax = amount(withTax, decimals, format)
  }
  return { fields, items, ...(replyTemplate !== undefined && { reply: fillReply(replyTemplate, fields, items) }) }
}

import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import test from 'node:test'
import { quote } from '../dev.openagentd/_quote.ts'

// The demo letter with its currency filled in as VND, so these tests read as before.
const template = readFileSync(new URL('../demo/reply-template.txt', import.meta.url), 'utf8').replaceAll('{{currency}}', 'VND')
const header = ['sku', 'product', 'price_vnd']
const item = ['DEN-01', 'Bamboo desk lamp', 425000]
const lamp = { sku: 'DEN-01', quantity: 12 }
const customer = 'Sample Trading Ltd'
const run = (rows, items = [lamp], reply = template, name = customer) => quote(name, items, rows, reply)

test("reads a company's own column headings", () => {
  const rows = [['Item code', 'Description', 'Unit price (VND)', 'Notes'], ['DEN-01', 'Bamboo desk lamp', 425000, null]]
  const columns = { sku: 'Item code', product: 'Description', price: 'Unit price (VND)' }
  assert.equal(quote(customer, [lamp], rows, template, columns).fields.total, run([['sku', 'product', 'price_vnd'], rows[1]]).fields.total)
  // A heading that is missing or named twice says which headings exist.
  assert.throws(() => run(rows), /"sku".*Item code, Description/)
  assert.throws(() => quote(customer, [lamp], [[...rows[0], 'Item code'], rows[1]], template, columns), /"Item code" once/)
  assert.throws(() => quote(customer, [lamp], rows, template, { sku: 'Item code', product: 'Item code', price: 'Unit price (VND)' }), /three different columns/)
})

test('several exact SKUs, before tax, with comma-separated whole prices, in the order given', () => {
  const rows = [header, ['DEN-010', 'Other', 9], item, ['DEN-02', 'Reading lamp', 365000], ['DEN-03', 'Night lamp', '795000']]
  const { fields, items, reply } = run(rows, [{ sku: 'DEN-03', quantity: 1 }, lamp, { sku: 'DEN-02', quantity: 3 }])
  assert.deepEqual(fields, { customer, total: '6,990,000', item_count: '3' })
  assert.deepEqual(items, [
    { sku: 'DEN-03', product: 'Night lamp', quantity: '1', unit_price: '795,000', amount: '795,000' },
    { sku: 'DEN-01', product: 'Bamboo desk lamp', quantity: '12', unit_price: '425,000', amount: '5,100,000' },
    { sku: 'DEN-02', product: 'Reading lamp', quantity: '3', unit_price: '365,000', amount: '1,095,000' },
  ])
  assert.match(reply, /^Dear Sample Trading Ltd,/)
  assert.match(reply, /- Night lamp \(SKU DEN-03\): 1 x 795,000 VND = 795,000 VND\n- Bamboo desk lamp \(SKU DEN-01\): 12 x 425,000 VND = 5,100,000 VND\n- Reading lamp/)
  assert.match(reply, /Total before tax: 6,990,000 VND/)
  assert.ok(!reply.includes('{{'))
  const one = run([header, item])
  assert.deepEqual(one.fields, { customer, total: '5,100,000', item_count: '1' })
})

test('the total of several items must stay an exact integer', () => {
  const big = Math.floor(Number.MAX_SAFE_INTEGER / 2)
  assert.throws(() => run([header, ['A', 'One', big], ['B', 'Two', big], ['C', 'Three', 1000]], [{ sku: 'A', quantity: 1 }, { sku: 'B', quantity: 1 }, { sku: 'C', quantity: 1 }]), /total.*too large/)
})

test('Vietnamese names survive in the fields and the reply', () => {
  const { fields, items, reply } = run([header, ['DEN-01', 'Đèn bàn tre', 425000]], [lamp], template, 'Công ty Mây & Gió')
  assert.equal(fields.customer, 'Công ty Mây & Gió')
  assert.equal(items[0].product, 'Đèn bàn tre')
  assert.match(reply, /^Dear Công ty Mây & Gió,/)
  assert.ok(reply.includes('Đèn bàn tre'))
})

test('a missing, ambiguous or computed price never becomes a quote', () => {
  const formula = { formula: 'B2*2', value: 5 }
  for (const rows of [[], [header], [header, ['den-01', 'Other', 9]], [header, item, item],
    [[...header, 'price_vnd'], [...item, 999]], [header, item, [formula, 'Other', 1]]]) {
    assert.throws(() => run(rows), /price|SKU/)
  }
  for (const price of [null, true, formula, '=2+2', '1.000', '1,000', ' 5', '1e3', 1.234, -1, 0, Infinity, NaN, Number.MAX_SAFE_INTEGER]) {
    assert.throws(() => run([header, [item[0], item[1], price]]), /price|total/)
  }
})

test('one bad SKU among several stops the whole quotation and is named', () => {
  const rows = [header, item, ['DEN-02', 'Reading lamp', 365000], ['DEN-03', 'Night lamp', { formula: true }], ['DEN-04', 'Dup', 1], ['DEN-04', 'Dup', 2]]
  const items = sku => [lamp, { sku, quantity: 1 }]
  assert.throws(() => run(rows, items('DEN-03')), { message: 'The price for DEN-03 is a formula. Type the approved before-tax price as a plain number in the price list and try again.' })
  assert.throws(() => run(rows, items('DEN-04')), /Duplicate SKU DEN-04 in rows 5 and 6\b/)
  assert.throws(() => run(rows, items('DEN-99')), /No exact match for DEN-99\./)
  assert.throws(() => run(rows, items('den-02')), /No exact match for den-02. Row 3 .*capital letters/)
  assert.equal(run(rows, items('DEN-02')).fields.total, '5,465,000')
})

test('a formula price says so; other bad prices keep the general message', () => {
  assert.throws(() => run([header, [item[0], item[1], { formula: 'B2*2', value: 5000 }]]),
    { message: 'The price for DEN-01 is a formula. Type the approved before-tax price as a plain number in the price list and try again.' })
  for (const price of [null, '=2+2', '1.000', -1, 0, 1.234]) {
    assert.throws(() => run([header, [item[0], item[1], price]]),
      { message: 'Enter a positive price for DEN-01 with at most 2 decimals, as a plain number without separators, a currency symbol or a formula.' })
  }
  // A formula price on another SKU does not matter.
  assert.doesNotThrow(() => run([header, item, ['DEN-02', 'Other', { formula: 'B2*2' }]]))
})

test('the same SKU twice in the items is refused', () => {
  assert.throws(() => run([header, item], [lamp, { sku: 'DEN-01', quantity: 1 }]), { message: 'DEN-01 is listed twice; combine the quantities.' })
  assert.throws(() => run([header, item], [lamp, { sku: ' DEN-01 ', quantity: 1 }]), /DEN-01 is listed twice/)
  // A capitals variant is its own SKU and has no exact match.
  assert.throws(() => run([header, item], [lamp, { sku: 'den-01', quantity: 1 }]), /No exact match for den-01/)
})

test('the customer and the items are checked before the price list is read', () => {
  for (const bad of ['', '   ', 'x'.repeat(121), 'a\nb', 'a\rb', 'a\u0000b', 'a\u202eb', 'a\u200bb', 'a\u2028b', 42, null]) {
    assert.throws(() => run([], [lamp], template, bad), /customer name/, String(bad))
  }
  assert.equal(run([header, item], [lamp], template, '  Sample Trading Ltd  ').fields.customer, customer)
  assert.equal(run([header, item], [lamp], template, 'x'.repeat(120)).fields.customer.length, 120)
  for (const bad of [[], null, 'DEN-01', {}, Array.from({ length: 51 }, (_, i) => ({ sku: `S${i}`, quantity: 1 }))]) {
    assert.throws(() => run([], bad), /1 to 50 items/)
  }
  const many = Array.from({ length: 50 }, (_, i) => ({ sku: `S${i}`, quantity: 1 }))
  const rows = [header, ...many.map(({ sku }) => [sku, `Lamp ${sku}`, 1000])]
  assert.equal(run(rows, many).fields.item_count, '50')
  for (const sku of ['', 'DEN 01', 'a'.repeat(65), '-A', 'DEN-01\n', 'Đèn', 7, null, undefined]) {
    assert.throws(() => run([], [{ sku, quantity: 1 }]), /Item 1.*SKU/, String(sku))
  }
  for (const quantity of [0, -5, 1.5, 2e3 + 0.5, '12', null, undefined, NaN, Infinity, 9007199254740992]) {
    assert.throws(() => run([], [{ sku: 'A', quantity }]), /Item 1.*quantity/, String(quantity))
  }
  for (const bad of [null, 'A', 3, []]) assert.throws(() => run([], [lamp, bad]), /Item 2/)
  assert.equal(run([header, ['DEN-01', 'Lamp', 1]], [{ sku: ' DEN-01 ', quantity: 9007199254740991 }]).items[0].quantity, '9007199254740991')
  assert.throws(() => run([header, item], [{ sku: 'DEN-01', quantity: 9007199254740991 }]), /too large/)
  assert.throws(() => run([header, ['DEN-01', '\u202e123', 12]]), /product/)
})

test('headings and requested column names match after Unicode normalisation and trimming', () => {
  const nfd = '\u0110\u01a1n gi\u00e1'.normalize('NFD'), nfc = '\u0110\u01a1n gi\u00e1'.normalize('NFC')
  assert.notEqual(nfd, nfc)
  const total = columns => quote(customer, [lamp], ...columns).fields.total
  assert.equal(total([[['sku', 'product', ` ${nfd} `], item], template, { price: nfc }]), '5,100,000')
  assert.equal(total([[['sku', 'product', nfc], item], template, { price: ` ${nfd}` }]), '5,100,000')
  assert.throws(() => total([[['sku', 'product', nfc, nfd], item], template, { price: nfd }]), /once/)
  assert.throws(() => total([[['sku', 'product', ` ${nfd} `], item], template, { price: nfc, product: ` ${nfd}` }]), /three different/)
})

test('a SKU that matches another row apart from capitals or spaces is a duplicate that names the rows', () => {
  const rows = [header, ['DEN-010', 'Other', 9], ['den-01', 'Lamp', 1], item, [' DEN-01 ', 'Lamp', 2]]
  assert.throws(() => run(rows), /Duplicate SKU DEN-01 in rows 3, 4 and 5\b/)
  assert.throws(() => run([header, ['den-01', 'Lamp', 1], item]), /Duplicate SKU DEN-01 in rows 2 and 3\b/)
  assert.throws(() => run([header, item, item]), /rows 2 and 3\b/)
  // One loose match is not enough: the code must be exact, apart from spaces at the ends.
  assert.throws(() => run([header, ['den-01', 'Lamp', 1]]), /No exact match for DEN-01. Row 2 /)
  assert.equal(run([header, [' DEN-01 ', 'Lamp', 7]]).items[0].unit_price, '7')
  assert.equal(run([header, ['DEN-02', 'Lamp', 1], item]).items[0].unit_price, '425,000')
})

test('reply template: fills every placeholder, including repeats, as plain text', () => {
  const { reply } = run([header, item], [lamp], 'Hi {{customer}} <b>&</b> $& {{total}} / {{total}}\n')
  assert.equal(reply, 'Hi Sample Trading Ltd <b>&</b> $& 5,100,000 / 5,100,000\n')
  assert.equal(run([header, ['DEN-01', '{{total}}', 425000]], [lamp], '{{customer}} {{total}}\n{{product}}').reply,
    'Sample Trading Ltd 5,100,000\n{{total}}')
})

test('reply template: every line with an item placeholder is repeated once per item', () => {
  const rows = [header, item, ['DEN-02', 'Reading lamp', 365000]]
  const both = [lamp, { sku: 'DEN-02', quantity: 2 }]
  const letter = 'Dear {{customer}}, {{item_count}} items:\n{{product}} x{{quantity}}\n- {{sku}}: {{amount}} ({{unit_price}}, {{customer}})\nTotal {{total}}\r\n'
  assert.equal(run(rows, both, letter).reply,
    'Dear Sample Trading Ltd, 2 items:\nBamboo desk lamp x12\nReading lamp x2\n- DEN-01: 5,100,000 (425,000, Sample Trading Ltd)\n- DEN-02: 730,000 (365,000, Sample Trading Ltd)\nTotal 5,830,000\r\n')
  // The item fields themselves are plain text too.
  assert.equal(run([header, ['DEN-01', '$& {{x}}', 1]], [{ sku: 'DEN-01', quantity: 1 }], '{{customer}} {{total}}\n{{product}}').reply,
    'Sample Trading Ltd 1\n$& {{x}}')
})

test('reply template: spaces inside the braces are ignored, as in the Word template', () => {
  const { reply } = run([header, item], [lamp], 'Hi {{ customer }}\n{{ product }} x{{quantity }}\nTotal {{ total }}')
  assert.equal(reply, 'Hi Sample Trading Ltd\nBamboo desk lamp x12\nTotal 5,100,000')
})

test('reply template: refuses unknown, malformed, missing-required or oversized templates', () => {
  const ok = '{{customer}} {{total}}'
  for (const [bad, pattern] of [
    [ok + ' {{unknown}}', /unknown/], [ok + ' {{Sku}}', /\{\{Sku\}\}, which is not a field/], [ok + ' {{ Total }}', /\{\{Total\}\}, which is not a field/],
    [ok + ' {{contact.name}}', /"\{\{contact\.name\}\}".*not a valid name/],
    [ok + ' {{sku}', /"\{\{sku\}" in the reply template is incomplete/], [ok + ' {sku}} ', /no \{\{ before it/],
    [ok + ' {{', /"\{\{" in the reply template is incomplete/], [ok + ' }}', /no \{\{ before it/], [ok + ' {{{sku}}}}', /no \{\{ before it/], ['{{total}}', /customer/], ['{{customer}}\n{{sku}}', /total/], ['', /customer/],
    // A required field only inside the repeated line does not count.
    ['{{customer}}\n{{sku}} {{total}}', /\{\{total\}\}/], ['{{total}}\n{{customer}} {{sku}}', /\{\{customer\}\}/],
    [ok + ' {{constructor}}', /constructor/], [ok + ' '.repeat(20000), /20,000/],
  ]) assert.throws(() => run([header, item], [lamp], bad), pattern, bad.slice(0, 40))
  assert.equal(run([header, item], [lamp], ok + ' '.repeat(20000 - ok.length)).reply.length > 0, true)
  // Item fields may be left out.
  assert.equal(run([header, item], [lamp], '{{customer}} {{total}}').reply, 'Sample Trading Ltd 5,100,000')
})

const price = (value, quantity = 1) => quote(customer, [{ sku: 'A', quantity }], [header, ['A', 'Lamp', value]], '{{customer}} {{total}}')

test('without a reply template there is no reply', () => {
  const result = quote(customer, [lamp], [header, item], undefined)
  assert.equal(result.reply, undefined)
  assert.deepEqual(result.fields, { customer, total: '5,100,000', item_count: '1' })
  assert.equal(result.items.length, 1)
  assert.throws(() => quote(customer, [lamp], [header, ['DEN-01', 'Lamp', '=1']], undefined), /price/)
})

test('prices with cents: amounts and the total are exact and show two decimals', () => {
  const one = price(12.5, 3)
  assert.deepEqual(one.items, [{ sku: 'A', product: 'Lamp', quantity: '3', unit_price: '12.50', amount: '37.50' }])
  assert.equal(one.fields.total, '37.50')
  // Sums that floats get wrong: 0.1 x 3, 19.99 x 3, and 0.1 + 0.2 over two items.
  assert.equal(price(0.1, 3).fields.total, '0.30')
  assert.equal(price(19.99, 3).fields.total, '59.97')
  const two = quote(customer, [{ sku: 'A', quantity: 1 }, { sku: 'B', quantity: 1 }], [header, ['A', 'One', 0.1], ['B', 'Two', 0.2]], template)
  assert.equal(two.fields.total, '0.30')
  assert.equal(price(1234567.89, 1000).fields.total, '1,234,567,890.00')
  // Text prices, as read from a CSV.
  for (const [text, total] of [['12.5', '12.50'], ['12.50', '12.50'], ['0.5', '0.50'], ['7', '7'], ['3.00', '3']]) {
    assert.equal(price(text).fields.total, total, text)
  }
})

test('one price with cents gives every amount two decimals; whole prices give none', () => {
  const rows = [header, ['A', 'Whole', 10], ['B', 'Cents', 2.5], ['C', 'Unquoted', 1.25]]
  const mixed = quote(customer, [{ sku: 'A', quantity: 2 }, { sku: 'B', quantity: 3 }], rows, template)
  assert.deepEqual(mixed.items.map(i => [i.unit_price, i.amount]), [['10.00', '20.00'], ['2.50', '7.50']])
  assert.equal(mixed.fields.total, '27.50')
  // A price with decimals that is not quoted does not matter.
  const whole = quote(customer, [{ sku: 'A', quantity: 2 }], rows, template)
  assert.deepEqual([whole.items[0].unit_price, whole.items[0].amount, whole.fields.total], ['10', '20', '20'])
})

test('number_format "1.234,56" swaps the separators; the default is "1,234.56"', () => {
  const european = { numberFormat: '1.234,56' }
  const eu = quote(customer, [lamp], [header, item], template, {}, european)
  assert.deepEqual([eu.items[0].unit_price, eu.items[0].amount, eu.items[0].quantity, eu.fields.total], ['425.000', '5.100.000', '12', '5.100.000'])
  assert.match(eu.reply, /12 x 425\.000 VND = 5\.100\.000 VND/)
  const cents = quote(customer, [{ sku: 'A', quantity: 1000 }], [header, ['A', 'Lamp', 1234.56]], template, {}, european)
  assert.equal(cents.fields.total, '1.234.560,00')
  assert.equal(cents.items[0].unit_price, '1.234,56')
  assert.equal(quote(customer, [{ sku: 'A', quantity: 1 }], [header, ['A', 'Lamp', 0.05]], template, {}, { numberFormat: '1,234.56' }).fields.total, '0.05')
  assert.equal(quote(customer, [{ sku: 'A', quantity: 1 }], [header, ['A', 'Lamp', 0.05]], template, {}, european).fields.total, '0,05')
})

test('tax_rate adds {{tax}} and {{total_with_tax}}; {{total}} stays before tax', () => {
  const tax = (value, rate, quantity = 1, numberFormat) => quote(customer, [{ sku: 'A', quantity }], [header, ['A', 'Lamp', value]], template, {}, { taxRate: rate, numberFormat }).fields
  assert.deepEqual(tax(12.5, 10, 3), { customer, total: '37.50', item_count: '1', tax: '3.75', total_with_tax: '41.25' })
  assert.deepEqual(tax(12.5, 8, 3), { customer, total: '37.50', item_count: '1', tax: '3.00', total_with_tax: '40.50' })
  assert.deepEqual(tax(425000, 10, 12), { customer, total: '5,100,000', item_count: '1', tax: '510,000', total_with_tax: '5,610,000' })
  assert.equal(tax(425000, 10, 12, '1.234,56').total_with_tax, '5.610.000')
  assert.equal(tax(425000, 7.5, 12).tax, '382,500')
  assert.equal(tax(100, 0).tax, '0')
  assert.equal(tax(100.5, 0).tax, '0.00')
  assert.equal(tax(100, 100).total_with_tax, '200')
})

test('tax is rounded half up to the decimals shown', () => {
  const tax = (value, rate) => quote(customer, [{ sku: 'A', quantity: 1 }], [header, ['A', 'Lamp', value]], template, {}, { taxRate: rate }).fields
  // 1.05 x 10% = 0.105 -> 0.11, and 0.05 x 10% = 0.005 -> 0.01, where floats would round down.
  assert.deepEqual([tax(1.05, 10).tax, tax(1.05, 10).total_with_tax], ['0.11', '1.16'])
  assert.equal(tax(0.05, 10).tax, '0.01')
  assert.equal(tax(0.04, 10).tax, '0.00')
  // Whole amounts show no decimals: 15 x 10% = 1.5 -> 2; 1005 x 8.5% = 85.425 -> 85.
  assert.deepEqual([tax(15, 10).tax, tax(15, 10).total_with_tax], ['2', '17'])
  assert.equal(tax(1005, 8.5).tax, '85')
  assert.equal(tax(14, 10).tax, '1')
  // Cents: 33.33 x 8.25% = 2.749725 -> 2.75.
  assert.equal(tax(33.33, 8.25).tax, '2.75')
})

test('the total with tax must stay exact', () => {
  const many = { sku: 'A', quantity: Math.floor(Number.MAX_SAFE_INTEGER * 0.6) }
  const rows = [header, ['A', 'Lamp', 1]]
  assert.throws(() => quote(customer, [many], rows, template, {}, { taxRate: 100 }), /too large/)
  assert.doesNotThrow(() => quote(customer, [many], rows, template, {}, { taxRate: 50 }))
  // A price whose hundredths are not a safe integer is too large too.
  assert.throws(() => price(Number.MAX_SAFE_INTEGER / 100 + 1), /too large/)
})

test('currency is a placeholder in the reply, and is not required', () => {
  const letter = 'Dear {{customer}}, total {{total}} {{currency}}'
  const usd = quote(customer, [{ sku: 'A', quantity: 3 }], [header, ['A', 'Lamp', 12.5]], letter, {}, { currency: 'USD' })
  assert.equal(usd.fields.currency, 'USD')
  assert.equal(usd.reply, 'Dear Sample Trading Ltd, total 37.50 USD')
  assert.equal(quote(customer, [lamp], [header, item], '{{ currency }}{{total}} {{customer}}', {}, { currency: '  € ' }).reply, '€5,100,000 Sample Trading Ltd')
  assert.equal(quote(customer, [lamp], [header, item], '{{customer}} {{total}}', {}, { currency: 'VND' }).reply, 'Sample Trading Ltd 5,100,000')
  assert.ok(!('currency' in run([header, item]).fields))
})

test('{{currency}}, {{tax}} and {{total_with_tax}} are refused in the reply when they were not asked for', () => {
  const ask = (field, options) => quote(customer, [lamp], [header, item], `{{customer}} {{total}} {{${field}}}`, {}, options)
  assert.throws(() => ask('tax'), { message: 'The reply template uses {{tax}}, but no tax_rate was given. Give tax_rate or remove {{tax}}.' })
  assert.throws(() => ask('total_with_tax', { currency: 'USD' }), /\{\{total_with_tax\}\}, but no tax_rate/)
  assert.throws(() => ask('currency', { taxRate: 10 }), { message: 'The reply template uses {{currency}}, but no currency was given. Give currency or remove {{currency}}.' })
  assert.throws(() => ask('Tax', { taxRate: 10 }), /\{\{Tax\}\}, which is not a field/)
  assert.match(ask('tax', { taxRate: 10 }).reply, /510,000$/)
})

test('currency, number_format and tax_rate are checked', () => {
  const bad = options => () => quote(customer, [lamp], [header, item], template, {}, options)
  for (const currency of ['', '   ', 'x'.repeat(11), 'a\nb', 'a\u200bb', 5, null, true]) assert.throws(bad({ currency }), /currency/, String(currency))
  assert.equal(quote(customer, [lamp], [header, item], template, {}, { currency: 'x'.repeat(10) }).fields.currency.length, 10)
  for (const numberFormat of ['1 234,56', '1,234', '', 'eu', 3, null]) assert.throws(bad({ numberFormat }), /number_format must be "1,234\.56" or "1\.234,56"/, String(numberFormat))
  for (const taxRate of [-1, 100.01, 101, 8.123, 0.001, '10', NaN, Infinity, true, null]) assert.throws(bad({ taxRate }), /tax_rate must be a number from 0 to 100 with at most 2 decimals/, String(taxRate))
  for (const taxRate of [0, 8, 10, 8.25, 100]) assert.doesNotThrow(bad({ taxRate }))
  // Undefined options are not given.
  assert.doesNotThrow(bad({ currency: undefined, numberFormat: undefined, taxRate: undefined }))
})

import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import test from 'node:test'
import { quote } from '../dev.openagentd/_quote.ts'

const template = readFileSync(new URL('../demo/reply-template.txt', import.meta.url), 'utf8')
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

test('several exact SKUs, before tax, with comma-separated integer VND, in the order given', () => {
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
  for (const price of [null, true, formula, '=2+2', '1.000', '1,000', ' 5', '1e3', 1.2, -1, 0, Infinity, NaN, Number.MAX_SAFE_INTEGER]) {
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
  for (const price of [null, '=2+2', '1.000', -1, 0, 1.2]) {
    assert.throws(() => run([header, [item[0], item[1], price]]),
      { message: 'Enter a positive whole VND price for DEN-01, without separators or formulas.' })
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

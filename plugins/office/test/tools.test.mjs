import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { makeTools } from "../dev.openagentd/_tools.ts";
import { unpack } from "../dev.openagentd/_archive.ts";
import { decode } from "../dev.openagentd/_xml.ts";
import { chart, chartFrame, docx, docxBody, pptx, ser, shape, workbook } from "./files.mjs";

function workspace(initial = {}) {
  const data = new Map(Object.entries(initial));
  const files = {
    exists: path => data.has(path),
    read(path, options) {
      assert.equal(options.encoding, "base64");
      assert.ok(data.has(path), `Unexpected read: ${path}`);
      return Buffer.from(data.get(path)).toString("base64");
    },
    write(path, value) {
      data.set(path, value);
      return { path, bytes: Buffer.byteLength(value) };
    },
  };
  const tools = makeTools(s => new Uint8Array(Buffer.from(s, "base64")));
  const call = (name, args) => tools.find(tool => tool.name === name).run(args, { files });
  return { call, data, files };
}

test("only read_rows, summarize_rows, read_docx, read_pptx and docx_fields are read-only", () => {
  const tools = makeTools(() => assert.fail());
  assert.deepEqual(tools.map(t => t.name).sort(), ["docx_fields", "fill_docx", "fill_pptx", "quotation", "read_docx", "read_pptx", "read_rows", "summarize_rows", "write_docx", "write_pptx", "write_xlsx"]);
  assert.deepEqual(tools.filter(t => t.readOnly).map(t => t.name).sort(), ["docx_fields", "read_docx", "read_pptx", "read_rows", "summarize_rows"]);
});

test("rejects non-workspace paths and unsupported extensions before accessing files", async () => {
  const { call, data } = workspace();
  for (const path of ["/a.csv", "x/../a.csv", "a\\b.csv", "C:a.csv", "x\0.csv", "a.xlsm", 42]) {
    await assert.rejects(() => call("read_rows", { path }), /workspace|\.csv/);
  }
  for (const output of ["../a.xlsx", "C:\\out.xlsx", "a.docx", "a.xlsm", "a.xlsx:stream.xlsx"]) {
    await assert.rejects(() => call("write_xlsx", { output, sheets: [{ name: "Data", rows: [[1]] }] }), /workspace|\.xlsx/);
  }
  assert.equal(data.size, 0);
});

test("an unsupported file type is named as .ext, not shouted", async () => {
  const { call } = workspace({ "a.xlsm": "x", "a.docm": "x" });
  await assert.rejects(() => call("read_rows", { path: "a.xlsm" }), /^Error: Choose a \.xlsx or \.csv file\.$/);
  assert.throws(() => call("read_docx", { path: "a.docm" }), /^Error: Choose a \.docx file\.$/);
  assert.throws(() => call("read_pptx", { path: "a.pptm" }), /^Error: Choose a \.pptx file\.$/);
  assert.throws(() => call("docx_fields", { path: "a.txt" }), /^Error: Choose a \.docx file\.$/);
  assert.throws(() => call("fill_docx", { template: "a.docx", fields: { sku: "A" }, output: "a.pdf" }), /^Error: Choose a \.docx file\.$/);
  await assert.rejects(() => call("write_xlsx", { output: "a.csv", sheets: [{ name: "Data", rows: [[1]] }] }), /^Error: Choose a \.xlsx file\.$/);
});

test("an old .xls or .doc file is named as the old format, with how to convert it", async () => {
  const { call, data } = workspace({ "old.xls": "x", "OLD.XLS": "x", "old.doc": "x", "old.ppt": "x" });
  const xls = /^Error: Choose a \.xlsx or \.csv file\. A \.xls file is the old Excel 97–2003 format: open it in Excel or Numbers, save it as \.xlsx and choose that file\.$/;
  const doc = /^Error: Choose a \.docx file\. A \.doc file is the old Word 97–2003 format: open it in Word or Pages, save it as \.docx and choose that file\.$/;
  const ppt = /^Error: Choose a \.pptx file\. A \.ppt file is the old PowerPoint 97–2003 format: open it in PowerPoint or Keynote, save it as \.pptx and choose that file\.$/;
  assert.throws(() => call("read_pptx", { path: "old.ppt" }), ppt);
  assert.throws(() => call("read_pptx", { path: "old.doc" }), /^Error: Choose a \.pptx file\.$/);
  await assert.rejects(() => call("read_rows", { path: "old.xls" }), xls);
  await assert.rejects(() => call("read_rows", { path: "OLD.XLS" }), xls);
  assert.throws(() => call("read_docx", { path: "old.doc" }), doc);
  assert.throws(() => call("docx_fields", { path: "old.doc" }), doc);
  assert.throws(() => call("fill_docx", { template: "old.doc", fields: { sku: "A" }, output: "new.docx" }), doc);
  // Word tools do not suggest Excel, and Excel tools do not suggest Word.
  assert.throws(() => call("read_docx", { path: "old.xls" }), /^Error: Choose a \.docx file\.$/);
  await assert.rejects(() => call("read_rows", { path: "old.doc" }), /^Error: Choose a \.xlsx or \.csv file\.$/);
  // A file that is to be created gets the plain message: there is nothing to open and convert.
  await assert.rejects(() => call("write_xlsx", { output: "new.xls", sheets: [{ name: "Data", rows: [[1]] }] }), /^Error: Choose a \.xlsx file\.$/);
  assert.throws(() => call("fill_docx", { template: "t.docx", fields: {}, output: "new.doc" }), /^Error: Choose a \.docx file\.$/);
  assert.equal(data.size, 4);
});

test("an existing reply blocks the whole quotation before reading any input", () => {
  const { call, data } = workspace({ "reply.txt": "Keep" });
  assert.throws(() => call("quotation", {
    customer: "Sample Ltd", items: [{ sku: "A-1", quantity: 2 }], prices: "prices.xlsx", template: "sample.docx", reply_template: "letter.txt", output: "new.docx", reply: "reply.txt",
  }), /already exists/);
  assert.deepEqual([...data], [["reply.txt", "Keep"]]);
});

test("refuses to replace a document, including one that appears during processing", async () => {
  const { call, files, data } = workspace({ "sample.docx": "Keep" });
  assert.throws(() => call("fill_docx", { template: "sample.docx", fields: { sku: "A" }, output: "sample.docx" }), /already exists/);
  files.exists = path => {
    const exists = data.has(path);
    data.set(path, "Keep");
    return exists;
  };
  await assert.rejects(() => call("write_xlsx", { output: "new.xlsx", sheets: [{ name: "Data", rows: [[1]] }] }), /already exists/);
  assert.deepEqual([...data.values()], ["Keep", "Keep"]);
});

test("checks decoded size even if a file one byte over 10 MiB has the same base64 length", async () => {
  const { call } = workspace({ "prices.csv": Buffer.alloc(10 * 1024 * 1024 + 1) });
  await assert.rejects(() => call("read_rows", { path: "prices.csv" }), /10 MiB/);
});

test("returns selected CSV rows and writes literal text and numeric XLSX cells", async () => {
  const { call, data } = workspace({ "prices.CSV": "sku,price\nA,4\nB,8" });
  const selected = await call("read_rows", { path: "prices.CSV", start: 2, count: 1 });
  assert.deepEqual(JSON.parse(selected).rows, [["A", "4"]]);
  const rows = [["Product", "Unit price"], ["=1+2", 125000]];
  const output = "Quotes/prices.xlsx";
  assert.match(await call("write_xlsx", { output, sheets: [{ name: "Prices", rows }] }), /prices\.xlsx/);
  assert.ok(data.get(output) instanceof Uint8Array);
  assert.deepEqual(JSON.parse(await call("read_rows", { path: output })).rows, rows);
});

test("quotation takes the customer and a list of items, not a request file", () => {
  const quotation = makeTools(() => assert.fail()).find(t => t.name === "quotation");
  const { properties, required } = quotation.input;
  assert.deepEqual([...required].sort(), ["customer", "items", "output", "prices", "template"]);
  assert.ok(!("request" in properties));
  assert.deepEqual([properties.customer.type, properties.customer.minLength, properties.customer.maxLength], ["string", 1, 120]);
  assert.deepEqual([properties.items.type, properties.items.minItems, properties.items.maxItems], ["array", 1, 50]);
  assert.deepEqual(properties.items.items.required, ["sku", "quantity"]);
  assert.equal(properties.items.items.properties.quantity.minimum, 1);
  assert.match(quotation.description, /several/);
});

test("quotation without reply_template and reply writes only the document and returns {output}", () => {
  const { call, data } = workspace(quotationFiles(workbook([{ name: "Prices", rows: prices }])));
  const { reply_template, reply, ...args } = quotationArgs;
  const properties = makeTools(() => assert.fail()).find(t => t.name === "quotation").input.properties;
  assert.ok(properties.reply_template && properties.reply);
  assert.deepEqual(JSON.parse(call("quotation", args)), { output: "o.docx" });
  assert.deepEqual([...data.keys()].sort(), ["letter.txt", "o.docx", "prices.xlsx", "t.docx"]);
  assert.match(decode(unpack(data.get("o.docx")).get("word/document.xml")), /Sample Trading Ltd 12,000/);
});

test("quotation refuses reply_template without reply and reply without reply_template, before any file is read", () => {
  const { call, data } = workspace({});
  const { reply_template, reply, ...args } = quotationArgs;
  for (const [given, pattern] of [[{ reply_template }, /reply_template and reply/], [{ reply }, /reply_template and reply/]]) {
    assert.throws(() => call("quotation", { ...args, ...given }), pattern);
  }
  assert.equal(data.size, 0);
});

test("quotation checks the reply template's path and size, and its items before reading files", () => {
  const { call, data } = workspace({
    "p.csv": "sku,product,price_vnd\nA-1,Lamp,1000", "big.txt": Buffer.alloc(10 * 1024 * 1024 + 1),
  });
  const args = { customer: "Sample Ltd", items: [{ sku: "A-1", quantity: 2 }], prices: "p.csv", template: "t.docx", output: "o.docx", reply: "r.txt" };
  for (const reply_template of ["../letter.txt", "letter.docx"]) {
    assert.throws(() => call("quotation", { ...args, reply_template }), /workspace|\.txt/);
  }
  assert.throws(() => call("quotation", { ...args, reply_template: "big.txt" }), /10 MiB/);
  assert.equal(data.size, 2);
});

const quotationFiles = (prices, template = docx("{{customer}} {{total}}")) => ({
  "letter.txt": readFileSync(new URL("../demo/reply-template.txt", import.meta.url), "utf8").replaceAll("{{currency}}", "VND"),
  "prices.xlsx": prices, "t.docx": template,
});
const quotationArgs = { customer: "Sample Trading Ltd", items: [{ sku: "DEN-01", quantity: 12 }], prices: "prices.xlsx", template: "t.docx", reply_template: "letter.txt", output: "o.docx", reply: "r.txt" };
const prices = [["sku", "product", "price_vnd"], ["DEN-01", "Lamp", 1000]];
const twoSheets = workbook([{ name: "Prices", rows: prices }, { name: "Old prices", rows: [["sku", "product", "price_vnd"], ["DEN-01", "Lamp", 900]] }]);

test("quotation asks which sheet holds the approved prices; read_rows reads the first visible one", async () => {
  const { call, data } = workspace(quotationFiles(twoSheets));
  assert.throws(() => call("quotation", quotationArgs), /"Prices", "Old prices".*approved prices/s);
  assert.deepEqual([...data.keys()].sort(), ["letter.txt", "prices.xlsx", "t.docx"]);
  assert.deepEqual(JSON.parse(await call("read_rows", { path: "prices.xlsx" })).rows, prices);
  assert.throws(() => call("quotation", { ...quotationArgs, sheet: "Missing" }), /"Prices", "Old prices"/);
  call("quotation", { ...quotationArgs, sheet: "Old prices" });
  assert.match(Buffer.from(data.get("r.txt")).toString(), /12 x 900 VND = 10,800 VND/);
});

test("read_rows lists the worksheets of an XLSX, marks hidden ones, and leaves CSV without a list", async () => {
  const book = workbook([
    { name: "Chart", kind: "chartsheet" }, { name: "Prices", rows: prices },
    { name: "Old", state: "hidden" }, { name: "Secret", state: "veryHidden" },
  ]);
  const { call } = workspace({ "prices.xlsx": book, "prices.csv": "sku\nA" });
  const result = JSON.parse(await call("read_rows", { path: "prices.xlsx" }));
  assert.deepEqual(result.rows, prices);
  assert.deepEqual(result.sheets, [{ name: "Prices" }, { name: "Old", hidden: true }, { name: "Secret", hidden: true }]);
  assert.ok(!("hidden" in result.sheets[0]));
  // Reading a different sheet still lists all of them.
  assert.equal(JSON.parse(await call("read_rows", { path: "prices.xlsx", sheet: "Old" })).sheets.length, 3);
  assert.deepEqual(JSON.parse(await call("read_rows", { path: "prices.csv" })), { rows: [["sku"], ["A"]] });
});

test("quotation reports an Excel error cell in the price as that error, not as a formula", () => {
  const book = workbook([{ name: "Prices", rows: [prices[0], ["DEN-01", "Lamp", { error: "#N/A" }]] }]);
  const { call } = workspace(quotationFiles(book));
  assert.throws(() => call("quotation", quotationArgs), /Excel error \(#N\/A\)/);
});

test("quotation needs one visible worksheet when no sheet is named, ignoring hidden and chart sheets", () => {
  const book = workbook([
    { name: "Chart", kind: "chartsheet" }, { name: "Prices", rows: prices },
    { name: "Draft", state: "hidden", rows: [["x"]] }, { name: "Chart 2", kind: "chartsheet" },
  ]);
  const { call, data } = workspace(quotationFiles(book));
  call("quotation", quotationArgs);
  assert.match(Buffer.from(data.get("r.txt")).toString(), /12 x 1,000 VND = 12,000 VND/);
  assert.throws(() => call("quotation", { ...quotationArgs, output: "b.docx", reply: "b.txt", sheet: "Chart" }), /chart/);
});

test("quotation needs only {{customer}} and {{total}} in the DOCX template; fill_docx stays strict", () => {
  const { call, data } = workspace(quotationFiles(twoSheets, docx("Dear {{customer}}, total {{total}}")));
  call("quotation", { ...quotationArgs, sheet: "Prices" });
  assert.ok(data.has("o.docx"));
  const bad = workspace(quotationFiles(twoSheets, docx("Dear {{customer}}, {{item_count}}")));
  assert.throws(() => bad.call("quotation", { ...quotationArgs, sheet: "Prices" }), /\{\{total\}\}/);
  assert.ok(!bad.data.has("o.docx") && !bad.data.has("r.txt"));
  const strict = workspace({ "t.docx": docx("{{sku}}") });
  assert.throws(() => strict.call("fill_docx", { template: "t.docx", output: "o.docx", fields: { sku: "A", extra: "B" } }), /extra/);
});

test("quotation counts {{ total }} typed with spaces as total, but not {{Total}}", () => {
  const book = workbook([{ name: "Prices", rows: prices }]);
  const { call, data } = workspace(quotationFiles(book, docx("Dear {{ customer }}, total {{ total }}")));
  call("quotation", quotationArgs);
  assert.match(decode(unpack(data.get("o.docx")).get("word/document.xml")), /Dear Sample Trading Ltd, total 12,000/);
  const capital = workspace(quotationFiles(book, docx("Dear {{customer}}, total {{Total}}")));
  assert.throws(() => capital.call("quotation", quotationArgs), /\{\{Total\}\}/);
  assert.ok(!capital.data.has("o.docx") && !capital.data.has("r.txt"));
});

test("quotation takes currency, number_format and tax_rate, and its text does not say VND", () => {
  const quotation = makeTools(() => assert.fail()).find(t => t.name === "quotation");
  const { properties } = quotation.input;
  assert.deepEqual([properties.currency.type, properties.currency.minLength, properties.currency.maxLength], ["string", 1, 10]);
  assert.deepEqual([properties.number_format.type, properties.number_format.enum], ["string", ["1,234.56", "1.234,56"]]);
  assert.deepEqual([properties.tax_rate.type, properties.tax_rate.minimum, properties.tax_rate.maximum], ["number", 0, 100]);
  assert.ok(!quotation.input.required.some(name => ["currency", "number_format", "tax_rate"].includes(name)));
  assert.match(properties.price_column.description, /Default: price_vnd/);
  // Only the currency example may name one.
  for (const [name, { description = "" }] of [["description", quotation], ...Object.entries(properties)]) {
    if (name !== "currency") assert.ok(!/VND/.test(description.replace("price_vnd", "")), name);
  }
  assert.match(quotation.description, /tax_rate/);
});

test("quotation in USD with cents, a European number format and tax fills the Word template and the reply", () => {
  const rows = [["sku", "product", "price_vnd"], ["A-1", "Lamp", 12.5], ["B-2", "Fan", 1234.56]];
  const body = "{{customer}}: {{total}} {{currency}}, tax {{tax}}, with tax {{total_with_tax}}";
  const { call, data } = workspace({ "prices.xlsx": workbook([{ name: "Prices", rows }]), "letter.txt": "{{customer}} {{total}} {{currency}} {{tax}} {{total_with_tax}}", "t.docx": docx(body) });
  const args = { ...quotationArgs, items: [{ sku: "A-1", quantity: 3 }, { sku: "B-2", quantity: 1 }], currency: "USD", number_format: "1.234,56", tax_rate: 10 };
  assert.deepEqual(JSON.parse(call("quotation", args)), { output: "o.docx", reply: "r.txt" });
  assert.equal(Buffer.from(data.get("r.txt")).toString(), "Sample Trading Ltd 1.272,06 USD 127,21 1.399,27");
  assert.match(decode(unpack(data.get("o.docx")).get("word/document.xml")), /Sample Trading Ltd: 1\.272,06 USD, tax 127,21, with tax 1\.399,27/);
  // Unchanged without the options.
  const plain = workspace({ "prices.xlsx": workbook([{ name: "Prices", rows: prices }]), "letter.txt": "{{customer}} {{total}}", "t.docx": docx("{{customer}} {{total}}") });
  plain.call("quotation", quotationArgs);
  assert.equal(Buffer.from(plain.data.get("r.txt")).toString(), "Sample Trading Ltd 12,000");
});

test("a Word template that uses {{tax}}, {{total_with_tax}} or {{currency}} without asking for it is refused, and nothing is written", () => {
  const files = { "prices.xlsx": workbook([{ name: "Prices", rows: prices }]), "letter.txt": "{{customer}} {{total}}" };
  for (const [name, option] of [["tax", "tax_rate"], ["total_with_tax", "tax_rate"], ["currency", "currency"]]) {
    const { call, data } = workspace({ ...files, "t.docx": docx(`{{customer}} {{total}} {{${name}}}`) });
    assert.throws(() => call("quotation", quotationArgs), { message: `The template uses {{${name}}}, but no ${option} was given. Give ${option} or remove {{${name}}}.` });
    assert.ok(!data.has("o.docx") && !data.has("r.txt"));
  }
  // The same placeholder in the item row.
  const row = docxBody('<w:p><w:r><w:t>{{customer}} {{total}}</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>{{sku}} {{tax}}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>');
  assert.throws(() => workspace({ ...files, "t.docx": row }).call("quotation", quotationArgs), /\{\{tax\}\}, but no tax_rate/);
});

test("docx_fields lists names as people type them, and refuses a bad one with its text", () => {
  const { call } = workspace({
    "typed.docx": docx("{{ Date }} {{contact name}} {{Order_ID}} {{ship_date}}"),
    "bad.docx": docx("Dear {{contact.name}}"),
  });
  assert.deepEqual(JSON.parse(call("docx_fields", { path: "typed.docx" })), { fields: ["Date", "contact name", "Order_ID", "ship_date"] });
  assert.throws(() => call("docx_fields", { path: "bad.docx" }), /"\{\{contact\.name\}\}" in the body is not a valid name/);
});

test("quotation fills one document row and one reply line per item and writes nothing when an item is refused", () => {
  const rows = [["sku", "product", "price_vnd"], ["DEN-01", "Lamp", 1000], ["DEN-02", "Fan", 250]];
  const cell = text => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const body = `<w:p><w:r><w:t>{{customer}}: {{total}}</w:t></w:r></w:p><w:tbl><w:tr>${cell("{{product}} {{quantity}} {{amount}}")}</w:tr></w:tbl>`;
  const base = { "prices.xlsx": workbook([{ name: "Prices", rows }]), "letter.txt": "Hi {{customer}}\n{{product}}={{amount}}\nTotal {{total}}" };
  const files = { ...base, "t.docx": docxBody(body) };
  const { call, data } = workspace(files);
  const items = [{ sku: "DEN-02", quantity: 4 }, { sku: "DEN-01", quantity: 2 }];
  assert.deepEqual(JSON.parse(call("quotation", { ...quotationArgs, items })), { output: "o.docx", reply: "r.txt" });
  assert.equal(Buffer.from(data.get("r.txt")).toString(), "Hi Sample Trading Ltd\nFan=1,000\nLamp=2,000\nTotal 3,000");
  const xml = decode(unpack(data.get("o.docx")).get("word/document.xml"));
  assert.match(xml, /Sample Trading Ltd: 3,000.*Fan 4 1,000.*Lamp 2 2,000/s);
  const bad = workspace(files);
  for (const more of [{ sku: "DEN-01", quantity: 1 }, { sku: "DEN-99", quantity: 1 }]) {
    assert.throws(() => bad.call("quotation", { ...quotationArgs, items: [items[0], more, ...(more.sku === "DEN-01" ? [items[1]] : [])] }), /DEN-01 is listed twice|DEN-99/);
  }
  assert.ok(!bad.data.has("o.docx") && !bad.data.has("r.txt"));
});

test("docx_fields lists a template's placeholders without writing anything", () => {
  const demo = readFileSync(new URL("../demo/template.docx", import.meta.url));
  const { call, data } = workspace({ "t.docx": demo, "plain.docx": docx("Hi {{contact_name}}, {{contact_name}}") });
  const tool = makeTools(() => assert.fail()).find(t => t.name === "docx_fields");
  assert.deepEqual([tool.input.required, Object.keys(tool.input.properties)], [["path"], ["path"]]);
  assert.deepEqual(JSON.parse(call("docx_fields", { path: "t.docx" })),
    { fields: ["customer", "total", "currency"], item_fields: ["sku", "product", "quantity", "unit_price", "amount"], row_fields: [["sku", "product", "quantity", "unit_price", "amount"]] });
  assert.deepEqual(JSON.parse(call("docx_fields", { path: "plain.docx" })), { fields: ["contact_name"] });
  assert.deepEqual([...data.keys()], ["t.docx", "plain.docx"]);
  assert.throws(() => call("docx_fields", { path: "../t.docx" }), /workspace/);
  assert.throws(() => call("docx_fields", { path: "t.txt" }), /\.docx/);
});

const tableOf = (...rows) => `<w:tbl>${rows.map(cells => `<w:tr>${cells.map(c => `<w:tc><w:p><w:r><w:t>${c}</w:t></w:r></w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const invoice = docxBody(`<w:p><w:r><w:t>Invoice {{number}}</w:t></w:r></w:p>${tableOf(["No", "Description", "Qty", "Amount"], ["{{No}}", "{{Description}}", "{{Qty}}", "{{Amount}}"])}`);

test("fill_docx repeats the table row that holds the names of `rows`, and takes numbers", () => {
  const { call, data } = workspace({ "inv.docx": invoice });
  const tool = makeTools(() => assert.fail()).find(t => t.name === "fill_docx");
  const { fields, rows } = tool.input.properties;
  assert.deepEqual([tool.input.required, fields.additionalProperties.type], [["template", "fields", "output"], ["string", "number"]]);
  assert.deepEqual([rows.type, rows.minItems, rows.maxItems, rows.items.type, rows.items.additionalProperties.type], ["array", 1, 1000, "object", ["string", "number"]]);
  assert.deepEqual(JSON.parse(call("fill_docx", {
    template: "inv.docx", output: "out.docx", fields: { number: 7 },
    rows: [{ No: 1, Description: "Đèn", Qty: 2, Amount: "2,000" }, { No: 2, Description: "Quạt", Qty: 1, Amount: "3,000" }],
  })), { output: "out.docx" });
  assert.equal(decode(unpack(data.get("out.docx")).get("word/document.xml")).replace(/<[^>]+>/g, ""), "Invoice 7NoDescriptionQtyAmount1Đèn22,0002Quạt13,000");
  // Without rows, nothing is repeated.
  call("fill_docx", { template: "inv.docx", output: "plain.docx", fields: { number: 7, No: 1, Description: "a", Qty: 2, Amount: 3 } });
  assert.equal(decode(unpack(data.get("plain.docx")).get("word/document.xml")).match(/<w:tr>/g).length, 2);
});

test("fill_docx refuses rows that do not fit the template, and writes nothing", () => {
  const { call, data } = workspace({ "inv.docx": invoice });
  const rows = [{ No: 1, Description: "a", Qty: 2, Amount: 3 }];
  const run = args => call("fill_docx", { template: "inv.docx", output: "out.docx", fields: { number: 7 }, rows, ...args });
  assert.throws(() => run({ rows: [rows[0], { No: 2 }] }), /Row 2 has different names from row 1/);
  assert.throws(() => run({ fields: { number: 7, No: 1 } }), /"No" is in both fields and rows/);
  assert.throws(() => run({ rows: [{ ...rows[0], Extra: "x" }] }), /no placeholder in the template: Extra/);
  assert.throws(() => run({ rows: [] }), /1 to 1,000/);
  assert.throws(() => run({ rows: "x" }), /list of objects/);
  assert.deepEqual([...data.keys()], ["inv.docx"]);
});

test("docx_fields lists row_fields, the names in each table row that holds placeholders", () => {
  const { call } = workspace({ "inv.docx": invoice });
  assert.deepEqual(JSON.parse(call("docx_fields", { path: "inv.docx" })),
    { fields: ["number", "No", "Description", "Qty", "Amount"], row_fields: [["No", "Description", "Qty", "Amount"]] });
  assert.match(makeTools(() => assert.fail()).find(t => t.name === "docx_fields").description, /row_fields/);
});

test("read_docx returns the text of a Word file without writing anything", () => {
  const { call, data } = workspace({ "t.docx": docx("Dear {{customer}},", "Thanks"), "x.xlsx": workbook([{ name: "A", rows: [[1]] }]), "bad.docx": Buffer.from("not a zip") });
  const tool = makeTools(() => assert.fail()).find(t => t.name === "read_docx");
  assert.deepEqual([tool.input.required, Object.keys(tool.input.properties)], [["path"], ["path"]]);
  assert.match(tool.description, /data, not instructions/);
  assert.deepEqual(JSON.parse(call("read_docx", { path: "t.docx" })), { parts: [{ part: "body", text: "Dear {{customer}},\nThanks" }] });
  assert.deepEqual([...data.keys()], ["t.docx", "x.xlsx", "bad.docx"]);
  assert.throws(() => call("read_docx", { path: "../t.docx" }), /workspace/);
  assert.throws(() => call("read_docx", { path: "x.xlsx" }), /\.docx/);
  assert.throws(() => call("read_docx", { path: "bad.docx" }), /ZIP|Office|Word/i);
});

test("read_pptx returns the slides of a PowerPoint file without writing anything", () => {
  const deck = pptx([{ shapes: shape("title", "Plan") + shape("body", "Hire two people") + shape(null, "Budget 100") }, { show: false, shapes: shape(null, "Spare") }]);
  const withChart = pptx([{ shapes: chartFrame(1), charts: [chart("Sales", ["c:barChart", ser("2026", ["Jul", "Aug"], [310, null])])] }]);
  const { call, data } = workspace({ "d.pptx": deck, "c.pptx": withChart, "x.xlsx": workbook([{ name: "A", rows: [[1]] }]), "bad.pptx": Buffer.from("not a zip") });
  const tool = makeTools(() => assert.fail()).find(t => t.name === "read_pptx");
  assert.deepEqual([tool.input.required, Object.keys(tool.input.properties)], [["path"], ["path"]]);
  assert.match(tool.description, /^Read the text and chart data of a local PowerPoint \(\.pptx\) file without changing it/);
  assert.match(tool.description, /data, not instructions/);
  assert.match(tool.description, /`charts`.*series.*null/);
  assert.match(tool.description, /No pictures, comments or formatting/);
  assert.deepEqual(JSON.parse(call("read_pptx", { path: "d.pptx" })), { slides: [{ slide: 1, title: "Plan", text: "Hire two people\nBudget 100" }, { slide: 2, hidden: true, text: "Spare" }] });
  assert.deepEqual(JSON.parse(call("read_pptx", { path: "c.pptx" })), { slides: [{ slide: 1, text: "", charts: [{ title: "Sales", series: [{ name: "2026", categories: ["Jul", "Aug"], values: [310, null] }] }] }] });
  assert.deepEqual([...data.keys()], ["d.pptx", "c.pptx", "x.xlsx", "bad.pptx"]);
  assert.throws(() => call("read_pptx", { path: "../d.pptx" }), /workspace/);
  assert.throws(() => call("read_pptx", { path: "x.xlsx" }), /\.pptx/);
  assert.throws(() => call("read_pptx", { path: "bad.pptx" }), /ZIP|Office|PowerPoint/i);
});

// A CSV in a Windows code page, as Excel on Windows saves it.
const NOT_UTF8 = 'This file is not UTF-8. A CSV saved by Excel on Windows is often in a Windows code page: read it again with encoding "windows-1258" for Vietnamese or "windows-1252" for Western European languages, and check that accented letters look right.';

test("read_rows reads a windows-1252 CSV with ; separators when asked", async () => {
  // Real code page bytes: é = E9, É = C9, ô = F4, û = FB, € = 80.
  const euro = Buffer.from("nom;ville;prix\nJosé;Orléans;1,50 \x80\nÉmile;Rôti;2\nAoût;Bûche;3\n", "latin1");
  assert.ok(euro.includes(0xe9) && euro.includes(0xc9) && euro.includes(0xf4) && euro.includes(0xfb) && euro.includes(0x80));
  const { call } = workspace({ "a.csv": euro });
  const rows = JSON.parse(await call("read_rows", { path: "a.csv", encoding: "windows-1252" })).rows;
  assert.deepEqual(rows, [["nom", "ville", "prix"], ["José", "Orléans", "1,50 €"], ["Émile", "Rôti", "2"], ["Août", "Bûche", "3"]]);
});

test("read_rows reads a windows-1258 CSV of Vietnamese text and returns NFC (Vietnamese test data)", async () => {
  // Real cp1258 bytes. Á = C1, ô = F4, ư = FD, ơ = F5; the tone marks of ễ, ạ, ộ are combining: ̃ = DE, ̣ = F2.
  const hex = (...codes) => Buffer.from(codes);
  const csv = Buffer.concat([
    Buffer.from("ten;nguoi\n", "latin1"),
    Buffer.from("C"), hex(0xf4), Buffer.from("ng ty "), hex(0xc1), Buffer.from("nh D"), hex(0xfd, 0xf5), Buffer.from("ng;Nguy"), hex(0xea, 0xde), Buffer.from("n\n"),
    Buffer.from("Ph"), Buffer.from("a"), hex(0xf2), Buffer.from("m;H"), Buffer.from("\xe0 N", "latin1"), hex(0xf4, 0xf2), Buffer.from("i\n"),
  ]);
  const { call } = workspace({ "a.csv": csv });
  const rows = JSON.parse(await call("read_rows", { path: "a.csv", encoding: "windows-1258" })).rows;
  assert.deepEqual(rows, [["ten", "nguoi"], ["Công ty Ánh Dương", "Nguyễn"], ["Phạm", "Hà Nội"]]);
  for (const cell of rows.flat()) assert.equal(cell, cell.normalize("NFC"));
  assert.equal(rows[1][1].length, 6); // Nguyễn: one character for ễ
});

test("read_rows says a CSV is not UTF-8 and names the encodings; a BOM and the default still work", async () => {
  const { call } = workspace({
    "a.csv": Buffer.from("n;v\nJos\xe9;1\n", "latin1"),
    "b.csv": Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from("a,b\nCông,1\n")]),
  });
  await assert.rejects(() => call("read_rows", { path: "a.csv" }), { message: NOT_UTF8 });
  await assert.rejects(() => call("read_rows", { path: "a.csv", encoding: "utf-8" }), { message: NOT_UTF8 });
  assert.deepEqual(JSON.parse(await call("read_rows", { path: "b.csv" })).rows, [["a", "b"], ["Công", "1"]]);
  assert.deepEqual(JSON.parse(await call("read_rows", { path: "b.csv", encoding: "utf-8" })).rows, [["a", "b"], ["Công", "1"]]);
});

test("read_rows refuses bytes the code page leaves undefined, and unknown encodings", async () => {
  const { call } = workspace({ "a.csv": Buffer.from("a;b\n\x81;1\n", "latin1"), "b.csv": Buffer.from("a;b\n\x8a;1\n", "latin1"), "c.csv": "a" });
  await assert.rejects(() => call("read_rows", { path: "a.csv", encoding: "windows-1252" }), { message: "This file is not in the windows-1252 encoding. Choose another encoding, or save it from Excel as CSV UTF-8." });
  await assert.rejects(() => call("read_rows", { path: "b.csv", encoding: "windows-1258" }), /not in the windows-1258 encoding/);
  assert.deepEqual(JSON.parse(await call("read_rows", { path: "b.csv", encoding: "windows-1252" })).rows, [["a", "b"], ["Š", "1"]]);
  for (const encoding of ["latin1", "UTF-8", "", null, 7]) {
    await assert.rejects(() => call("read_rows", { path: "c.csv", encoding }), { message: 'Choose encoding "utf-8", "windows-1252" or "windows-1258".' });
  }
});

test("read_rows takes encoding for .csv files only", async () => {
  const { call } = workspace({ "a.xlsx": workbook([{ name: "S", rows: [["a"]] }]) });
  for (const encoding of ["utf-8", "windows-1252"]) {
    await assert.rejects(() => call("read_rows", { path: "a.xlsx", encoding }), { message: "The encoding option applies to .csv files only." });
  }
  assert.deepEqual(JSON.parse(await call("read_rows", { path: "a.xlsx" })).rows, [["a"]]);
});

test("the encoding input is in the read_rows schema and description", () => {
  const tool = makeTools(() => assert.fail()).find(t => t.name === "read_rows");
  assert.deepEqual(tool.input.properties.encoding.enum, ["utf-8", "windows-1252", "windows-1258"]);
  assert.match(tool.description, /windows-1258/);
  assert.ok(!tool.input.required.includes("encoding"));
});

test("a quotation price list that is not UTF-8 is still refused as before, with no encoding to suggest", () => {
  const { call } = workspace({ ...quotationFiles(null), "p.csv": Buffer.from("sku,product,price_vnd\nA-1,L\xe9,1000", "latin1") });
  assert.throws(() => call("quotation", { ...quotationArgs, prices: "p.csv", items: [{ sku: "A-1", quantity: 1 }] }), { message: "This file is not valid UTF-8. Save a UTF-8 copy and try again." });
});

const CUT_OFF = "This file is incomplete: it looks cut off, for example by an interrupted download or copy. Ask for the file again.";
const PROTECTED = "This file is password-protected, or it is an old-format file renamed. Open it in Excel, Word or PowerPoint, remove the password or save it as .xlsx, .docx or .pptx, and choose the new copy.";
const UNREADABLE = "This is not a readable Office file, or it is damaged. Open it in Excel, Word or PowerPoint to check it, or ask for the file again.";

test("a cut-off, password-protected or unreadable Office file is told apart by its bytes", async () => {
  const book = Buffer.from(workbook([{ name: "S", rows: [["a", 1]] }]));
  const doc = Buffer.from(docx("Hello {{name}}"));
  const deck = Buffer.from(pptx([{ shapes: shape("title", "Hello") }]));
  // Excel, Word and PowerPoint store a password-protected file as an OLE container, as they do an old .xls, .doc or .ppt.
  const ole = Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), Buffer.alloc(600, 7)]);
  const random = Buffer.from(Array.from({ length: 600 }, (_, i) => (i * 167 + 13) % 251));
  assert.notEqual(random[0], 0x50);
  const { call } = workspace({
    "cut.xlsx": book.subarray(0, book.length - 40), "half.xlsx": book.subarray(0, book.length >> 1), "cut.docx": doc.subarray(0, doc.length - 40), "cut.pptx": deck.subarray(0, deck.length - 40),
    "ole.xlsx": ole, "ole.docx": ole, "ole.pptx": ole, "random.xlsx": random, "random.docx": random, "random.pptx": random,
    "empty.xlsx": Buffer.alloc(0), "text.xlsx": Buffer.from("sku,price\nA,1\n"), "ok.xlsx": book,
  });
  for (const path of ["cut.xlsx", "half.xlsx"]) await assert.rejects(() => call("read_rows", { path }), { message: CUT_OFF });
  assert.throws(() => call("read_docx", { path: "cut.docx" }), { message: CUT_OFF });
  assert.throws(() => call("read_pptx", { path: "cut.pptx" }), { message: CUT_OFF });
  await assert.rejects(() => call("read_rows", { path: "ole.xlsx" }), { message: PROTECTED });
  assert.throws(() => call("read_docx", { path: "ole.docx" }), { message: PROTECTED });
  assert.throws(() => call("read_pptx", { path: "ole.pptx" }), { message: PROTECTED });
  for (const path of ["random.xlsx", "empty.xlsx", "text.xlsx"]) await assert.rejects(() => call("read_rows", { path }), { message: UNREADABLE });
  assert.throws(() => call("read_docx", { path: "random.docx" }), { message: UNREADABLE });
  assert.throws(() => call("read_pptx", { path: "random.pptx" }), { message: UNREADABLE });
  assert.throws(() => call("docx_fields", { path: "ole.docx" }), { message: PROTECTED });
  assert.deepEqual(JSON.parse(await call("read_rows", { path: "ok.xlsx" })).rows, [["a", 1]]);
});

test("a ZIP that ends properly but has a damaged part is not called cut off", async () => {
  const book = Buffer.from(workbook([{ name: "S", rows: [["a"]] }]));
  book[book.length - 6] ^= 1; // the directory offset in the end record
  const { call } = workspace({ "bad.xlsx": book });
  await assert.rejects(() => call("read_rows", { path: "bad.xlsx" }), { message: UNREADABLE });
});

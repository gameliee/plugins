import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { makeTools } from "../dev.openagentd/_tools.ts";
import { unpack } from "../dev.openagentd/_archive.ts";
import { decode } from "../dev.openagentd/_xml.ts";
import { docx, docxBody, workbook } from "./files.mjs";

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

test("only read_rows and docx_fields are read-only", () => {
  const tools = makeTools(() => assert.fail());
  assert.deepEqual(tools.map(t => t.name).sort(), ["docx_fields", "fill_docx", "quotation", "read_rows", "write_xlsx"]);
  assert.deepEqual(tools.filter(t => t.readOnly).map(t => t.name).sort(), ["docx_fields", "read_rows"]);
});

test("rejects non-workspace paths and unsupported extensions before accessing files", () => {
  const { call, data } = workspace();
  for (const path of ["/a.csv", "x/../a.csv", "a\\b.csv", "C:a.csv", "x\0.csv", "a.xlsm", 42]) {
    assert.throws(() => call("read_rows", { path }), /workspace|CSV/);
  }
  for (const output of ["../a.xlsx", "C:\\out.xlsx", "a.docx", "a.xlsm", "a.xlsx:stream.xlsx"]) {
    assert.throws(() => call("write_xlsx", { output, sheets: [{ name: "Data", rows: [[1]] }] }), /workspace|XLSX/);
  }
  assert.equal(data.size, 0);
});

test("an existing reply blocks the whole quotation before reading any input", () => {
  const { call, data } = workspace({ "reply.txt": "Keep" });
  assert.throws(() => call("quotation", {
    customer: "Sample Ltd", items: [{ sku: "A-1", quantity: 2 }], prices: "prices.xlsx", template: "sample.docx", reply_template: "letter.txt", output: "new.docx", reply: "reply.txt",
  }), /already exists/);
  assert.deepEqual([...data], [["reply.txt", "Keep"]]);
});

test("refuses to replace a document, including one that appears during processing", () => {
  const { call, files, data } = workspace({ "sample.docx": "Keep" });
  assert.throws(() => call("fill_docx", { template: "sample.docx", fields: { sku: "A" }, output: "sample.docx" }), /already exists/);
  files.exists = path => {
    const exists = data.has(path);
    data.set(path, "Keep");
    return exists;
  };
  assert.throws(() => call("write_xlsx", { output: "new.xlsx", sheets: [{ name: "Data", rows: [[1]] }] }), /already exists/);
  assert.deepEqual([...data.values()], ["Keep", "Keep"]);
});

test("checks decoded size even if a file one byte over 10 MiB has the same base64 length", () => {
  const { call } = workspace({ "prices.csv": Buffer.alloc(10 * 1024 * 1024 + 1) });
  assert.throws(() => call("read_rows", { path: "prices.csv" }), /10 MiB/);
});

test("returns selected CSV rows and writes literal text and numeric XLSX cells", () => {
  const { call, data } = workspace({ "prices.CSV": "sku,price\nA,4\nB,8" });
  const selected = call("read_rows", { path: "prices.CSV", start: 2, count: 1 });
  assert.deepEqual(JSON.parse(selected).rows, [["A", "4"]]);
  const rows = [["Product", "Unit price"], ["=1+2", 125000]];
  const output = "Quotes/prices.xlsx";
  assert.match(call("write_xlsx", { output, sheets: [{ name: "Prices", rows }] }), /prices\.xlsx/);
  assert.ok(data.get(output) instanceof Uint8Array);
  assert.deepEqual(JSON.parse(call("read_rows", { path: output })).rows, rows);
});

test("quotation takes the customer and a list of items, not a request file", () => {
  const quotation = makeTools(() => assert.fail()).find(t => t.name === "quotation");
  const { properties, required } = quotation.input;
  assert.deepEqual([...required].sort(), ["customer", "items", "output", "prices", "reply", "reply_template", "template"]);
  assert.ok(!("request" in properties));
  assert.deepEqual([properties.customer.type, properties.customer.minLength, properties.customer.maxLength], ["string", 1, 120]);
  assert.deepEqual([properties.items.type, properties.items.minItems, properties.items.maxItems], ["array", 1, 50]);
  assert.deepEqual(properties.items.items.required, ["sku", "quantity"]);
  assert.equal(properties.items.items.properties.quantity.minimum, 1);
  assert.match(quotation.description, /several/);
});

test("quotation checks the reply template's path and size, and its items before reading files", () => {
  const { call, data } = workspace({
    "p.csv": "sku,product,price_vnd\nA-1,Lamp,1000", "big.txt": Buffer.alloc(10 * 1024 * 1024 + 1),
  });
  const args = { customer: "Sample Ltd", items: [{ sku: "A-1", quantity: 2 }], prices: "p.csv", template: "t.docx", output: "o.docx", reply: "r.txt" };
  for (const reply_template of ["../letter.txt", "letter.docx"]) {
    assert.throws(() => call("quotation", { ...args, reply_template }), /workspace|TXT/);
  }
  assert.throws(() => call("quotation", { ...args, reply_template: "big.txt" }), /10 MiB/);
  assert.equal(data.size, 2);
});

const quotationFiles = (prices, template = docx("{{customer}} {{total}}")) => ({
  "letter.txt": readFileSync(new URL("../demo/reply-template.txt", import.meta.url)),
  "prices.xlsx": prices, "t.docx": template,
});
const quotationArgs = { customer: "Sample Trading Ltd", items: [{ sku: "DEN-01", quantity: 12 }], prices: "prices.xlsx", template: "t.docx", reply_template: "letter.txt", output: "o.docx", reply: "r.txt" };
const prices = [["sku", "product", "price_vnd"], ["DEN-01", "Lamp", 1000]];
const twoSheets = workbook([{ name: "Prices", rows: prices }, { name: "Old prices", rows: [["sku", "product", "price_vnd"], ["DEN-01", "Lamp", 900]] }]);

test("quotation asks which sheet holds the approved prices; read_rows reads the first visible one", () => {
  const { call, data } = workspace(quotationFiles(twoSheets));
  assert.throws(() => call("quotation", quotationArgs), /"Prices", "Old prices".*approved prices/s);
  assert.deepEqual([...data.keys()].sort(), ["letter.txt", "prices.xlsx", "t.docx"]);
  assert.deepEqual(JSON.parse(call("read_rows", { path: "prices.xlsx" })).rows, prices);
  assert.throws(() => call("quotation", { ...quotationArgs, sheet: "Missing" }), /"Prices", "Old prices"/);
  call("quotation", { ...quotationArgs, sheet: "Old prices" });
  assert.match(Buffer.from(data.get("r.txt")).toString(), /12 x 900 VND = 10,800 VND/);
});

test("read_rows lists the worksheets of an XLSX, marks hidden ones, and leaves CSV without a list", () => {
  const book = workbook([
    { name: "Chart", kind: "chartsheet" }, { name: "Prices", rows: prices },
    { name: "Old", state: "hidden" }, { name: "Secret", state: "veryHidden" },
  ]);
  const { call } = workspace({ "prices.xlsx": book, "prices.csv": "sku\nA" });
  const result = JSON.parse(call("read_rows", { path: "prices.xlsx" }));
  assert.deepEqual(result.rows, prices);
  assert.deepEqual(result.sheets, [{ name: "Prices" }, { name: "Old", hidden: true }, { name: "Secret", hidden: true }]);
  assert.ok(!("hidden" in result.sheets[0]));
  // Reading a different sheet still lists all of them.
  assert.equal(JSON.parse(call("read_rows", { path: "prices.xlsx", sheet: "Old" })).sheets.length, 3);
  assert.deepEqual(JSON.parse(call("read_rows", { path: "prices.csv" })), { rows: [["sku"], ["A"]] });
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
  assert.deepEqual([tool.input.required, Object.keys(tool.input.properties)], [["template"], ["template"]]);
  assert.deepEqual(JSON.parse(call("docx_fields", { template: "t.docx" })),
    { fields: ["customer", "total"], item_fields: ["sku", "product", "quantity", "unit_price", "amount"] });
  assert.deepEqual(JSON.parse(call("docx_fields", { template: "plain.docx" })), { fields: ["contact_name"] });
  assert.deepEqual([...data.keys()], ["t.docx", "plain.docx"]);
  assert.throws(() => call("docx_fields", { template: "../t.docx" }), /workspace/);
  assert.throws(() => call("docx_fields", { template: "t.txt" }), /DOCX/);
});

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

test("only read_rows, read_docx and docx_fields are read-only", () => {
  const tools = makeTools(() => assert.fail());
  assert.deepEqual(tools.map(t => t.name).sort(), ["docx_fields", "fill_docx", "quotation", "read_docx", "read_rows", "write_xlsx"]);
  assert.deepEqual(tools.filter(t => t.readOnly).map(t => t.name).sort(), ["docx_fields", "read_docx", "read_rows"]);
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
  assert.throws(() => call("docx_fields", { path: "a.txt" }), /^Error: Choose a \.docx file\.$/);
  assert.throws(() => call("fill_docx", { template: "a.docx", fields: { sku: "A" }, output: "a.pdf" }), /^Error: Choose a \.docx file\.$/);
  await assert.rejects(() => call("write_xlsx", { output: "a.csv", sheets: [{ name: "Data", rows: [[1]] }] }), /^Error: Choose a \.xlsx file\.$/);
});

test("an old .xls or .doc file is named as the old format, with how to convert it", async () => {
  const { call, data } = workspace({ "old.xls": "x", "OLD.XLS": "x", "old.doc": "x" });
  const xls = /^Error: Choose a \.xlsx or \.csv file\. A \.xls file is the old Excel 97–2003 format: open it in Excel or Numbers, save it as \.xlsx and choose that file\.$/;
  const doc = /^Error: Choose a \.docx file\. A \.doc file is the old Word 97–2003 format: open it in Word or Pages, save it as \.docx and choose that file\.$/;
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
  assert.equal(data.size, 3);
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
    assert.throws(() => call("quotation", { ...args, reply_template }), /workspace|\.txt/);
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
    { fields: ["customer", "total"], item_fields: ["sku", "product", "quantity", "unit_price", "amount"] });
  assert.deepEqual(JSON.parse(call("docx_fields", { path: "plain.docx" })), { fields: ["contact_name"] });
  assert.deepEqual([...data.keys()], ["t.docx", "plain.docx"]);
  assert.throws(() => call("docx_fields", { path: "../t.docx" }), /workspace/);
  assert.throws(() => call("docx_fields", { path: "t.txt" }), /\.docx/);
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

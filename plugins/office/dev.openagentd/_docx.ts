import { pack, unpack } from "./_archive.ts";
import { decode, encode, escape, parse } from "./_xml.ts";

const MAX_VALUE = 2000;
const PLACEHOLDER = /\{\{([a-z_][a-z0-9_]*)\}\}/g;
const PART = /^word\/(document|(header|footer)\d*)\.xml$/;

type Run = { open: number; start: number; end: number; attrs: Record<string, string>; name: string; text: string };
type Edit = { from: number; to: number; text: string };
type Fields = Record<string, string>;
type Paragraph = { runs: Run[]; tracked: boolean; marks: string; breaks: number[]; rows: number[]; matches: Match[] };
type Match = { s: number; e: number; name: string };

// What a fill needs to remember across the parts of one document.
type Fill = {
  scan: boolean; // only list the placeholders: any name is known and is filled with "x", and item rows are not checked
  fields: Fields;
  items: Fields[] | null; // one entry per repeated table row
  itemNames: Set<string>;
  used: Set<string>; // fields used outside the item row
  rowUsed: Set<string>;
  missing: Set<string>;
  itemRows: number;
};

function checkFields(fields: Record<string, string>): void {
  for (const [name, value] of Object.entries(fields)) {
    if (typeof value !== "string") throw new Error(`The value for field "${name}" must be text.`);
    if (value.trim() === "") throw new Error(`The value for field "${name}" is empty. Fill it in and try again.`);
    if (value.length > MAX_VALUE) throw new Error(`The value for field "${name}" is longer than ${MAX_VALUE} characters.`);
    // A line break (\n) is allowed. It becomes a line break in Word.
    if (/[\x00-\x09\x0b-\x1f\x7f]/.test(value)) throw new Error(`The value for field "${name}" has a control character. Use plain text; a line break (\\n) is fine.`);
    if (value.includes("{{") || value.includes("}}")) throw new Error(`The value for field "${name}" contains "{{" or "}}", which looks like a placeholder.`);
  }
}

// The edits that put one set of values into one paragraph's runs.
function paragraphEdits({ runs, matches }: Paragraph, value: (name: string) => string): Edit[] {
  const edits: Edit[] = [];
  let a = 0;
  for (const run of runs) {
    const b = a + run.text.length;
    // Text between line breaks that came from a value; breaks in the template itself are left alone.
    const lines = [""];
    let pos = a;
    let touched = false;
    for (const m of matches) {
      if (m.e <= a || m.s >= b) continue;
      touched = true;
      lines[lines.length - 1] += run.text.slice(pos - a, Math.max(m.s, a) - a);
      if (m.s >= a) {
        const [first, ...more] = value(m.name).split("\n");
        lines[lines.length - 1] += first;
        lines.push(...more);
      }
      pos = Math.min(m.e, b);
    }
    if (touched) {
      lines[lines.length - 1] += run.text.slice(pos - a);
      // Each later line is its own w:t after a w:br, in the same run so the formatting stays.
      const split = `</${run.name}><${run.name.replace(/t$/, "br")}/><${run.name} xml:space="preserve">`;
      edits.push({ from: run.start, to: run.end, text: lines.map(escape).join(split) });
      if (/^\s|\s$/.test(lines[0]) && !("xml:space" in run.attrs)) {
        const at = run.open + 1 + run.name.length;
        edits.push({ from: at, to: at, text: ' xml:space="preserve"' });
      }
    }
    a = b;
  }
  return edits;
}

// Edits never overlap, so applying them from the end keeps the earlier offsets valid.
function apply(text: string, base: number, edits: Edit[]): string {
  edits.sort((x, y) => y.from - x.from || y.to - x.to);
  for (const e of edits) text = text.slice(0, e.from - base) + e.text + text.slice(e.to - base);
  return text;
}

function fillPart(xml: string, fill: Fill, label: string): string {
  const { fields, items, itemNames, missing, scan } = fill;
  const stack: Run[][] = [];
  const paragraphs: Paragraph[] = [];
  const trackedStack: boolean[] = [];
  const breakStack: number[][] = [];
  const rowsOfParagraph: number[][] = [];
  const rows: { start: number; end: number }[] = [];
  const rowStack: number[] = [];
  const open: string[] = [];
  let current: Run | null = null;
  let deleted = "";
  let inDelText = false;
  parse(xml, {
    open(name, attrs, end) {
      if (name === "w:altChunk") throw new Error("This document embeds other content (altChunk), which is not supported.");
      // A run holds text (w:t) and its formatting (w:rPr). Anything else directly in it, such as a
      // tab, a special hyphen, a symbol or a picture, splits the text around it. The page-break
      // marker Word caches while it lays out pages is not content.
      const inRun = open[open.length - 1] === "w:r" && name !== "w:t" && name !== "w:rPr" && name !== "w:lastRenderedPageBreak";
      open.push(name);
      if (inRun && stack.length) {
        breakStack[breakStack.length - 1].push(stack[stack.length - 1].reduce((n, r) => n + r.text.length, 0));
      }
      if (name === "w:tr") { rowStack.push(rows.push({ start: xml.lastIndexOf("<", end - 1), end }) - 1); }
      else if (name === "w:p") { stack.push([]); trackedStack.push(false); breakStack.push([]); rowsOfParagraph.push([...rowStack]); deleted = ""; }
      else if ((name === "w:ins" || name === "w:del") && trackedStack.length) trackedStack[trackedStack.length - 1] = true;
      else if (name === "w:t" && stack.length) {
        current = { open: xml.lastIndexOf("<", end - 1), start: end, end, attrs, name, text: "" };
      } else if (name === "w:delText") inDelText = true;
    },
    text(value) {
      if (current) current.text += value;
      else if (inDelText) deleted += value;
    },
    close(name, end) {
      open.pop();
      if (name === "w:t" && current) {
        // <w:t/> closes where it opened; otherwise the end tag may contain spaces.
        current.end = end === current.start ? end : xml.lastIndexOf("<", end - 1);
        stack[stack.length - 1].push(current);
        current = null;
      } else if (name === "w:delText") inDelText = false;
      else if (name === "w:tr") rows[rowStack.pop()!].end = end;
      else if (name === "w:p" && stack.length) {
        paragraphs.push({ runs: stack.pop()!, tracked: trackedStack.pop()!, marks: deleted, breaks: breakStack.pop()!, rows: rowsOfParagraph.pop()!, matches: [] });
        deleted = "";
      }
    },
  });

  const found: Paragraph[] = [];
  for (const paragraph of paragraphs) {
    const { runs, tracked, marks, breaks } = paragraph;
    const full = runs.map(r => r.text).join("");
    if (!full.includes("{{") && !full.includes("}}") && !marks.includes("{{") && !marks.includes("}}")) continue;
    if (tracked) throw new Error(`A placeholder in ${label} is inside tracked changes. Accept or reject all changes in Word and try again.`);
    const matches = paragraph.matches;
    for (const m of full.matchAll(PLACEHOLDER)) {
      const name = m[1];
      if (!scan && !Object.prototype.hasOwnProperty.call(fields, name) && !itemNames.has(name)) { missing.add(name); continue; }
      if (breaks.some(b => b > m.index! && b < m.index! + m[0].length)) {
        throw new Error(`The placeholder {{${name}}} in ${label} has a tab or line break, or another non-text item such as a special hyphen, symbol or picture, inside it. Retype it as plain text without that item and try again.`);
      }
      matches.push({ s: m.index!, e: m.index! + m[0].length, name });
    }
    const cleaned = full.replace(PLACEHOLDER, "");
    if (cleaned.includes("{{") || cleaned.includes("}}")) {
      if (matches.length === 0 && missing.size) continue;
      throw new Error(`A placeholder in ${label} is incomplete or not a valid name ("{{" and "}}" must enclose a name such as sku). Fix the template and try again.`);
    }
    if (matches.length) found.push(paragraph);
  }

  // The table row that holds an item placeholder is the item row. Its copies are made below.
  const itemRows = new Set<number>();
  for (const paragraph of found) {
    const item = paragraph.matches.find(m => itemNames.has(m.name));
    if (!item) continue;
    if (!paragraph.rows.length) {
      if (scan) continue;
      throw new Error(`The item field {{${item.name}}} in ${label} is not in a table row. Put the item fields (${[...itemNames].map(n => `{{${n}}}`).join(", ")}) in one table row of the template; that row is repeated for each item.`);
    }
    itemRows.add(paragraph.rows[paragraph.rows.length - 1]);
  }
  fill.itemRows += itemRows.size;
  if (fill.itemRows > 1 && !scan) {
    throw new Error("The template has more than one table row with item fields. Keep the item fields in one table row; it is repeated for each item.");
  }

  const edits: Edit[] = [];
  const rowParagraphs = new Map<number, Paragraph[]>();
  for (const paragraph of found) {
    const owner = paragraph.rows.find(r => itemRows.has(r));
    if (owner === undefined) {
      for (const m of paragraph.matches) fill.used.add(m.name);
      edits.push(...paragraphEdits(paragraph, name => fields[name] ?? "x"));
    } else {
      for (const m of paragraph.matches) fill.rowUsed.add(m.name);
      rowParagraphs.set(owner, [...(rowParagraphs.get(owner) ?? []), paragraph]);
    }
  }
  for (const [index, inside] of rowParagraphs) {
    const { start, end } = rows[index];
    const copies = items!.map(item => {
      const values = { ...fields, ...item };
      return apply(xml.slice(start, end), start, inside.flatMap(paragraph => paragraphEdits(paragraph, name => values[name] ?? "x")));
    });
    edits.push({ from: start, to: end, text: copies.join("") });
  }
  return edits.length ? apply(xml, 0, edits) : xml;
}

// The checks and the walk over the parts that filling and listing share. Returns the parts, filled
// unless `fill.scan` is set.
function walk(bytes: Uint8Array, fill: Fill): Map<string, Uint8Array> {
  const parts = unpack(bytes);
  const types = parts.get("[Content_Types].xml");
  const document = parts.get("word/document.xml");
  if (!types || !document || !decode(types).includes("wordprocessingml.document.main+xml")) {
    throw new Error("This is not a Word (.docx) document. Save the template as .docx and try again.");
  }
  if (decode(types).includes("macroEnabled")) throw new Error("Macro-enabled documents are not supported.");
  for (const path of parts.keys()) {
    if (path.startsWith("_xmlsignatures/")) throw new Error("This document is digitally signed. Filling it would break the signature.");
    if (/vbaProject/i.test(path)) throw new Error("This document contains macros, which are not supported.");
  }
  const settings = parts.get("word/settings.xml");
  if (settings && decode(settings).includes("documentProtection")) {
    throw new Error("This document is protected. Remove the protection in Word and try again.");
  }

  const out = new Map(parts);
  // The body first, so that listed fields come in the order a reader meets them.
  const ordered = [...parts].sort(([a], [b]) => Number(b === "word/document.xml") - Number(a === "word/document.xml"));
  for (const [path, data] of ordered) {
    if (!PART.test(path)) {
      // A placeholder left in a part this tool does not fill would reach the
      // customer unfilled. Join the text across runs before looking.
      if (/^word\/.*\.xml$/.test(path) && decode(data).replace(/<[^>]*>/g, "").includes("{{")) {
        throw new Error(`The template has a placeholder in ${path}, such as a footnote or comment, which is not filled. Move it into the main text, a table, a header or a footer.`);
      }
      continue;
    }
    const xml = decode(data);
    const filled = fillPart(xml, fill, path);
    if (filled !== xml) out.set(path, encode(filled));
  }
  if (fill.missing.size) {
    throw new Error(`The template has placeholders with no field value: ${[...fill.missing].map(n => `{{${n}}}`).join(", ")}. Add these fields and try again.`);
  }

  // Placeholders outside w:t (field codes, link targets, hidden parts) are never filled.
  for (const [path, data] of out) {
    if (!/^(word|customXml|docProps)\/.*\.(xml|rels|vml)$/i.test(path)) continue;
    for (let i = 0; i + 1 < data.length; i++) {
      if (data[i] === 0x7b && data[i + 1] === 0x7b) {
        const where = path.startsWith("docProps/") ? "in the document properties (File > Info > Properties in Word)"
          : path.startsWith("customXml/") ? "in data linked to a content control" : "";
        throw new Error(where
          ? `The template has a placeholder ${where} (${path}), which is not filled. Remove it there and put it in the main text, a table, a header or a footer.`
          : `The template has a placeholder in ${path} (for example in a link address or field code), which is not filled. Move it into the main text, a table, a header or a footer.`);
      }
    }
  }
  return out;
}

// By default every field must appear in the template. `required` names the only fields that must,
// outside the item row; the others may go unused.
// `items` gives one set of values per item. The table row that holds an item placeholder is
// repeated for each of them, in order.
export function fillDocx(bytes: Uint8Array, fields: Fields, options: { required?: string[]; items?: Fields[] } = {}): Uint8Array {
  checkFields(fields);
  const items = options.items ?? null;
  if (items) {
    if (!items.length) throw new Error("Give at least one item to repeat in the table row.");
    items.forEach(checkFields);
  }
  const fill: Fill = {
    scan: false, fields, items, itemNames: new Set(items ? Object.keys(items[0]) : []),
    used: new Set(), rowUsed: new Set(), missing: new Set(), itemRows: 0,
  };
  const out = walk(bytes, fill);
  for (const name of options.required ?? []) {
    if (!fill.used.has(name)) {
      throw new Error(`The template must include {{${name}}}. Add {{${name}}} to the text of the Word template (a paragraph, a table cell, a header or a footer) and try again.`);
    }
  }
  const unused = options.required ? [] : Object.keys(fields).filter(name => !fill.used.has(name) && !fill.rowUsed.has(name));
  if (unused.length) {
    throw new Error(`These fields have no placeholder in the template: ${unused.join(", ")}. Add the placeholder or remove the field.`);
  }
  return pack(out);
}

// The placeholder names of a template, each once, in the order they first appear: `fields` outside
// the item row, `item_fields` inside it. A row is the item row when it holds one of `itemNames`.
// The same templates are refused as when filling, except that item names outside a table row are
// ordinary fields here.
export function docxFields(bytes: Uint8Array, itemNames: string[]): { fields: string[]; item_fields?: string[] } {
  const fill: Fill = { scan: true, fields: {}, items: [{}], itemNames: new Set(itemNames), used: new Set(), rowUsed: new Set(), missing: new Set(), itemRows: 0 };
  walk(bytes, fill);
  return fill.itemRows ? { fields: [...fill.used], item_fields: [...fill.rowUsed] } : { fields: [...fill.used] };
}

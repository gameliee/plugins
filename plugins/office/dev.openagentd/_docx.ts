import { refuseActive } from "./_active.ts";
import { pack, unpack } from "./_archive.ts";
import { chartSize, chartsOf, type Chart } from "./_chart.ts";
import { listed, shown } from "./_names.ts";
import { decode, encode, escape, parseNs } from "./_xml.ts";

const MAX_VALUE = 2000;
const MAX_NAME = 64;
const PART = /^word\/(document|(header|footer)\d*)\.xml$/;

// Everything between a pair of braces. The text is a valid name only if `placeholderName` accepts it.
export const PLACEHOLDER = /\{\{([^{}]*)\}\}/g;
// A name is letters, digits and combining marks (accents typed as separate characters), with single
// spaces, _ or - between them. Spaces at the ends inside the braces are ignored. The case is kept,
// and the name is returned in composed form (NFC), so the way an accent is stored never matters.
const WORD = "[\\p{L}\\p{N}\\p{M}]+";
const NAME = new RegExp(`^${WORD}(?:[ _-]${WORD})*$`, "u");

export function placeholderName(inner: string): string | null {
  // Not a regular expression: a long run of spaces inside the braces would take quadratic time.
  const composed = inner.normalize("NFC");
  let a = 0, b = composed.length;
  while (a < b && composed[a] === " ") a++;
  while (b > a && composed[b - 1] === " ") b--;
  const name = composed.slice(a, b);
  return name.length <= MAX_NAME && NAME.test(name) ? name : null;
}

// At most 40 characters of the text, quoted, for a message.
export function quoted(text: string): string {
  return `"${text.length > 40 ? `${text.slice(0, 40)}…` : text}"`;
}

export function invalidName(raw: string, where: string): Error {
  return new Error(`The placeholder ${quoted(raw)} in ${where} is not a valid name. Use letters, digits, spaces, _ or -, such as {{contact_name}}.${raw.length > MAX_NAME + 4 ? ` A name has at most ${MAX_NAME} characters.` : ""}`);
}

// The text of some XML with its tags cut out, as `replace(/<[^>]*>/g, "")` gives it, but linear in the length on
// input such as "<<<<": that pattern rescans the rest of the text from every "<".
function withoutTags(xml: string): string {
  let out = "", i = 0;
  for (;;) {
    const a = xml.indexOf("<", i);
    if (a < 0) return out + xml.slice(i);
    const b = xml.indexOf(">", a);
    if (b < 0) return out + xml.slice(i);
    out += xml.slice(i, a);
    i = b + 1;
  }
}

// The first "{{" with no "}}" to close it, or "}}" with no "{{" before it, outside the complete
// placeholders of the text; null when every brace pair is complete.
export function strayBraces(text: string, where: string): Error | null {
  let pos = 0;
  for (const m of [...text.matchAll(PLACEHOLDER), { index: text.length, 0: "" }]) {
    const gap = text.slice(pos, m.index);
    const at = gap.search(/\{\{|\}\}/);
    if (at >= 0) {
      const i = pos + at;
      return text.startsWith("{{", i)
        ? new Error(`The placeholder ${quoted(text.slice(i))} in ${where} is incomplete. End it with }} and use only a name inside, such as {{contact_name}}.`)
        : new Error(`The text ${quoted(text.slice(Math.max(0, i - 38), i + 2))} in ${where} has no {{ before it. Start the placeholder with {{, such as {{contact_name}}.`);
    }
    pos = m.index! + m[0].length;
  }
  return null;
}

// `split` is what goes between two lines of a value that has a line break, when it is not the Word one.
export type Run = { open: number; start: number; end: number; attrs: Record<string, string>; name: string; text: string; split?: string };
export type Edit = { from: number; to: number; text: string };
export type Fields = Record<string, string>;
export type Values = Record<string, string | number>;
export type Match = { s: number; e: number; name: string };
type Paragraph = { runs: Run[]; tracked: boolean; marks: string; breaks: number[]; rows: number[]; matches: Match[] };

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
  rowLists: string[][]; // when scanning: the names in each table row that holds placeholders
};

// The same fields with their names in composed form and numbers as text. Two names that differ only
// in how an accent is stored are one name, and are refused.
export function composeNames(fields: Values): Fields {
  const out: Fields = {};
  const given = new Map<string, string>();
  for (const [name, value] of Object.entries(fields)) {
    const composed = name.normalize("NFC");
    if (given.has(composed)) throw new Error(`The field names ${quoted(given.get(composed)!)} and ${quoted(name)} are the same name; only the way an accent is stored differs. Give it once.`);
    given.set(composed, name);
    out[composed] = typeof value === "number" && Number.isFinite(value) ? String(value) : value as string;
  }
  return out;
}

export function checkFields(fields: Record<string, string>): void {
  for (const [name, value] of Object.entries(fields)) {
    if (placeholderName(name) !== name) throw new Error(`The field name ${quoted(name)} is not valid. Use letters, digits, spaces, _ or -, such as contact_name.${name.length > MAX_NAME ? ` A name has at most ${MAX_NAME} characters.` : ""}`);
    if (typeof value !== "string") throw new Error(`The value for field "${shown(name)}" must be text or a number.`);
    if (value.trim() === "") throw new Error(`The value for field "${shown(name)}" is empty. Fill it in and try again.`);
    if (value.length > MAX_VALUE) throw new Error(`The value for field "${shown(name)}" is longer than ${MAX_VALUE} characters.`);
    // A line break (\n) is allowed. It becomes a line break in the document.
    if (/[\x00-\x09\x0b-\x1f\x7f]/.test(value)) throw new Error(`The value for field "${shown(name)}" has a control character. Use plain text; a line break (\\n) is fine.`);
    if (value.includes("{{") || value.includes("}}")) throw new Error(`The value for field "${shown(name)}" contains "{{" or "}}", which looks like a placeholder.`);
  }
}

// The edits that put one set of values into one paragraph's runs.
export function paragraphEdits({ runs, matches }: { runs: Run[]; matches: Match[] }, value: (name: string) => string): Edit[] {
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
      const split = run.split ?? `</${run.name}><${run.name.replace(/t$/, "br")}/><${run.name} xml:space="preserve">`;
      edits.push({ from: run.start, to: run.end, text: lines.map(escape).join(split) });
      if (run.split === undefined && /^\s|\s$/.test(lines[0]) && !("xml:space" in run.attrs)) {
        const at = run.open + 1 + run.name.length;
        edits.push({ from: at, to: at, text: ' xml:space="preserve"' });
      }
    }
    a = b;
  }
  return edits;
}

// Edits never overlap, so one pass over them in order builds the result.
export function apply(text: string, base: number, edits: Edit[]): string {
  edits.sort((x, y) => x.from - y.from || x.to - y.to);
  const out: string[] = [];
  let pos = 0;
  for (const e of edits) {
    if (e.from - base < pos || e.to < e.from) throw new Error("This document could not be filled safely. Simplify the template and try again.");
    out.push(text.slice(pos, e.from - base), e.text);
    pos = e.to - base;
  }
  out.push(text.slice(pos));
  return out.join("");
}

function fillPart(xml: string, fill: Fill, label: string): string {
  const { fields, items, itemNames, missing, scan } = fill;
  const stack: Run[][] = [];
  const lengthStack: number[] = []; // the text length of each paragraph's runs so far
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
  parseNs(xml, {
    open(name, attrs, end, raw) {
      if (name === "w:altChunk") throw new Error("This document embeds other content (altChunk), which is not supported.");
      // A run holds text (w:t) and its formatting (w:rPr). Anything else directly in it, such as a
      // tab, a special hyphen, a symbol or a picture, splits the text around it. The page-break
      // marker Word caches while it lays out pages is not content.
      const inRun = open[open.length - 1] === "w:r" && name !== "w:t" && name !== "w:rPr" && name !== "w:lastRenderedPageBreak";
      open.push(name);
      if (inRun && stack.length) {
        breakStack[breakStack.length - 1].push(lengthStack[lengthStack.length - 1]);
      }
      if (name === "w:tr") { rowStack.push(rows.push({ start: xml.lastIndexOf("<", end - 1), end }) - 1); }
      else if (name === "w:p") { stack.push([]); lengthStack.push(0); trackedStack.push(false); breakStack.push([]); rowsOfParagraph.push([...rowStack]); deleted = ""; }
      else if ((name === "w:ins" || name === "w:del" || name === "w:moveFrom" || name === "w:moveTo") && trackedStack.length) trackedStack[trackedStack.length - 1] = true;
      else if (name === "w:t" && stack.length) {
        current = { open: xml.lastIndexOf("<", end - 1), start: end, end, attrs, name: raw, text: "" };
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
        lengthStack[lengthStack.length - 1] += current.text.length;
        current = null;
      } else if (name === "w:delText") inDelText = false;
      else if (name === "w:tr") rows[rowStack.pop()!].end = end;
      else if (name === "w:p" && stack.length) {
        lengthStack.pop();
        paragraphs.push({ runs: stack.pop()!, tracked: trackedStack.pop()!, marks: deleted, breaks: breakStack.pop()!, rows: rowsOfParagraph.pop()!, matches: [] });
        deleted = "";
      }
    },
  }, false); // a placeholder is filled in every copy of an mc:AlternateContent

  const found: Paragraph[] = [];
  for (const paragraph of paragraphs) {
    const { runs, tracked, marks, breaks } = paragraph;
    const full = runs.map(r => r.text).join("");
    if (!full.includes("{{") && !full.includes("}}") && !marks.includes("{{") && !marks.includes("}}")) continue;
    if (tracked) throw new Error(`A placeholder in ${label} is inside tracked changes. Accept or reject all changes in Word and try again.`);
    const matches = paragraph.matches;
    let next = 0; // the first break that is after the placeholders so far; both lists are in order
    for (const m of full.matchAll(PLACEHOLDER)) {
      const name = placeholderName(m[1]);
      if (name === null) throw invalidName(m[0], label);
      if (!scan && !Object.prototype.hasOwnProperty.call(fields, name) && !itemNames.has(name)) { missing.add(name); continue; }
      while (next < breaks.length && breaks[next] <= m.index!) next++;
      if (next < breaks.length && breaks[next] < m.index! + m[0].length) {
        throw new Error(`The placeholder {{${shown(name)}}} in ${label} has a tab or line break, or another non-text item such as a special hyphen, symbol or picture, inside it. Retype it as plain text without that item and try again.`);
      }
      matches.push({ s: m.index!, e: m.index! + m[0].length, name });
    }
    const stray = strayBraces(full, label);
    if (stray) throw stray;
    if (matches.length) found.push(paragraph);
  }

  // The table row that holds an item placeholder is the item row. Its copies are made below.
  const itemRows = new Set<number>();
  for (const paragraph of found) {
    const item = paragraph.matches.find(m => itemNames.has(m.name));
    if (!item) continue;
    if (!paragraph.rows.length) {
      if (scan) continue;
      throw new Error(`The row field {{${shown(item.name)}}} in ${label} is not in a table row. Put the row fields (${listed(itemNames, n => `{{${shown(n)}}}`)}) in one table row of the template; that row is repeated for each entry of the list.`);
    }
    itemRows.add(paragraph.rows[paragraph.rows.length - 1]);
  }
  fill.itemRows += itemRows.size;
  if (fill.itemRows > 1 && !scan) {
    throw new Error("The template has more than one table row with row fields. Keep the row fields in one table row; it is repeated for each entry of the list.");
  }

  if (scan) {
    const byRow = new Map<number, Set<string>>();
    for (const { rows: at, matches } of found) {
      if (!at.length) continue;
      const names = byRow.get(at[at.length - 1]) ?? new Set<string>();
      for (const m of matches) names.add(m.name);
      byRow.set(at[at.length - 1], names);
    }
    for (const [, names] of [...byRow].sort((a, b) => a[0] - b[0])) fill.rowLists.push([...names]);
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
function openDocx(bytes: Uint8Array): { parts: Map<string, Uint8Array>; types: string } {
  const parts = unpack(bytes);
  const types = parts.get("[Content_Types].xml");
  if (!types || !parts.has("word/document.xml") || !decode(types).includes("wordprocessingml.document.main+xml")) {
    throw new Error("This is not a Word (.docx) document. Save the template as .docx and try again.");
  }
  return { parts, types: decode(types) };
}

function walk(bytes: Uint8Array, fill: Fill): Map<string, Uint8Array> {
  const { parts, types } = openDocx(bytes);
  if (types.includes("macroEnabled")) throw new Error("Macro-enabled documents are not supported.");
  refuseActive(parts, "Word");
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
      if (/^word\/.*\.xml$/.test(path) && withoutTags(decode(data)).includes("{{")) {
        throw new Error(`The template has a placeholder in ${path}, such as a footnote or comment, which is not filled. Move it into the main text, a table, a header or a footer.`);
      }
      continue;
    }
    const xml = decode(data);
    const label = path.startsWith("word/header") ? "a header" : path.startsWith("word/footer") ? "a footer" : "the body";
    const filled = fillPart(xml, fill, label);
    if (filled !== xml) out.set(path, encode(filled));
  }
  if (fill.missing.size) {
    throw new Error(`The template has placeholders with no field value: ${listed(fill.missing, n => `{{${shown(n)}}}`)}. Add these fields and try again.`);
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

const MAX_ROWS = 1000;

// The values of the rows of a list: 1 to 1,000 objects, each with the same names. Every name is checked
// like a field.
function checkRows(given: unknown): Fields[] {
  if (!Array.isArray(given) || given.length < 1 || given.length > MAX_ROWS) throw new Error(`Give rows as a list of objects, 1 to ${MAX_ROWS.toLocaleString("en-US")} of them.`);
  const rows = given.map((row: unknown, i) => {
    if (typeof row !== "object" || row === null || Array.isArray(row)) throw new Error(`Row ${i + 1} must be an object of names and values.`);
    return composeNames(row as Values);
  });
  const names = Object.keys(rows[0]);
  if (!names.length) throw new Error("Row 1 has no names. Give each row the names of the placeholders in the table row.");
  const differs = rows.findIndex(row => Object.keys(row).length !== names.length || names.some(name => !Object.hasOwn(row, name)));
  if (differs > 0) throw new Error(`Row ${differs + 1} has different names from row 1. Every row needs the same names: ${listed(names)}.`);
  rows.forEach(checkFields);
  return rows;
}

// By default every field must appear in the template. `required` names the only fields that must,
// outside the repeated row; the others may go unused.
// `items` gives one set of values per entry of a list. The table row that holds one of their names is
// repeated for each of them, in order, and is filled from it. A name is in `given` or in `items`, not both.
export function fillDocx(bytes: Uint8Array, given: Values, options: { required?: string[]; items?: Values[] } = {}): Uint8Array {
  const fields = composeNames(given);
  checkFields(fields);
  const items = options.items === undefined ? null : checkRows(options.items);
  const itemNames = items ? Object.keys(items[0]) : [];
  const both = itemNames.find(name => Object.hasOwn(fields, name));
  if (both !== undefined) throw new Error(`"${both}" is in both fields and rows. Give it in one of them.`);
  const fill: Fill = {
    scan: false, fields, items, itemNames: new Set(itemNames),
    used: new Set(), rowUsed: new Set(), missing: new Set(), itemRows: 0, rowLists: [],
  };
  const out = walk(bytes, fill);
  for (const name of options.required ?? []) {
    if (!fill.used.has(name)) {
      throw new Error(`The template must include {{${name}}}. Add {{${name}}} to the text of the Word template (a paragraph, a table cell, a header or a footer) and try again.`);
    }
  }
  const unused = options.required ? [] : Object.keys(fields).filter(name => !fill.used.has(name) && !fill.rowUsed.has(name));
  if (unused.length) {
    throw new Error(`These fields have no placeholder in the template: ${listed(unused)}. Add the placeholder or remove the field.`);
  }
  const unusedRows = options.required ? [] : itemNames.filter(name => !fill.rowUsed.has(name));
  if (unusedRows.length) {
    throw new Error(`These row names have no placeholder in the template: ${listed(unusedRows)}. Add the placeholder or remove the name.`);
  }
  return pack(out);
}

// The placeholder names of a template, each once, in the order they first appear: `fields` outside
// the item row, `item_fields` inside it. A row is the item row when it holds one of `itemNames`.
// `row_fields` has the names in each table row that holds placeholders, in document order.
// The same templates are refused as when filling, except that item names outside a table row are
// ordinary fields here.
export function docxFields(bytes: Uint8Array, itemNames: string[]): { fields: string[]; item_fields?: string[]; row_fields?: string[][] } {
  const fill: Fill = { scan: true, fields: {}, items: [{}], itemNames: new Set(itemNames), used: new Set(), rowUsed: new Set(), missing: new Set(), itemRows: 0, rowLists: [] };
  walk(bytes, fill);
  return {
    fields: [...fill.used],
    ...(fill.itemRows && { item_fields: [...fill.rowUsed] }),
    ...(fill.rowLists.length && { row_fields: fill.rowLists }),
  };
}

export const MAX_TEXT = 200000;

type Change = { kind: "inserted" | "deleted"; text: string; author?: string; date?: string; paragraph: string };
type Comment = { author?: string; date?: string; text: string; on?: string };
type TextPart = { part: "body" | "header" | "footer"; text: string; charts?: Chart[]; changes?: Change[] };

const COMMENT_ON = 500;
// A comment range is kept to 1,000 characters (the comment shows 500 of it, after trimming), and a part keeps at most 1,000 open and 10,000 in all.
const RANGE_TEXT = 2 * COMMENT_ON, MAX_OPEN_RANGES = 1000, MAX_RANGES = 10000;

// The plain text of one part: a line per paragraph, a table row per line with its cells joined by
// " | ", a line break as \n and a tab as \t. Text deleted or moved away by a tracked change and the fallback copy
// of a text box are left out of `text`. `changes` lists the tracked insertions and deletions in
// document order, each with the line of `text` it sits in (the row, in a table). `ranges` is the text
// under each comment range, by comment id in the order the ranges start. `charts` are the relationship
// ids of the charts the part shows, in document order (a chart in a deleted run is not shown).
function partText(xml: string): { text: string; changes: Change[]; ranges: Map<string, string>; charts: string[] } {
  // A frame is a paragraph (its text), a table, a row (its cells) or any other container (its lines).
  // `pending` are changes whose line is not known yet.
  type Frame = { name: string; text: string; lines: string[]; pending: Change[] };
  const stack: Frame[] = [{ name: "", text: "", lines: [], pending: [] }];
  const changes: Change[] = [];
  const ranges = new Map<string, string>();
  const charts: string[] = [];
  // Ranges that have started and not ended, with where their text begins in `flat`, the text of the part
  // from the start of the oldest of them.
  const live = new Map<string, number>();
  let flat = "";
  const finish = (id: string) => {
    ranges.set(id, flat.slice(live.get(id)!, live.get(id)! + RANGE_TEXT).replace(/[\ud800-\udbff]$/, ""));
    live.delete(id);
    if (!live.size) flat = "";
  };
  // Open w:ins, w:del, w:moveFrom and w:moveTo elements, innermost last.
  const tracking: Change[] = [];
  let inText: "" | "w:t" | "w:delText" = "";
  let skip = 0;
  const top = () => stack[stack.length - 1];
  const add = (value: string) => {
    top().text += value;
    if (live.size) flat += value;
  };
  // Inside a deletion or a move away, nothing is part of the accepted text.
  const removed = () => tracking.some(c => c.kind === "deleted");
  // What a tab, a line break or a hyphen adds to the text and to the innermost tracked change.
  const mark = (value: string) => {
    if (!removed()) add(value);
    if (tracking.length) tracking[tracking.length - 1].text += value;
  };
  const container = (name: string) => name === "w:p" || name === "w:tbl" || name === "w:tr" || name === "w:tc" || name === "w:txbxContent";
  parseNs(xml, {
    open(name, attrs) {
      if (skip || name === "mc:Fallback") { skip++; return; }
      if (name === "w:t" || name === "w:delText") inText = name;
      else if (name === "w:tab") mark("\t");
      else if (name === "w:cr" || (name === "w:br" && (!attrs["w:type"] || attrs["w:type"] === "textWrapping"))) mark("\n");
      else if (name === "w:noBreakHyphen") mark("-");
      else if (name === "c:chart") { if (attrs["r:id"] && !removed()) charts.push(attrs["r:id"]); }
      else if (name === "w:ins" || name === "w:moveTo" || name === "w:del" || name === "w:moveFrom") {
        const change: Change = { kind: name === "w:ins" || name === "w:moveTo" ? "inserted" : "deleted", text: "", paragraph: "" };
        if (attrs["w:author"]) change.author = attrs["w:author"];
        if (attrs["w:date"]) change.date = attrs["w:date"];
        // Kept in the order of the elements; one that holds no text (a paragraph mark or a row) is dropped later.
        top().pending.push(change);
        tracking.push(change);
      } else if (name === "w:commentRangeStart" && attrs["w:id"] !== undefined) {
        const id = attrs["w:id"];
        if ((live.size < MAX_OPEN_RANGES || live.has(id)) && (ranges.size < MAX_RANGES || ranges.has(id))) {
          ranges.set(id, "");
          live.set(id, flat.length);
        }
      } else if (name === "w:commentRangeEnd" && live.has(attrs["w:id"])) finish(attrs["w:id"]);
      else if (container(name)) stack.push({ name, text: "", lines: [], pending: [] });
    },
    text(value) {
      if (!inText || skip) return;
      // Word writes the text of a move away as w:t, a deletion as w:delText.
      const change = tracking[tracking.length - 1];
      if (inText === "w:t" && !removed()) {
        add(value);
        if (change?.kind === "inserted") change.text += value;
      } else if (change?.kind === "deleted") change.text += value;
    },
    close(name) {
      if (skip) { skip--; return; }
      if (name === "w:t" || name === "w:delText") { inText = ""; return; }
      if (name === "w:ins" || name === "w:moveTo" || name === "w:del" || name === "w:moveFrom") { tracking.pop(); return; }
      if (!container(name)) return;
      const frame = stack.pop()!;
      const parent = top();
      if (name === "w:p") {
        parent.lines.push(frame.text);
        if (live.size) flat += "\n";
      } else if (name === "w:tc") parent.lines.push(frame.lines.join("\n")); // a row's lines are its cells
      else if (name === "w:tr") parent.lines.push(frame.lines.join(" | "));
      else if (name === "w:txbxContent") parent.text += frame.lines.join("\n"); // the parent is the paragraph that holds the box
      else parent.lines.push(...frame.lines);
      // A change belongs to the line of the paragraph, or of the outermost table row, that holds it.
      const line = name === "w:p" ? frame.text : name === "w:tr" ? parent.lines[parent.lines.length - 1] : null;
      if (line !== null && !stack.some(f => f.name === "w:p" || f.name === "w:tr")) {
        for (const change of frame.pending) if (change.text !== "") changes.push({ ...change, paragraph: line });
      } else parent.pending.push(...frame.pending);
    },
  });
  for (const id of [...live.keys()]) finish(id);
  // Changes outside any paragraph have no line.
  for (const change of stack[0].pending) if (change.text !== "") changes.push(change);
  return { text: stack[0].lines.join("\n"), changes, ranges, charts };
}

// The comments of word/comments.xml in file order: its paragraphs joined by \n.
function commentList(xml: string): (Comment & { id: string })[] {
  const out: (Comment & { id: string })[] = [];
  let current: { id: string; author?: string; date?: string; lines: string[] } | null = null;
  let line: string | null = null;
  let inText = false;
  let skip = 0;
  parseNs(xml, {
    open(name, attrs) {
      if (skip || name === "mc:Fallback") { skip++; return; }
      if (name === "w:comment") current = { id: attrs["w:id"] ?? "", author: attrs["w:author"], date: attrs["w:date"], lines: [] };
      else if (!current) return;
      else if (name === "w:p") line = "";
      else if (name === "w:t") inText = true;
      else if (line !== null && name === "w:tab") line += "\t";
      else if (line !== null && (name === "w:cr" || (name === "w:br" && (!attrs["w:type"] || attrs["w:type"] === "textWrapping")))) line += "\n";
    },
    text(value) {
      if (inText && !skip && line !== null) line += value;
    },
    close(name) {
      if (skip) { skip--; return; }
      if (name === "w:t") inText = false;
      else if (name === "w:p" && current && line !== null) { current.lines.push(line); line = null; }
      else if (name === "w:comment" && current) {
        const text = current.lines.join("\n").normalize("NFC");
        if (text.trim() !== "") {
          out.push({ id: current.id, ...(current.author && { author: current.author.normalize("NFC") }), ...(current.date && { date: current.date }), text });
        }
        current = null;
      }
    },
  });
  return out;
}

// The text of the body, then of each header and footer in order, as `parts`. Parts without text,
// charts or changes are left out. A part's `charts` are the cached series of the charts it shows, in
// document order (see chartData; one that is missing or damaged is left out), and its `changes` are
// its tracked changes (see partText). `comments` are the comments of the document with the body text
// each is on, in document order. The text, charts, changes and comments are cut at 200,000 characters
// in all, and `truncated` says so. They are kept in that order: the text of all parts first, then the
// charts of each part in order, then the changes, then the comments. The first chart, change or comment
// that does not fit and all after it are left out; a chart is never cut in the middle.
export function docxText(bytes: Uint8Array): { parts: TextPart[]; comments?: Comment[]; truncated?: true } {
  const { parts } = openDocx(bytes);
  const found = [...parts.keys()].filter(path => PART.test(path)).map(path => {
    const kind = path.startsWith("word/header") ? "header" : path.startsWith("word/footer") ? "footer" : "body";
    return { path, part: kind as "body" | "header" | "footer", rank: ["body", "header", "footer"].indexOf(kind), number: Number(/\d+/.exec(path)?.[0] ?? 0) };
  }).sort((a, b) => a.rank - b.rank || a.number - b.number);
  const result: TextPart[] = [];
  const extras: { path: string; charts: string[]; changes: Change[] }[] = [];
  let ranges = new Map<string, string>();
  let left = MAX_TEXT;
  let truncated = false;
  for (const { path, part } of found) {
    const read = partText(decode(parts.get(path)!));
    let text = read.text;
    if (path === "word/document.xml") ranges = read.ranges;
    if (text.trim() === "" && !read.changes.length && !read.charts.length) continue;
    if (text.length > left) {
      truncated = true;
      // Do not end on half of a surrogate pair.
      if (left > 0 && /[\ud800-\udbff]/.test(text[left - 1])) left--;
      text = text.slice(0, left);
    }
    left -= text.length;
    if (text !== "" || (!truncated && (read.changes.length || read.charts.length))) {
      result.push({ part, text });
      extras.push({ path, charts: read.charts, changes: read.changes });
    }
    if (truncated) break;
  }

  // Charts, then changes and comments (the latter in composed form), while they fit in what is left.
  const fits = (size: number) => {
    if (size > left) { truncated = true; return false; }
    left -= size;
    return true;
  };
  result.forEach((item, i) => {
    if (truncated || !extras[i].charts.length) return;
    const kept: Chart[] = [];
    for (const chart of chartsOf(parts, extras[i].path, extras[i].charts, left)) {
      if (!fits(chartSize(chart))) break;
      kept.push(chart);
    }
    if (kept.length) item.charts = kept;
  });
  result.forEach((item, i) => {
    const kept: Change[] = [];
    for (const change of extras[i].changes) {
      if (truncated) break;
      const { kind, text, author, date, paragraph } = change;
      if (!fits(text.length + paragraph.length)) break;
      kept.push({ kind, text: text.normalize("NFC"), ...(author && { author: author.normalize("NFC") }), ...(date && { date }), paragraph });
    }
    if (kept.length) item.changes = kept;
  });
  const comments: Comment[] = [];
  const names = parts.get("word/comments.xml");
  if (names && !truncated) {
    const order = new Map([...ranges.keys()].map((id, i) => [id, i]));
    const all = commentList(decode(names)).map((c, n) => ({ c, n, at: order.get(c.id) ?? -1 }));
    // Commented text first, in the order it appears; the rest after it, in file order.
    all.sort((x, y) => (x.at < 0 ? 1 : 0) - (y.at < 0 ? 1 : 0) || x.at - y.at || x.n - y.n);
    for (const { c: { id, ...comment } } of all) {
      let on = (ranges.get(id) ?? "").trim().normalize("NFC");
      if (on.length > COMMENT_ON) {
        const end = /[\ud800-\udbff]/.test(on[COMMENT_ON - 1]) ? COMMENT_ON - 1 : COMMENT_ON;
        on = `${on.slice(0, end)}…`;
      }
      if (!fits(comment.text.length + on.length)) break;
      comments.push({ ...comment, ...(on !== "" && { on }) });
    }
  }
  const kept = result.filter(item => item.text !== "" || item.charts || item.changes);
  return { parts: kept, ...(comments.length && { comments }), ...(truncated && { truncated: true as const }) };
}

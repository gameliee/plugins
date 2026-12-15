import { refuseActive } from "./_active.ts";
import { check, pack, unpack } from "./_archive.ts";
import { MAX_TEXT, PLACEHOLDER, apply, checkFields, composeNames, invalidName, paragraphEdits, placeholderName, strayBraces, type Edit, type Fields, type Match, type Run } from "./_docx.ts";
import { listed, shown } from "./_names.ts";
import { chartSize, chartsOf, relationships, type Chart } from "./_chart.ts";
import { decode, encode, parseNs } from "./_xml.ts";

type Slide = { slide: number; hidden?: true; title?: string; text: string; notes?: string; charts?: Chart[] };

// A shape's or table's lines of text. `ph` is the placeholder type of a shape ("obj" when it has none
// written), and is not set for a table or a shape that is no placeholder.
type Item = { ph?: string; lines: string[] };

// A frame is a shape, a paragraph (its text), a table, a row or a cell (its lines).
type Frame = { name: string; text: string; lines: string[]; ph?: string; merged?: boolean };
const FRAMES = new Set(["p:sp", "a:p", "a:tbl", "a:tr", "a:tc"]);

// The text shapes and tables of a slide or notes slide in shape tree order (group shapes included),
// and whether the slide is hidden, with the relationship ids of its charts in the same order. A line break (a:br) is \n and text is in composed form (NFC).
// Paragraphs with no text, the fallback copy of a newer element and text in a layout are left out.
function slideItems(xml: string): { hidden: boolean; items: Item[]; charts: string[] } {
  const stack: Frame[] = [{ name: "", text: "", lines: [] }];
  const items: Item[] = [];
  const charts: string[] = [];
  let hidden = false;
  let inText = false;
  let skip = 0;
  const top = () => stack[stack.length - 1];
  parseNs(xml, {
    open(name, attrs) {
      if (skip || name === "mc:Fallback") { skip++; return; }
      if (name === "p:sld") hidden = attrs.show === "0" || attrs.show === "false";
      else if (name === "p:ph") { if (top().name === "p:sp") top().ph = attrs.type ?? "obj"; }
      else if (name === "a:t") inText = true;
      else if (name === "c:chart") { if (attrs["r:id"]) charts.push(attrs["r:id"]); }
      else if (name === "a:br") { if (top().name === "a:p") top().text += "\n"; }
      else if (FRAMES.has(name)) stack.push({ name, text: "", lines: [], merged: name === "a:tc" && attrs.hMerge === "1" });
    },
    text(value) {
      if (inText && !skip && top().name === "a:p") top().text += value;
    },
    close(name) {
      if (skip) { skip--; return; }
      if (name === "a:t") { inText = false; return; }
      if (!FRAMES.has(name)) return;
      const frame = stack.pop()!;
      const parent = top();
      if (name === "a:p") {
        const line = frame.text.normalize("NFC");
        if (line.trim() !== "") parent.lines.push(line);
      } else if (name === "a:tc") {
        // One line per row: the paragraphs of a cell are joined by a space. The cell that a merged
        // one continues to the right is not a column of its own.
        if (!frame.merged) parent.lines.push(frame.lines.join(" "));
      } else if (name === "a:tr") {
        if (frame.lines.some(cell => cell !== "")) parent.lines.push(frame.lines.join(" | "));
      } else if (frame.lines.length) items.push({ ph: frame.ph, lines: frame.lines });
    },
  });
  return { hidden, items, charts };
}

// The lines of the body placeholders of a notes slide. Its slide image, slide number, date and header
// and footer placeholders are not notes.
const notesText = (items: Item[]) => items.filter(item => item.ph === "body").flatMap(item => item.lines).join("\n");

// A string cut to `left` characters, not in the middle of a surrogate pair.
function cut(text: string, left: number): string {
  if (left > 0 && /[\ud800-\udbff]/.test(text[left - 1])) left--;
  return text.slice(0, left);
}

// The parts of a .pptx, or an error when the file is not a PowerPoint presentation.
function openPptx(bytes: Uint8Array): Map<string, Uint8Array> {
  const parts = unpack(bytes);
  const types = parts.get("[Content_Types].xml");
  if (!types || !parts.has("ppt/presentation.xml") || !decode(types).includes("presentationml.presentation.main+xml")) {
    throw new Error("This is not a PowerPoint (.pptx) presentation. Save it as .pptx and try again.");
  }
  return parts;
}

// The slide parts in presentation order, from the list in ppt/presentation.xml, each with its notes
// slide part when it has one.
function* slideParts(parts: Map<string, Uint8Array>): Generator<{ path: string; notes?: string }> {
  const ids: string[] = [];
  parseNs(decode(parts.get("ppt/presentation.xml")!), {
    open(name, attrs) {
      if (name === "p:sldId") ids.push(attrs["r:id"]);
    },
  });
  const targets = new Map(relationships(parts, "ppt/presentation.xml").map(rel => [rel.id, rel.target]));
  for (const id of ids) {
    const path = targets.get(id);
    check(path !== undefined && parts.has(path));
    const note = relationships(parts, path).find(rel => rel.type.endsWith("/notesSlide"));
    yield { path, ...(note && parts.has(note.target) && { notes: note.target }) };
  }
}

// The text of each slide in presentation order, from the list in ppt/presentation.xml: its title (the
// title or ctrTitle placeholder), its other text, and the body of its notes. Slide-number and date
// placeholders are left out. The cached series of its charts come with it. The text, and the text and
// numbers of the charts, are cut at 200,000 characters in all: a chart that does not fit is left out,
// and `truncated` says so.
export function pptxText(bytes: Uint8Array): { slides: Slide[]; truncated?: true } {
  const parts = openPptx(bytes);
  const slides: Slide[] = [];
  let left = MAX_TEXT;
  let truncated = false;
  // `value` cut to what is left of the 200,000 characters, which it then uses up.
  const take = (value: string) => {
    if (value.length > left) { truncated = true; value = cut(value, left); }
    left -= value.length;
    return value;
  };
  let i = 0;
  for (const { path, notes: notesPath } of slideParts(parts)) {
    const { hidden, items, charts: chartIds } = slideItems(decode(parts.get(path)!));
    const lines: string[] = [];
    let title: string | undefined;
    for (const { ph, lines: shape } of items) {
      if (ph === "sldNum" || ph === "dt") continue;
      if (title === undefined && (ph === "title" || ph === "ctrTitle")) title = shape.join(" ");
      else lines.push(...shape);
    }
    const notes = notesPath ? notesText(slideItems(decode(parts.get(notesPath)!)).items) : "";

    const cutTitle = title === undefined ? "" : take(title);
    const text = take(lines.join("\n"));
    const cutNotes = take(notes);
    const charts: Chart[] = [];
    if (!truncated) {
      for (const chart of chartsOf(parts, path, chartIds, left)) {
        const size = chartSize(chart);
        if (size > left) { truncated = true; break; }
        left -= size;
        charts.push(chart);
      }
    }
    slides.push({
      slide: ++i,
      ...(hidden && { hidden: true as const }),
      ...(cutTitle !== "" && { title: cutTitle }),
      text,
      ...(cutNotes !== "" && { notes: cutNotes }),
      ...(charts.length && { charts }),
    });
    // The slide whose text was cut is the last one.
    if (truncated) break;
  }
  return truncated ? { slides, truncated: true } : { slides };
}

type Paragraph = { runs: Run[]; breaks: number[]; matches: Match[] };

// `xml` of a slide or notes slide with the placeholders of its paragraphs replaced. A paragraph holds
// runs (a:r) of text (a:t), line breaks (a:br) and fields (a:fld, such as a date); the last two split
// the text, so a placeholder cannot span them. `label` says where the part is, for a message.
function fillPart(xml: string, fields: Fields, used: Set<string>, missing: Set<string>, label: string): string {
  const open: string[] = [];
  const stack: Pick<Paragraph, "runs" | "breaks">[] = [];
  const lengthStack: number[] = []; // the text length of each paragraph's runs so far
  const paragraphs: Paragraph[] = [];
  let current: Run | null = null;
  let rprStart = -1;
  let rpr = ""; // the formatting of the run being read, copied to the line breaks that a value adds
  parseNs(xml, {
    open(name, attrs, end, raw) {
      const parent = open[open.length - 1];
      open.push(name);
      const paragraph = stack[stack.length - 1];
      if (name === "a:p") { stack.push({ runs: [], breaks: [] }); lengthStack.push(0); }
      else if (paragraph && ((parent === "a:p" && (name === "a:br" || name === "a:fld")) || (parent === "a:r" && name !== "a:t" && name !== "a:rPr"))) {
        paragraph.breaks.push(lengthStack[lengthStack.length - 1]);
      } else if (name === "a:r") rpr = "";
      else if (name === "a:rPr" && parent === "a:r") rprStart = xml.lastIndexOf("<", end - 1);
      else if (name === "a:t" && parent === "a:r" && paragraph) {
        current = { open: xml.lastIndexOf("<", end - 1), start: end, end, attrs, name: raw, text: "" };
      }
    },
    text(value) {
      if (current) current.text += value;
    },
    close(name, end) {
      open.pop();
      if (name === "a:rPr" && rprStart >= 0) {
        rpr = xml.slice(rprStart, end);
        rprStart = -1;
      } else if (name === "a:t" && current) {
        // <a:t/> closes where it opened; otherwise the end tag may contain spaces.
        current.end = end === current.start ? end : xml.lastIndexOf("<", end - 1);
        const prefix = current.name.slice(0, current.name.indexOf(":") + 1); // as the file writes it
        current.split = `</${prefix}t></${prefix}r>${rpr ? `<${prefix}br>${rpr}</${prefix}br>` : `<${prefix}br/>`}<${prefix}r>${rpr}<${prefix}t>`;
        stack[stack.length - 1].runs.push(current);
        lengthStack[lengthStack.length - 1] += current.text.length;
        current = null;
      } else if (name === "a:p" && stack.length) { lengthStack.pop(); paragraphs.push({ ...stack.pop()!, matches: [] }); }
    },
  }, false); // a placeholder is filled in every copy of an mc:AlternateContent

  const edits: Edit[] = [];
  for (const paragraph of paragraphs) {
    const full = paragraph.runs.map(r => r.text).join("");
    if (!full.includes("{{") && !full.includes("}}")) continue;
    let next = 0; // the first break that is after the placeholders so far; both lists are in order
    for (const m of full.matchAll(PLACEHOLDER)) {
      const name = placeholderName(m[1]);
      if (name === null) throw invalidName(m[0], label);
      if (!Object.prototype.hasOwnProperty.call(fields, name)) { missing.add(name); continue; }
      while (next < paragraph.breaks.length && paragraph.breaks[next] <= m.index!) next++;
      if (next < paragraph.breaks.length && paragraph.breaks[next] < m.index! + m[0].length) {
        throw new Error(`The placeholder {{${shown(name)}}} in ${label} has a line break or a field, such as a date or a slide number, inside it. Retype it as plain text without that item and try again.`);
      }
      paragraph.matches.push({ s: m.index!, e: m.index! + m[0].length, name });
    }
    const stray = strayBraces(full, label);
    if (stray) throw stray;
    for (const m of paragraph.matches) used.add(m.name);
    edits.push(...paragraphEdits(paragraph, name => fields[name]));
  }
  return edits.length ? apply(xml, 0, edits) : xml;
}

// Parts that hold no slide text of the deck. A placeholder in one of them is left as it is.
const TEMPLATE_PART = /^ppt\/(slideLayouts|slideMasters|notesMasters|handoutMasters|theme)\//;

// The deck with the {{placeholders}} of its slides and speaker notes replaced by `given`, a value for
// each name. The layouts, masters and every other part are copied as they are. As with fill_docx,
// every placeholder needs a value and every value a placeholder.
export function fillPptx(bytes: Uint8Array, given: Record<string, string | number>): Uint8Array {
  const text = Object.fromEntries(Object.entries(given).map(([name, value]) => [name, typeof value === "number" && Number.isFinite(value) ? String(value) : value]));
  const fields = composeNames(text as Fields);
  checkFields(fields);
  const parts = openPptx(bytes);
  for (const path of parts.keys()) {
    if (path.startsWith("_xmlsignatures/")) throw new Error("This presentation is digitally signed. Filling it would break the signature.");
  }
  refuseActive(parts, "PowerPoint");
  const out = new Map(parts);
  const used = new Set<string>();
  const missing = new Set<string>();
  let n = 0;
  const fillOne = (path: string, label: string) => {
    const xml = decode(parts.get(path)!);
    const filled = fillPart(xml, fields, used, missing, label);
    if (filled !== xml) out.set(path, encode(filled));
  };
  for (const { path, notes } of slideParts(parts)) {
    n++;
    fillOne(path, `slide ${n}`);
    if (notes) fillOne(notes, `the notes of slide ${n}`);
  }
  if (missing.size) {
    throw new Error(`The template has placeholders with no field value: ${listed(missing, name => `{{${shown(name)}}}`)}. Add these fields and try again.`);
  }

  // Placeholders outside the text of a paragraph (alt text, link targets, charts, properties) are never filled.
  for (const [path, data] of out) {
    if (!/^(ppt|customXml|docProps)\/.*\.(xml|rels)$/i.test(path) || TEMPLATE_PART.test(path)) continue;
    for (let i = 0; i + 1 < data.length; i++) {
      if (data[i] === 0x7b && data[i + 1] === 0x7b) {
        throw new Error(path.startsWith("docProps/")
          ? `The template has a placeholder in the file properties (${path}), which is not filled. Remove it there and put it in the text of a slide, a table or the notes.`
          : `The template has a placeholder in ${path} (for example in alt text, a link address, a chart or a date field), which is not filled. Move it into the text of a slide, a table or the notes.`);
      }
    }
  }
  const unused = Object.keys(fields).filter(name => !used.has(name));
  if (unused.length) {
    throw new Error(`These fields have no placeholder in the template: ${listed(unused)}. Add the placeholder or remove the field.`);
  }
  return pack(out);
}

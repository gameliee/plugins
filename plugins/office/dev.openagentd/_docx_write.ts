import { pack } from "./_archive.ts";
import { encode, escape } from "./_xml.ts";

// A new Word document from blocks: A4, Arial (it covers Vietnamese), built-in Heading1-3, ListBullet and
// ListNumber styles with real numbering, and tables with a bold shaded header row that repeats on every page
// and an optional bold footer row (a total) under a heavier line.
// No inline formatting and no images.

const KINDS = "heading, paragraph, bullets, numbered or table";
const MAX_BLOCKS = 2000, MAX_TEXT = 10000, MAX_ITEMS = 200, MAX_COLUMNS = 20, MAX_ROWS = 1000;
const MAX_CHARACTERS = 500000, MAX_CELLS = 20000;
const WIDTH = 9026; // A4 (11906 twips) less 1440 on each side

const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

type Json = Record<string, unknown>;

class Writer {
  characters = 0;
  cells = 0;
  numbered = 0;

  // The text of one string, in composed form, as runs: \n is a line break and \t a tab.
  text(value: unknown, where: string, name: string, blank = false, bold = false): string {
    if (typeof value !== "string") throw new Error(`${where}: ${name} must be ${name === "text" ? "a string" : "text"}.`);
    const text = value.normalize("NFC").replace(/\r\n?/g, "\n");
    if (/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ufffe\uffff]/.test(text)) throw new Error(`${where} has a control character. Use plain text; a line break (\\n) is fine.`);
    if (!blank && text.trim() === "") throw new Error(`${where}: ${name} must not be empty.`);
    if (text.length > MAX_TEXT) throw new Error(`${where}: ${name} is longer than ${MAX_TEXT.toLocaleString("en-US")} characters.`);
    if ((this.characters += text.length) > MAX_CHARACTERS) throw new Error("Split this document into smaller files.");
    const props = bold ? "<w:rPr><w:b/></w:rPr>" : "";
    const parts = text.split(/(\n|\t)/).map(part =>
      part === "\n" ? "<w:br/>" : part === "\t" ? "<w:tab/>" : part ? `<w:t xml:space="preserve">${escape(part)}</w:t>` : "");
    return `<w:r>${props}${parts.join("")}</w:r>`;
  }
}

function paragraph(props: string, runs: string): string {
  return `<w:p>${props ? `<w:pPr>${props}</w:pPr>` : ""}${runs}</w:p>`;
}

export function only(block: Json, where: string, allowed: string[]) {
  for (const key of Object.keys(block)) {
    if (!allowed.includes(key)) throw new Error(`${where}: ${key} is not an option.`);
  }
}

function list(block: Json, where: string, out: Writer, style: string, numId: number, gap: string): string {
  only(block, where, ["type", "items"]);
  const items = block.items;
  if (!Array.isArray(items) || items.length < 1 || items.length > MAX_ITEMS) throw new Error(`${where}: items must be a list of 1 to ${MAX_ITEMS} texts.`);
  return items.map((item, i) => {
    const props = `<w:pStyle w:val="${style}"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>${i === 0 ? gap : ""}`;
    return paragraph(props, out.text(item, where, `item ${i + 1}`));
  }).join("");
}

// Text such as "520,000,000", "1.150", "12,75%" or "-3.5": an optional sign, digits with , . or space between
// them, an optional %, and at least one digit.
const NUMBER_TEXT = /^[-+]?[\d., ]*%?$/;
export const isNumber = (value: string | number) => typeof value === "number" || (/\d/.test(value) && NUMBER_TEXT.test(value.trim()));

function table(block: Json, where: string, out: Writer): string {
  only(block, where, ["type", "header", "rows", "footer"]);
  const { header, rows } = block;
  if (!Array.isArray(header) || header.length < 1 || header.length > MAX_COLUMNS) throw new Error(`${where}: header must be a list of 1 to ${MAX_COLUMNS} texts.`);
  if (!Array.isArray(rows) || rows.length > MAX_ROWS) throw new Error(`${where}: rows must be a list of at most ${MAX_ROWS} rows.`);
  const columns = header.length;
  header.forEach((cell, i) => {
    if (typeof cell !== "string") throw new Error(`${where}: header ${i + 1} must be text.`);
  });
  const checkRow = (row: unknown, name: string, label: string) => {
    if (!Array.isArray(row)) throw new Error(`${where}: ${label} must be a list of cells.`);
    if (row.length > columns) throw new Error(`${where}: ${label} has ${row.length} cells but the header has ${columns}. Shorten the ${name} or add a header column.`);
    row.forEach((cell, c) => {
      if (typeof cell !== "string" && !(typeof cell === "number" && Number.isFinite(cell))) throw new Error(`${where}: ${label}, cell ${c + 1} must be text or a number.`);
    });
  };
  const footer = block.footer === undefined ? undefined : block.footer;
  if ((out.cells += columns * (rows.length + 1 + (footer === undefined ? 0 : 1))) > MAX_CELLS) throw new Error("Split this document into smaller files.");
  rows.forEach((row, r) => checkRow(row, "row", `row ${r + 1}`));
  if (footer !== undefined) checkRow(footer, "footer", "footer");
  // A column of numbers has its heading on the right too: every non-empty cell is a number, and one at least is there.
  const body = footer === undefined ? rows : [...rows, footer];
  const numeric = header.map((_, c) => {
    const filled = body.map(row => row[c]).filter(value => value !== undefined && value !== "");
    return filled.length > 0 && filled.every(isNumber);
  });
  const widths = header.map((_, c) => c < columns - 1 ? Math.floor(WIDTH / columns) : WIDTH - (columns - 1) * Math.floor(WIDTH / columns));
  const cell = (value: string | number, c: number, head: boolean, foot: boolean) => {
    const right = head ? numeric[c] : isNumber(value);
    const edges = foot ? '<w:tcBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="808080"/></w:tcBorders>' : "";
    const shade = head ? '<w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>' : "";
    const runs = out.text(String(value), where, "cell", true, head || foot);
    return `<w:tc><w:tcPr><w:tcW w:w="${widths[c]}" w:type="dxa"/>${edges}${shade}</w:tcPr>${paragraph(`<w:pStyle w:val="TableText"/>${right ? '<w:jc w:val="right"/>' : ""}`, runs)}</w:tc>`;
  };
  const line = (cells: (string | number)[], head: boolean, foot = false) =>
    `<w:tr><w:trPr><w:cantSplit/>${head ? "<w:tblHeader/>" : ""}</w:trPr>${header.map((_, c) => cell(cells[c] ?? "", c, head, foot)).join("")}</w:tr>`;
  const edge = (name: string) => `<w:${name} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(edge).join("")}</w:tblBorders>` +
    `<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>` +
    `<w:tblGrid>${widths.map(width => `<w:gridCol w:w="${width}"/>`).join("")}</w:tblGrid>` +
    line(header as string[], true) + rows.map(row => line(row, false)).join("") + (footer === undefined ? "" : line(footer as (string | number)[], false, true)) + "</w:tbl>";
}

const style = (id: string, name: string, extra: string, props = "", based = "Normal") =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/>${based ? `<w:basedOn w:val="${based}"/>` : ""}${extra}<w:qFormat/>${props}</w:style>`;
const heading = (n: number, size: number, before: number, after: number) =>
  style(`Heading${n}`, `heading ${n}`, '<w:next w:val="Normal"/>',
    `<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${before}" w:after="${after}"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`);
const listStyle = (id: string, name: string, numId: number) =>
  style(id, name, "", `<w:pPr><w:numPr><w:numId w:val="${numId}"/></w:numPr><w:spacing w:after="60"/></w:pPr>`);

const styles = `${head}<w:styles xmlns:w="${w}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>` +
  `<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
  `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/></w:rPr></w:style>` +
  `<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>` +
  `<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>` +
  `<w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/></w:style>` +
  heading(1, 32, 360, 120) + heading(2, 28, 280, 100) + heading(3, 24, 200, 80) +
  listStyle("ListBullet", "List Bullet", 1) + listStyle("ListNumber", "List Number", 2) +
  style("TableText", "Table Text", "", '<w:pPr><w:spacing w:before="40" w:after="40" w:line="240" w:lineRule="auto"/></w:pPr>') +
  "</w:styles>";

const level = (format: string, text: string, rest = "") =>
  `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${format}"/>${rest}<w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>`;

function numbering(lists: number): string {
  // numId 1 is every bullet list. Numbered list k has its own definition and numId k + 2, so each one starts
  // at 1 in every program (Quick Look ignores a restart override on a shared definition). At least one exists,
  // because the ListNumber style points to numId 2.
  const count = Math.max(lists, 1);
  const bullet = `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>${level("bullet", "•", '<w:pStyle w:val="ListBullet"/>')}<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:hint="default"/></w:rPr></w:lvl></w:abstractNum>`;
  const numbered = Array.from({ length: count }, (_, k) =>
    `<w:abstractNum w:abstractNumId="${k + 1}"><w:multiLevelType w:val="singleLevel"/>${level("decimal", "%1.")}</w:lvl></w:abstractNum>`);
  const nums = Array.from({ length: count }, (_, k) => `<w:num w:numId="${k + 2}"><w:abstractNumId w:val="${k + 1}"/></w:num>`);
  return `${head}<w:numbering xmlns:w="${w}">${bullet}${numbered.join("")}<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>${nums.join("")}</w:numbering>`;
}

const part = (xml: string) => encode(head + xml);

export function writeDocx(blocks: unknown): Uint8Array {
  if (!Array.isArray(blocks) || blocks.length < 1 || blocks.length > MAX_BLOCKS) throw new Error(`Supply 1 to ${MAX_BLOCKS} blocks.`);
  const out = new Writer();
  let previous = "";
  const body: string[] = [];
  blocks.forEach((block: unknown, i) => {
    const n = i + 1;
    if (typeof block !== "object" || block === null || Array.isArray(block) || !("type" in block)) {
      throw new Error(typeof block === "object" && block !== null && !Array.isArray(block)
        ? `Block ${n} has no type. Use ${KINDS}.` : `Block ${n} must be an object with a type: ${KINDS}.`);
    }
    const b = block as Json, type = b.type;
    const where = `Block ${n} (${type})`;
    // Text straight after a table gets space above it. Two tables with nothing between them would join into one in Word.
    const gap = previous === "table" ? '<w:spacing w:before="200"/>' : "";
    if (type === "table" && previous === "table") body.push("<w:p/>");
    if (type === "heading") {
      only(b, where, ["type", "level", "text"]);
      if (b.level !== 1 && b.level !== 2 && b.level !== 3) throw new Error(`${where}: level must be 1, 2 or 3.`);
      body.push(paragraph(`<w:pStyle w:val="Heading${b.level}"/>`, out.text(b.text, where, "text")));
    } else if (type === "paragraph") {
      only(b, where, ["type", "text"]);
      body.push(paragraph(gap, out.text(b.text, where, "text")));
    } else if (type === "bullets") body.push(list(b, where, out, "ListBullet", 1, gap));
    else if (type === "numbered") body.push(list(b, where, out, "ListNumber", 2 + out.numbered++, gap));
    else if (type === "table") body.push(table(b, where, out));
    else throw new Error(`Block ${n} has type ${JSON.stringify(type)}. Use ${KINDS}.`);
    previous = type;
  });
  // A table cannot end the body: Word needs a paragraph after it.
  if (previous === "table") body.push("<w:p/>");
  const now = new Date().toISOString().slice(0, 19) + "Z";
  const override = (name: string, type: string) => `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-${type}+xml"/>`;
  const parts = new Map<string, Uint8Array>([
    ["[Content_Types].xml", part(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      override("word/document.xml", "officedocument.wordprocessingml.document.main") + override("word/styles.xml", "officedocument.wordprocessingml.styles") +
      override("word/numbering.xml", "officedocument.wordprocessingml.numbering") + override("word/settings.xml", "officedocument.wordprocessingml.settings") +
      override("docProps/core.xml", "package.core-properties") + override("docProps/app.xml", "officedocument.extended-properties") + "</Types>")],
    ["_rels/.rels", part(`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/>` +
      `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
      `<Relationship Id="rId3" Type="${rel}/extended-properties" Target="docProps/app.xml"/></Relationships>`)],
    ["word/document.xml", part(`<w:document xmlns:w="${w}"><w:body>${body.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:body></w:document>`)],
    ["word/_rels/document.xml.rels", part(`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${rel}/numbering" Target="numbering.xml"/><Relationship Id="rId3" Type="${rel}/settings" Target="settings.xml"/></Relationships>`)],
    ["word/styles.xml", encode(styles)],
    ["word/numbering.xml", encode(numbering(out.numbered))],
    ["word/settings.xml", part(`<w:settings xmlns:w="${w}"><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`)],
    ["docProps/core.xml", part(`<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`)],
    ["docProps/app.xml", part(`<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>OpenAgentd</Application></Properties>`)],
  ]);
  return pack(parts);
}

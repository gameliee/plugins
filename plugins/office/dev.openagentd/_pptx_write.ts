import { pack } from "./_archive.ts";
import { chartPart } from "./_chart_write.ts";
import { isNumber, only } from "./_docx_write.ts";
import { writeXlsx } from "./_sheet.ts";
import { encode, escape } from "./_xml.ts";

// A new 16:9 deck from slides: Arial, dark text on white, one accent colour, built from three layouts of one
// master (Title Slide, Title and Content, Title Only). A slide with no bullets, table or chart is a title
// slide, with its subtitle. Text is sized from an estimate of its width so that it fits its box (long titles,
// many bullets, big tables get a smaller font, many bullets two columns) and a slide whose text cannot fit is
// refused. No pictures, no inline formatting, one level of bullets.

const MAX_SLIDES = 100, MAX_BULLETS = 30, MAX_COLUMNS = 20, MAX_ROWS = 30, MAX_CELLS = 20000, MAX_CHARACTERS = 500000;
const MAX_TITLE = 150, MAX_SUBTITLE = 200, MAX_BULLET = 300, MAX_CELL = 200, MAX_NOTES = 10000;

const a = "http://schemas.openxmlformats.org/drawingml/2006/main";
const p = "http://schemas.openxmlformats.org/presentationml/2006/main";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS = `xmlns:a="${a}" xmlns:r="${rel}" xmlns:p="${p}"`;

type Json = Record<string, unknown>;

// Geometry in EMU (12700 per point): the slide, the title above an accent bar, and the body below them.
const PT = 12700, SLIDE_W = 12192000, SLIDE_H = 6858000;
const X = 548640, WIDTH = SLIDE_W - 2 * X, TITLE_Y = 274320, TITLE_H = 960120, BAR_Y = 1353312, TOP = 1554480, HEIGHT = 4892040;
const WIDTH_PT = WIDTH / PT, HEIGHT_PT = HEIGHT / PT, INDENT_PT = 22.5, GAP = 365760;

const xf = (x: number, y: number, w: number, h: number) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;

// Estimated lines of `text` at `size` points in a box `width` points wide (Arial text averages about 0.5 em per character),
// and the largest of `sizes` for which `height(size)` points fit in `room`.
// Words wrap; a word longer than a line breaks.
const fit = (size: number, width: number) => width * 0.95 / (0.52 * size);
const lines = (text: string, size: number, width: number) => {
  const room = fit(size, width);
  return text.split("\n").reduce((n, t) => {
    let count = 1, used = 0;
    for (const word of t.split(" ")) {
      if (used && used + 1 + word.length > room) { count++; used = 0; }
      used += (used ? 1 : 0) + word.length;
      if (used > room) { count += Math.ceil(used / room) - 1; used %= room; }
    }
    return n + count;
  }, 0);
};
const largest = (sizes: number[], height: (size: number) => number, room: number) => sizes.find(size => height(size) <= room);

const runs = (text: string, size: number, attrs = "", inner = "") => {
  if (text === "") return `<a:endParaRPr sz="${size * 100}"${attrs}/>`;
  const props = `<a:rPr sz="${size * 100}"${attrs}${inner ? `>${inner}</a:rPr>` : "/>"}`;
  return text.split("\n").map(t => `<a:r>${props}<a:t>${escape(t)}</a:t></a:r>`).join(`<a:br>${props}</a:br>`);
};
const para = (inner: string, props = "") => `<a:p>${props}${inner}</a:p>`;
const body = (paragraphs: string, bodyPr = "<a:bodyPr/>") => `<p:txBody>${bodyPr}<a:lstStyle/>${paragraphs}</p:txBody>`;
const holder = (id: number, name: string, ph: string, spPr: string, tx: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr>${tx}</p:sp>`;
const bar = (id: number, x: number, y: number, w: number) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Accent"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>${xf(x, y, w, 45720)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`;
const frame = (id: number, name: string, x: number, y: number, w: number, h: number, uri: string, content: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/${uri}">${content}</a:graphicData></a:graphic></p:graphicFrame>`;
const GROUP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const OVERRIDE = "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";
const tree = (shapes: string) => `<p:cSld><p:spTree>${GROUP}${shapes}</p:spTree></p:cSld>`;

// Bullets: the font size and where to split the list in two boxes side by side when one column is too small to hold them.
// (Text columns in one box are not drawn by Quick Look.)
function bulletLayout(items: string[]): { size: number; split: number } | undefined {
  const heights = (size: number, width: number) => items.map(t => (lines(t, size, width - INDENT_PT) + 0.3) * size * 1.2);
  const sum = (list: number[]) => list.reduce((x, y) => x + y, 0);
  const single = largest([28, 24, 20, 18, 16], size => sum(heights(size, WIDTH_PT)), HEIGHT_PT);
  if (single) return { size: single, split: items.length };
  const column = (WIDTH_PT - GAP / PT) / 2;
  for (const size of [20, 18, 16, 14, 12, 11, 10]) {
    const h = heights(size, column), total = sum(h);
    let left = 0, best = Infinity, split = 1;
    for (let k = 1; k < items.length; k++) {
      left += h[k - 1];
      if (Math.max(left, total - left) < best) { best = Math.max(left, total - left); split = k; }
    }
    if (best <= HEIGHT_PT) return { size, split };
  }
}

type Cell = string | number;

// A table: columns as wide as their longest text (within bounds), the largest font at which the rows fit the body, and rows
// as high as the text needs plus even padding. Returns undefined when even the smallest font does not fit.
function tableXml(header: string[], rows: Cell[][], footer: Cell[] | undefined, id: number): string | undefined {
  const columns = header.length;
  const grid: Cell[][] = [header, ...rows, ...(footer ? [footer] : [])];
  const filled = (c: number) => grid.slice(1).map(row => row[c]).filter(v => v !== "");
  const numeric = header.map((_, c) => filled(c).length > 0 && filled(c).every(isNumber));
  const weights = header.map((_, c) => Math.min(40, Math.max(4, ...grid.map(row => Math.max(...String(row[c]).split("\n").map(t => t.length))))));
  const total = weights.reduce((x, y) => x + y, 0);
  const widths = weights.map((w, c) => c < columns - 1 ? Math.floor(WIDTH * w / total) : 0);
  widths[columns - 1] = WIDTH - widths.reduce((x, y) => x + y, 0);
  // Cells keep the default 0.1 in side margins, which every program honours.
  const inner = (c: number) => widths[c] / PT - 14.4;
  const heights = (size: number) => grid.map(row => 2 + 1.2 * size * Math.max(...row.map((v, c) => lines(String(v), size, inner(c)))));
  const sum = (list: number[]) => list.reduce((x, y) => x + y, 0);
  const broken = (size: number) => grid.some(row => row.some((v, c) => String(v).split(/\s/).some(word => word.length > fit(size, inner(c)))));
  const sizes = [18, 16, 14, 12, 11, 10, 9, 8, 7, 6];
  // The largest font at which the rows fit and no word breaks; failing that, the largest at which they fit.
  const size = sizes.find(z => sum(heights(z)) <= HEIGHT_PT && !broken(z)) ?? largest(sizes, z => sum(heights(z)), HEIGHT_PT);
  if (!size) return undefined;
  const base = heights(size);
  const pad = Math.min((HEIGHT_PT - sum(base)) / grid.length, 0.8 * size);
  const tall = base.map(h => Math.round((h + pad) * PT));
  const edge = (tag: string, width: number, rgb: string) => `<a:${tag} w="${width}" cap="flat" cmpd="sng"><a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill></a:${tag}>`;
  const line = (row: Cell[], r: number) => {
    const kind = r === 0 ? "head" : footer && r === grid.length - 1 ? "foot" : "body";
    const cells = row.map((v, c) => {
      const right = kind === "head" ? numeric[c] : isNumber(v);
      const fill = kind === "head" ? '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>' : (kind === "foot" ? edge("lnT", 19050, "595959") : edge("lnB", 6350, "BFBFBF")) + "<a:noFill/>";
      const run = runs(String(v), size, kind === "body" ? "" : ' b="1"', kind === "head" ? '<a:solidFill><a:schemeClr val="bg1"/></a:solidFill>' : "");
      return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${para(run, right ? '<a:pPr algn="r"/>' : "")}</a:txBody><a:tcPr marT="12700" marB="12700" anchor="ctr">${fill}</a:tcPr></a:tc>`;
    });
    return `<a:tr h="${tall[r]}">${cells.join("")}</a:tr>`;
  };
  const tbl = `<a:tbl><a:tblPr firstRow="1"/><a:tblGrid>${widths.map(w => `<a:gridCol w="${w}"/>`).join("")}</a:tblGrid>${grid.map(line).join("")}</a:tbl>`;
  return frame(id, "Table", X, TOP, WIDTH, sum(tall), "table", tbl);
}

// ---- the fixed parts

const ACCENTS = ["1F5C99", "E07B39", "4C9F70", "8E5EA2", "C9A227", "5B6770"];
const dup = (xml: string) => xml.repeat(3);
const theme = (name: string) =>
  `<a:theme xmlns:a="${a}" name="${name}"><a:themeElements><a:clrScheme name="Plain"><a:dk1><a:srgbClr val="262626"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F3A5F"/></a:dk2><a:lt2><a:srgbClr val="F2F2F2"/></a:lt2>` +
  ACCENTS.map((rgb, i) => `<a:accent${i + 1}><a:srgbClr val="${rgb}"/></a:accent${i + 1}>`).join("") +
  `<a:hlink><a:srgbClr val="1F5C99"/></a:hlink><a:folHlink><a:srgbClr val="8E5EA2"/></a:folHlink></a:clrScheme>` +
  `<a:fontScheme name="Arial"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
  `<a:fmtScheme name="Plain"><a:fillStyleLst>${dup('<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>')}</a:fillStyleLst><a:lnStyleLst>${dup('<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>')}</a:lnStyleLst>` +
  `<a:effectStyleLst>${dup("<a:effectStyle><a:effectLst/></a:effectStyle>")}</a:effectStyleLst><a:bgFillStyleLst>${dup('<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>')}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

const CLR_MAP = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
const font = (kind: string) => `<a:latin typeface="+${kind}-lt"/><a:ea typeface="+${kind}-ea"/><a:cs typeface="+${kind}-cs"/>`;
const level = (props: string, size: number, extra = "", fill = '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>', bold = false) =>
  `<a:lvl1pPr ${props} algn="l" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">${extra}<a:defRPr sz="${size}"${bold ? ' b="1"' : ""} kern="1200">${fill}${font(bold ? "mj" : "mn")}</a:defRPr></a:lvl1pPr>`;
const prompt = (text: string) => para(`<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>`);
const ZERO = 'lIns="0" tIns="0" rIns="0" bIns="0"';

const master = () =>
  `<p:sldMaster ${NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>${GROUP}` +
  holder(2, "Title Placeholder 1", 'type="title"', xf(X, TITLE_Y, WIDTH, TITLE_H), body(prompt("Click to edit the title"), `<a:bodyPr ${ZERO} anchor="b"><a:normAutofit/></a:bodyPr>`)) +
  holder(3, "Text Placeholder 2", 'type="body" idx="1"', xf(X, TOP, WIDTH, HEIGHT), body(prompt("Click to edit the text"), `<a:bodyPr ${ZERO}><a:normAutofit/></a:bodyPr>`)) +
  `${bar(4, X, BAR_Y, 1097280)}</p:spTree></p:cSld>${CLR_MAP}<p:sldLayoutIdLst>${[1, 2, 3].map(n => `<p:sldLayoutId id="${2147483648 + n}" r:id="rId${n}"/>`).join("")}</p:sldLayoutIdLst>` +
  `<p:txStyles><p:titleStyle>${level('marL="0" indent="0"', 3200, '<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>', undefined, true)}</p:titleStyle>` +
  `<p:bodyStyle>${level('marL="285750" indent="-285750"', 2000, '<a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPct val="30000"/></a:spcBef><a:buClr><a:schemeClr val="accent1"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="•"/>')}</p:bodyStyle>` +
  `<p:otherStyle>${level('marL="0"', 1800)}</p:otherStyle></p:txStyles></p:sldMaster>`;

const layout = (type: string, name: string, shapes: string, master = "") =>
  `<p:sldLayout ${NS} type="${type}"${master} preserve="1"><p:cSld name="${name}"><p:spTree>${GROUP}${shapes}</p:spTree></p:cSld>${OVERRIDE}</p:sldLayout>`;
const TITLE_PH = holder(2, "Title 1", 'type="title"', "", body(prompt("Click to edit the title")));
const layouts = [
  layout("title", "Title Slide",
    holder(2, "Title 1", 'type="ctrTitle"', xf(822960, 1737360, 10515600, 1737360), body(prompt("Click to edit the title"), '<a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr>').replace("<a:lstStyle/>", `<a:lstStyle>${level('marL="0" indent="0"', 4400, "", undefined, true)}</a:lstStyle>`)) +
    holder(3, "Subtitle 2", 'type="subTitle" idx="1"', xf(822960, 3794760, 10515600, 1188720), body(prompt("Click to edit the subtitle"), "<a:bodyPr><a:normAutofit/></a:bodyPr>").replace("<a:lstStyle/>", `<a:lstStyle>${level('marL="0" indent="0"', 2400, "<a:buNone/>", '<a:solidFill><a:srgbClr val="595959"/></a:solidFill>')}</a:lstStyle>`)) +
    bar(4, 822960, 3611880, 1371600), ' showMasterSp="0"'),
  layout("obj", "Title and Content", TITLE_PH + holder(3, "Content Placeholder 2", 'idx="1"', "", body(prompt("Click to edit the text")))),
  layout("titleOnly", "Title Only", TITLE_PH),
];

const notesMaster = () => {
  const rect = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
  return `<p:notesMaster ${NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>${GROUP}` +
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr>${xf(685800, 1143000, 5486400, 3086100)}${rect}<a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp>` +
    holder(3, "Notes Placeholder 2", 'type="body" sz="quarter" idx="3"', xf(685800, 4400550, 5486400, 3600450), body(prompt("Click to edit the notes"))) +
    `</p:spTree></p:cSld>${CLR_MAP}<p:notesStyle>${level('marL="0" defTabSz="914400"', 1200)}</p:notesStyle></p:notesMaster>`;
};

const part = (xml: string) => encode(head + xml);
const relsOf = (list: [string, string][]) =>
  part(`<Relationships xmlns="${pkg}">${list.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${rel}/${type}" Target="${target}"/>`).join("")}</Relationships>`);
const override = (name: string, type: string) => `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-${type}+xml"/>`;

export function writePptx(slides: unknown): Uint8Array {
  if (!Array.isArray(slides) || slides.length < 1 || slides.length > MAX_SLIDES) throw new Error(`Supply 1 to ${MAX_SLIDES} slides.`);
  let characters = 0, cells = 0, charts = 0, notes = 0;
  // The text of one string, in composed form. A cell or the notes may have line breaks; the rest is one line.
  const text = (value: unknown, where: string, name: string, max: number, blank = false, multiline = false): string => {
    if (typeof value !== "string") throw new Error(`${where}: ${name} must be text.`);
    const t = value.normalize("NFC").replace(/\r\n?/g, "\n");
    if (/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ufffe\uffff]/.test(t)) throw new Error(`${where} has a control character. Use plain text; a line break (\\n) is fine.`);
    if (!blank && t.trim() === "") throw new Error(`${where}: ${name} must not be empty.`);
    if (!multiline && t.includes("\n")) throw new Error(`${where}: ${name} must be one line.`);
    if (t.length > max) throw new Error(`${where}: ${name} is longer than ${max} characters.`);
    if ((characters += t.length) > MAX_CHARACTERS) throw new Error("Split this deck into smaller decks.");
    return t;
  };
  const parts = new Map<string, Uint8Array>([["[Content_Types].xml", new Uint8Array()]]);
  const types: string[] = [];
  const slideRels: string[] = [], slideIds: string[] = [];

  slides.forEach((value: unknown, i) => {
    const n = i + 1, where = `Slide ${n}`;
    if (typeof value !== "object" || value === null || Array.isArray(value)) throw new Error(`${where} must be an object with a title.`);
    const s = value as Json;
    only(s, where, ["title", "subtitle", "bullets", "table", "chart", "notes"]);
    const title = text(s.title, where, "title", MAX_TITLE);
    const kinds = ["bullets", "table", "chart"].filter(k => s[k] !== undefined);
    if (kinds.length > 1) throw new Error(`${where} has more than one of bullets, table and chart (${kinds.join(", ")}). Put each on its own slide.`);
    if (s.subtitle !== undefined && kinds.length) throw new Error(`${where}: subtitle is only for a slide with no bullets, table or chart. Use a bullet instead.`);
    const subtitle = s.subtitle === undefined ? undefined : text(s.subtitle, where, "subtitle", MAX_SUBTITLE);
    const notesText = s.notes === undefined ? undefined : text(s.notes, where, "notes", MAX_NOTES, false, true);
    const rels: [string, string][] = [];
    let shapes: string;
    const ofTitle = (ph: string, sizes: number[], width: number, height: number) =>
      holder(2, "Title 1", ph, "", body(para(runs(title, largest(sizes, size => lines(title, size, width) * 1.2 * size, height) ?? sizes[sizes.length - 1]))));
    if (!kinds.length) {
      rels.push(["slideLayout", "../slideLayouts/slideLayout1.xml"]);
      const size = largest([24, 20, 18, 16], z => lines(subtitle ?? "", z, 828) * 1.2 * z, 93) ?? 16;
      shapes = ofTitle('type="ctrTitle"', [44, 40, 36, 32, 28, 24], 828, 136) +
        (subtitle === undefined ? "" : holder(3, "Subtitle 2", 'type="subTitle" idx="1"', "", body(para(runs(subtitle, size)))));
    } else {
      shapes = ofTitle('type="title"', [32, 28, 24, 20], WIDTH_PT, TITLE_H / PT);
      if (kinds[0] === "bullets") {
        rels.push(["slideLayout", "../slideLayouts/slideLayout2.xml"]);
        const list = s.bullets;
        if (!Array.isArray(list) || list.length < 1 || list.length > MAX_BULLETS) throw new Error(`${where}: bullets must be a list of 1 to ${MAX_BULLETS} texts.`);
        const items = list.map((item, k) => text(item, where, `bullet ${k + 1}`, MAX_BULLET));
        const layout = bulletLayout(items);
        if (!layout) throw new Error(`${where}: the bullets do not fit on one slide. Shorten them or put some on another slide.`);
        const two = layout.split < items.length, column = Math.floor((WIDTH - GAP) / 2);
        const box = (texts: string[], props = "", fill = "") => body(texts.map(t => para(runs(t, layout.size, "", fill), props)).join(""), "<a:bodyPr><a:normAutofit/></a:bodyPr>");
        shapes += holder(3, "Content 2", 'idx="1"', two ? xf(X, TOP, column, HEIGHT) : "", box(items.slice(0, layout.split)));
        if (two) {
          // The second column is a text box with the bullet formatting of the master.
          const bullet = '<a:pPr marL="285750" indent="-285750"><a:spcBef><a:spcPct val="30000"/></a:spcBef><a:buClr><a:schemeClr val="accent1"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>';
          shapes += `<p:sp><p:nvSpPr><p:cNvPr id="4" name="Content 3"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xf(X + column + GAP, TOP, column, HEIGHT)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
            box(items.slice(layout.split), bullet, '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>').replace("<a:bodyPr>", `<a:bodyPr wrap="square" ${ZERO}>`) + "</p:sp>";
        }
      } else {
        rels.push(["slideLayout", "../slideLayouts/slideLayout3.xml"]);
        if (kinds[0] === "table") {
          shapes += table(s.table, `${where} (table)`, n);
        } else {
          const name = `ppt/charts/chart${++charts}.xml`;
          const { xml, rows } = chartPart(s.chart, `${where} (chart)`, text);
          parts.set(name, part(xml));
          parts.set(`ppt/charts/_rels/chart${charts}.xml.rels`, relsOf([["package", `../embeddings/Microsoft_Excel_Sheet${charts}.xlsx`]]));
          parts.set(`ppt/embeddings/Microsoft_Excel_Sheet${charts}.xlsx`, writeXlsx([{ name: "Sheet1", rows }]));
          types.push(override(name, "officedocument.drawingml.chart"));
          rels.push(["chart", `../charts/chart${charts}.xml`]);
          shapes += frame(3, "Chart", X, TOP, WIDTH, HEIGHT, "chart", `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${rels.length}"/>`);
        }
      }
    }
    if (notesText !== undefined) {
      notes++;
      rels.push(["notesSlide", `../notesSlides/notesSlide${n}.xml`]);
      const notesName = `ppt/notesSlides/notesSlide${n}.xml`;
      parts.set(notesName, part(`<p:notes ${NS}>${tree(
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>' +
        holder(3, "Notes Placeholder 2", 'type="body" idx="1"', "", body(notesText.split("\n").map(t => para(t === "" ? "" : `<a:r><a:rPr lang="en-US"/><a:t>${escape(t)}</a:t></a:r>`)).join(""))))}${OVERRIDE}</p:notes>`));
      parts.set(`ppt/notesSlides/_rels/notesSlide${n}.xml.rels`, relsOf([["notesMaster", "../notesMasters/notesMaster1.xml"], ["slide", `../slides/slide${n}.xml`]]));
      types.push(override(notesName, "officedocument.presentationml.notesSlide"));
    }
    parts.set(`ppt/slides/slide${n}.xml`, part(`<p:sld ${NS}>${tree(shapes)}${OVERRIDE}</p:sld>`));
    parts.set(`ppt/slides/_rels/slide${n}.xml.rels`, relsOf(rels));
    types.push(override(`ppt/slides/slide${n}.xml`, "officedocument.presentationml.slide"));
    slideRels.push(`<Relationship Id="rId${n + 6}" Type="${rel}/slide" Target="slides/slide${n}.xml"/>`);
    slideIds.push(`<p:sldId id="${255 + n}" r:id="rId${n + 6}"/>`);
  });

  // A table slide's frame, checked and laid out; the fixed ids are the title's 2 and the table's 3.
  function table(block: unknown, where: string, n: number): string {
    if (typeof block !== "object" || block === null || Array.isArray(block)) throw new Error(`${where}: table must be an object with a header and rows.`);
    const b = block as Json;
    only(b, where, ["header", "rows", "footer"]);
    const { header, rows, footer } = b;
    if (!Array.isArray(header) || header.length < 1 || header.length > MAX_COLUMNS) throw new Error(`${where}: header must be a list of 1 to ${MAX_COLUMNS} texts.`);
    if (!Array.isArray(rows) || rows.length > MAX_ROWS) throw new Error(`${where}: rows must be a list of at most ${MAX_ROWS} rows.`);
    const columns = header.length;
    if ((cells += columns * (rows.length + 1 + (footer === undefined ? 0 : 1))) > MAX_CELLS) throw new Error("Split this deck into smaller decks.");
    const head = header.map((h, c) => text(h, where, `header ${c + 1}`, MAX_CELL, true, true));
    const checkRow = (row: unknown, name: string, label: string): Cell[] => {
      if (!Array.isArray(row)) throw new Error(`${where}: ${label} must be a list of cells.`);
      if (row.length > columns) throw new Error(`${where}: ${label} has ${row.length} cells but the header has ${columns}. Shorten the ${name} or add a header column.`);
      return head.map((_, c) => {
        const v = c < row.length ? row[c] : "";
        if (typeof v === "number" && Number.isFinite(v)) return v;
        if (typeof v !== "string") throw new Error(`${where}: ${label}, cell ${c + 1} must be text or a number.`);
        return text(v, where, "cell", MAX_CELL, true, true);
      });
    };
    const body = rows.map((row, r) => checkRow(row, "row", `row ${r + 1}`));
    const foot = footer === undefined ? undefined : checkRow(footer, "footer", "footer");
    const xml = tableXml(head, body, foot, 3);
    if (!xml) throw new Error(`Slide ${n}: the table has too much text for one slide. Shorten the cells or put some rows on another slide.`);
    return xml;
  }

  const now = new Date().toISOString().slice(0, 19) + "Z";
  const hasNotes = notes > 0;
  types.push(
    override("ppt/presentation.xml", "officedocument.presentationml.presentation.main"), override("ppt/slideMasters/slideMaster1.xml", "officedocument.presentationml.slideMaster"),
    ...[1, 2, 3].map(k => override(`ppt/slideLayouts/slideLayout${k}.xml`, "officedocument.presentationml.slideLayout")),
    override("ppt/theme/theme1.xml", "officedocument.theme"), override("ppt/presProps.xml", "officedocument.presentationml.presProps"),
    override("ppt/viewProps.xml", "officedocument.presentationml.viewProps"), override("ppt/tableStyles.xml", "officedocument.presentationml.tableStyles"),
    override("docProps/core.xml", "package.core-properties"), override("docProps/app.xml", "officedocument.extended-properties"));
  const add = (name: string, xml: string) => parts.set(name, part(xml));
  parts.set("_rels/.rels", part(`<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
    `<Relationship Id="rId3" Type="${rel}/extended-properties" Target="docProps/app.xml"/></Relationships>`));
  add("ppt/presentation.xml", `<p:presentation ${NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
    `${hasNotes ? '<p:notesMasterIdLst><p:notesMasterId r:id="rId6"/></p:notesMasterIdLst>' : ""}<p:sldIdLst>${slideIds.join("")}</p:sldIdLst>` +
    `<p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr></p:defaultTextStyle></p:presentation>`);
  const deck = (name: string, kind: string, target: string) => `<Relationship Id="rId${name}" Type="${rel}/${kind}" Target="${target}"/>`;
  add("ppt/_rels/presentation.xml.rels", `<Relationships xmlns="${pkg}">${deck("1", "slideMaster", "slideMasters/slideMaster1.xml")}${deck("2", "theme", "theme/theme1.xml")}` +
    `${deck("3", "presProps", "presProps.xml")}${deck("4", "viewProps", "viewProps.xml")}${deck("5", "tableStyles", "tableStyles.xml")}${hasNotes ? deck("6", "notesMaster", "notesMasters/notesMaster1.xml") : ""}${slideRels.join("")}</Relationships>`);
  add("ppt/slideMasters/slideMaster1.xml", master());
  parts.set("ppt/slideMasters/_rels/slideMaster1.xml.rels", relsOf([["slideLayout", "../slideLayouts/slideLayout1.xml"], ["slideLayout", "../slideLayouts/slideLayout2.xml"], ["slideLayout", "../slideLayouts/slideLayout3.xml"], ["theme", "../theme/theme1.xml"]]));
  layouts.forEach((xml, k) => {
    add(`ppt/slideLayouts/slideLayout${k + 1}.xml`, xml);
    parts.set(`ppt/slideLayouts/_rels/slideLayout${k + 1}.xml.rels`, relsOf([["slideMaster", "../slideMasters/slideMaster1.xml"]]));
  });
  add("ppt/theme/theme1.xml", theme("Plain"));
  if (hasNotes) {
    add("ppt/notesMasters/notesMaster1.xml", notesMaster());
    parts.set("ppt/notesMasters/_rels/notesMaster1.xml.rels", relsOf([["theme", "../theme/theme2.xml"]]));
    add("ppt/theme/theme2.xml", theme("Plain notes"));
    types.push(override("ppt/notesMasters/notesMaster1.xml", "officedocument.presentationml.notesMaster"), override("ppt/theme/theme2.xml", "officedocument.theme"));
  }
  add("ppt/presProps.xml", `<p:presentationPr ${NS}/>`);
  add("ppt/viewProps.xml", `<p:viewPr ${NS}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr></p:viewPr>`);
  add("ppt/tableStyles.xml", `<a:tblStyleLst xmlns:a="${a}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`);
  add("docProps/core.xml", `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
  add("docProps/app.xml", `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>OpenAgentd</Application><PresentationFormat>Widescreen</PresentationFormat><Slides>${slideIds.length}</Slides><Notes>${notes}</Notes></Properties>`);
  add("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${charts ? '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>' : ""}${types.join("")}</Types>`);
  return pack(parts);
}

// Reading the charts of an Office file: the relationships that point to chart parts, and the values a chart part caches.
// Shared by .pptx and .docx.
import { decode, parseNs } from "./_xml.ts";

export type Series = { name?: string; categories: string[]; values: (number | null)[] };
export type Chart = { title?: string; series: Series[] };

export type Relationship = { id: string; type: string; target: string };

// The part that `target` names, written relative to the part `from` as in a .rels file.
function resolve(from: string, target: string): string {
  const path = target.startsWith("/") ? [] : from.split("/").slice(0, -1);
  for (const segment of target.split("/")) {
    if (segment === "..") path.pop();
    else if (segment !== "." && segment !== "") path.push(segment);
  }
  return path.join("/");
}

// The internal relationships of a part, or none when it has no .rels part.
export function relationships(parts: Map<string, Uint8Array>, part: string): Relationship[] {
  const slash = part.lastIndexOf("/");
  const rels = parts.get(`${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`);
  const found: Relationship[] = [];
  if (rels) {
    parseNs(decode(rels), {
      open(name, attrs) {
        if (name === "Relationship" && attrs.TargetMode !== "External") found.push({ id: attrs.Id, type: attrs.Type ?? "", target: resolve(part, attrs.Target ?? "") });
      },
    });
  }
  return found;
}

// A chart with more categories, or more values, than this in all its series, or more series than MAX_SERIES, is not read.
const MAX_POINTS = 100000;
const MAX_SERIES = 50;

// The cached values of a chart part, which is what PowerPoint shows; the workbook it was made from is
// never opened. A series has a name (c:tx), categories (c:cat, or c:xVal of a scatter chart) and
// values (c:val, or c:yVal), each a list of points (c:pt) at an index (idx) that may be left out of the
// list. A missing value is null and a missing category "". A category that is a number, such as a date
// with a format code, stays the number as written. Of multi-level categories, the first level is read.
// The title is that of the chart, not of an axis.
export function chartData(xml: string): Chart {
  type Field = "tx" | "cat" | "val";
  type Acc = { name?: string; cat: Map<number, string>; val: Map<number, string>; size: { cat: number; val: number } };
  const FIELDS: Record<string, Field> = { "c:tx": "tx", "c:cat": "cat", "c:xVal": "cat", "c:val": "val", "c:yVal": "val" };
  const path: string[] = [];
  const series: Series[] = [];
  const paragraphs: string[] = [];
  let acc: Acc | null = null;
  let field: Field | null = null;
  let hasTitle = false;
  let inTitle = false;
  let inText = false;
  let levels = 0;
  let stored = 0; // the points read so far
  const lengths = { cat: 0, val: 0 }; // the length of the lists of the series so far
  let idx = -1; // the index of the c:pt being read
  let value: string | null = null; // the text of its c:v
  const point = (i: number, v: string) => {
    if (!acc || !field || i < 0 || i >= MAX_POINTS || ++stored > 2 * MAX_POINTS) throw new Error("chart");
    if (field === "tx") acc.name ??= v;
    else if (levels <= 1) acc[field].set(i, v);
  };
  parseNs(xml, {
    open(name, attrs) {
      const parent = path[path.length - 1];
      path.push(name);
      if (name === "c:ser") {
        if (series.length >= MAX_SERIES) throw new Error("chart");
        acc = { cat: new Map(), val: new Map(), size: { cat: 0, val: 0 } };
      }
      else if (acc && parent === "c:ser" && FIELDS[name]) { field = FIELDS[name]; levels = 0; }
      else if (name === "c:title" && parent === "c:chart") { hasTitle = true; inTitle = true; }
      else if (inTitle && name === "a:p") paragraphs.push("");
      else if (inTitle && name === "a:t") inText = true;
      else if (name === "c:lvl") levels++;
      else if (name === "c:ptCount" && acc && field && field !== "tx") {
        const n = Number(attrs.val);
        if (!(n >= 0 && n <= MAX_POINTS)) throw new Error("chart");
        acc.size[field] = Math.max(acc.size[field], n);
      } else if (name === "c:pt" && field) { idx = Number(attrs.idx); value = null; }
      else if (name === "c:v" && field) value = "";
    },
    text(text) {
      if (inText) paragraphs[paragraphs.length - 1] += text;
      else if (value !== null && path[path.length - 1] === "c:v") value += text;
    },
    close(name) {
      path.pop();
      const parent = path[path.length - 1];
      if (name === "a:t") inText = false;
      else if (name === "c:title" && parent === "c:chart") inTitle = false;
      else if (name === "c:v" && field && value !== null) {
        // A c:v of a c:pt is kept when the point closes; one of c:tx stands for the whole name.
        if (parent !== "c:pt") { point(0, value); value = null; }
      } else if (name === "c:pt" && field && value !== null) { point(idx, value); value = null; }
      else if (acc && parent === "c:ser" && FIELDS[name]) field = null;
      else if (name === "c:ser" && acc) {
        const list = <T,>(which: "cat" | "val", map: Map<number, string>, size: number, empty: T, make: (v: string) => T) => {
          let n = size;
          for (const i of map.keys()) if (i >= n) n = i + 1;
          // The lists are made only when they fit: a count in the file never sizes an array that does not.
          if ((lengths[which] += n) > MAX_POINTS) throw new Error("chart");
          return Array.from({ length: n }, (_, i) => (map.has(i) ? make(map.get(i)!) : empty));
        };
        series.push({
          ...(acc.name !== undefined && acc.name.trim() !== "" && { name: acc.name.normalize("NFC") }),
          categories: list("cat", acc.cat, acc.size.cat, "", v => v.normalize("NFC")),
          values: list("val", acc.val, acc.size.val, null as number | null, v => (v.trim() !== "" && Number.isFinite(Number(v)) ? Number(v) : null)),
        });
        acc = null;
      }
    },
  });
  const title = hasTitle ? paragraphs.map(p => p.normalize("NFC")).filter(p => p.trim() !== "").join(" ") : "";
  return { ...(title !== "" && { title }), series };
}

// The chart parts that `part` (a slide, or a part of a document) shows, by relationship id in the order
// given. A chart part that is missing or damaged is left out, and the rest of the file is still read.
// Charts are built while `left` characters of text are not used up (see chartSize); the first chart that
// goes past it is the last one returned.
export function chartsOf(parts: Map<string, Uint8Array>, part: string, ids: string[], left = Infinity): Chart[] {
  if (!ids.length) return [];
  const targets = new Map(relationships(parts, part).filter(rel => rel.type.endsWith("/chart")).map(rel => [rel.id, rel.target]));
  const charts: Chart[] = [];
  const built = new Map<string, Chart | null>(); // a chart shown again is read once
  for (const id of ids) {
    const target = targets.get(id);
    const bytes = target === undefined ? undefined : parts.get(target);
    if (!bytes) continue;
    if (!built.has(target!)) {
      try { built.set(target!, chartData(decode(bytes))); } catch { built.set(target!, null); /* damaged: skip this chart */ }
    }
    const chart = built.get(target!);
    if (!chart) continue;
    charts.push(chart);
    if ((left -= chartSize(chart)) < 0) break;
  }
  return charts;
}

// The characters of a chart's text and numbers, which count toward the text limit.
export const chartSize = (chart: Chart) => (chart.title?.length ?? 0) + chart.series.reduce(
  (n, s) => n + (s.name?.length ?? 0) + s.categories.reduce((m, c) => m + c.length, 0) + s.values.reduce((m: number, v) => m + String(v).length, 0), 0);

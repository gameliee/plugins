import { only } from "./_docx_write.ts";
import { escape } from "./_xml.ts";

// A chart part (c:chartSpace) for a slide: bar, column, line or pie, with its values cached in the part, as
// PowerPoint caches them, and the rows of the workbook that the part points to, which the caller embeds so that
// "Edit Data" works and Quick Look, which draws a chart from the workbook only, shows it.
// Series use the theme's accent colours in order.

const MAX_CATEGORIES = 50, MAX_SERIES = 6;
const TYPES = ["bar", "column", "line", "pie"];

type Json = Record<string, unknown>;
// Checks and returns a text of at most `max` characters (see write_pptx).
export type Text = (value: unknown, where: string, name: string, max: number) => string;

const pts = (values: (string | number | null)[]) =>
  `<c:ptCount val="${values.length}"/>${values.map((v, i) => v === null ? "" : `<c:pt idx="${i}"><c:v>${escape(String(v))}</c:v></c:pt>`).join("")}`;
// Accent colour n (from 0); past the sixth the colours repeat, darker.
const colour = (n: number) => {
  const dark = Math.floor(n / 6);
  return `<a:schemeClr val="accent${n % 6 + 1}"${dark ? `><a:lumMod val="${Math.max(25000, 100000 - 15000 * dark)}"/></a:schemeClr>` : "/>"}`;
};
const line = (width: number, rgb: string) => `<a:ln w="${width}"><a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill></a:ln>`;

export function chartPart(value: unknown, where: string, text: Text): { xml: string; rows: (string | number | null)[][] } {
  if (typeof value !== "object" || value === null || Array.isArray(value)) throw new Error(`${where}: chart must be an object.`);
  const chart = value as Json;
  only(chart, where, ["type", "title", "categories", "series"]);
  const type = chart.type as string;
  if (!TYPES.includes(type)) throw new Error(`${where}: type must be ${TYPES.slice(0, -1).join(", ")} or pie.`);
  const title = chart.title === undefined ? undefined : text(chart.title, where, "title", 150);
  const { categories, series } = chart;
  if (!Array.isArray(categories) || categories.length < 1 || categories.length > MAX_CATEGORIES) throw new Error(`${where}: categories must be a list of 1 to ${MAX_CATEGORIES} texts.`);
  const cats = categories.map((c, i) => text(c, where, `category ${i + 1}`, 100));
  if (!Array.isArray(series) || series.length < 1 || series.length > MAX_SERIES) throw new Error(`${where}: series must be a list of 1 to ${MAX_SERIES} series.`);
  if (type === "pie" && series.length !== 1) throw new Error(`${where}: a pie chart has exactly 1 series.`);
  const n = cats.length;
  const rows: (string | number | null)[][] = [[null], ...cats.map(c => [c])];
  const sers = series.map((s: unknown, i) => {
    const at = `${where}: series ${i + 1}`;
    if (typeof s !== "object" || s === null || Array.isArray(s)) throw new Error(`${at} must be an object with a name and values.`);
    only(s as Json, at, ["name", "values"]);
    const name = text((s as Json).name, at, "name", 100), values = (s as Json).values;
    if (!Array.isArray(values)) throw new Error(`${at}: values must be a list of numbers or null.`);
    if (values.length !== n) throw new Error(`${at} has ${values.length} values but there are ${n} categories.`);
    values.forEach((v, k) => {
      if (v !== null && !(typeof v === "number" && Number.isFinite(v))) throw new Error(`${at}, value ${k + 1} must be a number or null.`);
    });
    rows[0].push(name);
    values.forEach((v, k) => rows[k + 1].push(v));
    const col = "BCDEFG"[i];
    const fill = `<a:solidFill>${colour(i)}</a:solidFill>`;
    let look = "";
    if (type === "line") look = `<c:spPr><a:ln w="31750" cap="rnd"><a:solidFill>${colour(i)}</a:solidFill><a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>${fill}<a:ln><a:noFill/></a:ln></c:spPr></c:marker>`;
    else if (type === "pie") {
      look = cats.map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill>${colour(k)}</a:solidFill><a:ln w="19050"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:ln></c:spPr></c:dPt>`).join("") +
        `<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="1"/></c:dLbls>`;
    } else look = `<c:spPr>${fill}</c:spPr><c:invertIfNegative val="0"/>`;
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Sheet1!$${col}$1</c:f><c:strCache>${pts([name])}</c:strCache></c:strRef></c:tx>${look}` +
      `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${n + 1}</c:f><c:strCache>${pts(cats)}</c:strCache></c:strRef></c:cat>` +
      `<c:val><c:numRef><c:f>Sheet1!$${col}$2:$${col}$${n + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode>${pts(values)}</c:numCache></c:numRef></c:val>${type === "line" ? '<c:smooth val="0"/>' : ""}</c:ser>`;
  }).join("");
  const axes = '<c:axId val="111"/><c:axId val="222"/>';
  const horizontal = type === "bar";
  // The first category of a horizontal bar chart is at the top, and its value axis stays at the bottom.
  const plot = type === "pie" ? `<c:pieChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/></c:pieChart>`
    : (type === "line" ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}<c:marker val="1"/>${axes}</c:lineChart>`
      : `<c:barChart><c:barDir val="${horizontal ? "bar" : "col"}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${sers}<c:gapWidth val="80"/>${axes}</c:barChart>`) +
      `<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="${horizontal ? "maxMin" : "minMax"}"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? "l" : "b"}"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr>${line(9525, "7F7F7F")}</c:spPr><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
      `<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? "b" : "l"}"/><c:majorGridlines><c:spPr>${line(6350, "D9D9D9")}</c:spPr></c:majorGridlines><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:crossAx val="111"/><c:crosses val="${horizontal ? "max" : "autoZero"}"/><c:crossBetween val="between"/></c:valAx>`;
  const heading = title === undefined ? "" : `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1800" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="1800" b="1"/><a:t>${escape(title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
  const legend = type === "pie" ? "r" : series.length > 1 ? "b" : "";
  const size = n <= 8 ? 1400 : n <= 16 ? 1200 : 1000;
  const xml = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<c:date1904 val="0"/><c:roundedCorners val="0"/><c:chart>${heading}<c:autoTitleDeleted val="${title === undefined ? 1 : 0}"/><c:plotArea><c:layout/>${plot}</c:plotArea>` +
    `${legend ? `<c:legend><c:legendPos val="${legend}"/><c:overlay val="0"/></c:legend>` : ""}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
    `<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`;
  return { xml, rows };
}

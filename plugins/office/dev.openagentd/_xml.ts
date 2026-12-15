import { SaxesParser } from "./_deps.js";
import { finish, SLICE_BYTES, type Job } from "./_job.ts";

// The plugin sandbox has no TextEncoder or fatal TextDecoder. Never substitute
// replacement characters: a changed SKU can match a different price.
export function encode(text: string): Uint8Array {
  const bytes = new Uint8Array(text.length * 3);
  let i = 0;
  for (let n = 0; n < text.length; n++) {
    let cp = text.charCodeAt(n);
    if (cp < 128) {
      bytes[i++] = cp;
      continue;
    }
    if (cp >= 0xd800 && cp <= 0xdfff) {
      const low = text.charCodeAt(n + 1);
      if (cp > 0xdbff || !(low >= 0xdc00 && low <= 0xdfff)) throw new Error("Invalid Unicode text.");
      cp = 0x10000 + ((cp - 0xd800) << 10) + (low - 0xdc00);
      n++;
    }
    if (cp >= 65536) {
      bytes[i++] = 240 | (cp >> 18);
      bytes[i++] = 128 | ((cp >> 12) & 63);
    } else if (cp >= 2048) bytes[i++] = 224 | (cp >> 12);
    bytes[i++] = cp < 2048 ? 192 | (cp >> 6) : 128 | ((cp >> 6) & 63);
    bytes[i++] = 128 | (cp & 63);
  }
  return bytes.subarray(0, i);
}

export function decode(bytes: Uint8Array): string {
  // Each byte as one character (a native copy, in slices small enough for apply), then the host's own strict
  // UTF-8 reader through the global escape (not the XML escape below): it refuses overlong forms, surrogates,
  // values above U+10FFFF and cut-off sequences. A byte loop here took a third of the time to read a large worksheet.
  const chunks: string[] = [];
  for (let k = 0; k < bytes.length; k += 8192) chunks.push(String.fromCharCode.apply(null, bytes.subarray(k, k + 8192) as unknown as number[]));
  try {
    return decodeURIComponent(globalThis.escape(chunks.join("")));
  } catch {
    throw new Error("This file is not valid UTF-8. Save a UTF-8 copy and try again.");
  }
}

export function escape(text: string): string {
  if (/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/.test(text)) throw new Error("Remove unsupported control characters from the text.");
  if (!/[&<>"'\r]/.test(text)) return text;
  return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;").replaceAll("'", "&apos;").replaceAll("\r", "&#13;");
}

type Handlers = {
  open?(name: string, attrs: Record<string, string>, end: number, raw: string): void;
  text?(value: string): void;
  close?(name: string, end: number): void;
};

export const parse = (xml: string, handlers: Handlers): void => finish(parseSteps(xml, handlers));

// The same with namespaces. The handlers get the names Word writes, whatever prefixes the file uses: an element
// or attribute in a WordprocessingML, DrawingML, PresentationML, chart, markup compatibility or relationships
// namespace (transitional or strict) is named with its usual prefix (w:p, a:t, p:sp, c:chart, r:id, mc:Choice; a
// relationship is Relationship), one with no namespace by its local name, and one in any other namespace as
// {uri}local, so that it matches nothing. With `select`, an mc:AlternateContent shows one branch, the way Word
// reads it: the first mc:Choice whose Requires namespaces are all understood, else the mc:Fallback. The
// handlers do not see the mc:AlternateContent, mc:Choice or mc:Fallback elements, nor what is in a branch not shown.
// `open` also gets the name as the file writes it, for markup that is put back into the file.
export const parseNs = (xml: string, handlers: Handlers, select = true): void => finish(parseSteps(xml, handlers, SLICE_BYTES, { select }));

const PREFIXES: Record<string, string> = {
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "w",
  "http://purl.oclc.org/ooxml/wordprocessingml/main": "w",
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships": "r",
  "http://purl.oclc.org/ooxml/officeDocument/relationships": "r",
  "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
  "http://purl.oclc.org/ooxml/drawingml/main": "a",
  "http://schemas.openxmlformats.org/presentationml/2006/main": "p",
  "http://purl.oclc.org/ooxml/presentationml/main": "p",
  "http://schemas.openxmlformats.org/drawingml/2006/chart": "c",
  "http://purl.oclc.org/ooxml/drawingml/chart": "c",
  "http://schemas.openxmlformats.org/markup-compatibility/2006": "mc",
  "http://schemas.openxmlformats.org/package/2006/relationships": "",
  "http://www.w3.org/XML/1998/namespace": "xml",
};

// The namespaces of Requires that Word reads a mc:Choice for: those above and the extensions it has had since
// Word 2010 (shapes, groups, canvases, ink, the newer text, drawing and chart elements).
const UNDERSTOOD = new Set([
  ...Object.keys(PREFIXES),
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  "http://schemas.microsoft.com/office/word/2010/wordml",
  "http://schemas.microsoft.com/office/word/2012/wordml",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
  "http://schemas.microsoft.com/office/drawing/2010/main",
  "http://schemas.microsoft.com/office/drawing/2007/8/2/chart",
  "http://schemas.microsoft.com/office/powerpoint/2010/main",
  "http://schemas.microsoft.com/office/powerpoint/2012/main",
]);

function qualified(uri: string, prefix: string, local: string, raw: string): string {
  if (prefix === "xmlns" || raw === "xmlns") return raw;
  if (uri === "") return local;
  if (!Object.hasOwn(PREFIXES, uri)) return `{${uri}}${local}`;
  const known = PREFIXES[uri];
  return known === "" ? local : `${known}:${local}`;
}

// How a close tag is handled: handlers.close is called; nothing (a wrapper whose content is shown); the first
// element of a branch that is not shown; inside such a branch; an mc:AlternateContent.
const EMIT = 0, WRAP = 1, ROOT = 2, INSIDE = 3, ALTERNATE = 4;

// A handler throws this to end the parse early, when what is left of the XML is not wanted. The rest is not checked.
export const STOP = Symbol("stop parsing");

// The same, as a job that yields after every `slice` characters of XML (see _job.ts).
export function* parseSteps(xml: string, handlers: Handlers, slice = SLICE_BYTES, ns?: { select: boolean }): Job<void> {
  const parser = new SaxesParser(ns ? { xmlns: true } : undefined);
  let depth = 0;
  const kinds: number[] = []; // namespaces only: how each open element's end is handled
  const scopes: Record<string, string>[] = []; // the namespaces each open element declares
  const chosen: boolean[] = []; // a branch is shown, for each open mc:AlternateContent
  const alternates: number[] = []; // the depth of each of them
  let hidden = 0; // open branches that are not shown
  parser.on("xmldecl", decl => {
    if (decl.encoding && !/^utf-?8$/i.test(decl.encoding)) throw new Error("Save a UTF-8 Office document and try again.");
  });
  parser.on("error", () => { throw new Error("Damaged Office XML. Save a new copy and try again."); });
  parser.on("doctype", () => { throw new Error("Office XML with a DTD is not supported."); });
  // Whether every prefix of a Requires attribute is bound to a namespace Word understands.
  const understood = (requires: string | undefined) => {
    const prefixes = (requires ?? "").split(/\s+/).filter(Boolean);
    return prefixes.length > 0 && prefixes.every(prefix => {
      for (let i = scopes.length - 1; i >= 0; i--) if (prefix in scopes[i]) return UNDERSTOOD.has(scopes[i][prefix]);
      return false;
    });
  };
  parser.on("opentag", tag => {
    if (++depth > 128) throw new Error("Office XML is nested too deeply.");
    if (!ns) {
      handlers.open?.(tag.name, tag.attributes, parser.position, tag.name);
      return;
    }
    scopes.push(tag.ns);
    if (hidden) { kinds.push(INSIDE); return; }
    const name = qualified(tag.uri, tag.prefix, tag.local, tag.name);
    let kind = EMIT;
    if (ns.select && name === "mc:AlternateContent") {
      chosen.push(false);
      alternates.push(depth);
      kind = ALTERNATE;
    } else if (ns.select && (name === "mc:Choice" || name === "mc:Fallback") && alternates[alternates.length - 1] === depth - 1) {
      const top = chosen.length - 1;
      if (!chosen[top] && (name === "mc:Fallback" || understood(tag.attributes.Requires?.value))) { chosen[top] = true; kind = WRAP; }
      else { hidden++; kind = ROOT; }
    }
    kinds.push(kind);
    if (kind !== EMIT) return;
    const attributes: Record<string, string> = {};
    for (const key in tag.attributes) {
      const a = tag.attributes[key];
      attributes[qualified(a.uri, a.prefix, a.local, a.name)] = a.value;
    }
    handlers.open?.(name, attributes, parser.position, tag.name);
  });
  if (handlers.text) {
    const text = handlers.text;
    const read = ns ? (value: string) => { if (!hidden) text(value); } : text;
    parser.on("text", read);
    parser.on("cdata", read);
  }
  parser.on("closetag", tag => {
    if (!ns) handlers.close?.(tag.name, parser.position);
    else {
      scopes.pop();
      const kind = kinds.pop();
      if (kind === EMIT) handlers.close?.(qualified(tag.uri, tag.prefix, tag.local, tag.name), parser.position);
      else if (kind === ROOT) hidden--;
      else if (kind === ALTERNATE) { chosen.pop(); alternates.pop(); }
    }
    depth--;
  });
  let at = 0;
  try {
    do {
      parser.write(xml.slice(at, at + slice));
      at += slice;
      if (at < xml.length) yield;
    } while (at < xml.length);
    parser.close();
  } catch (error) {
    if (error !== STOP) throw error;
  }
}

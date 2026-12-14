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
  open?(name: string, attrs: Record<string, string>, end: number): void;
  text?(value: string): void;
  close?(name: string, end: number): void;
};

export const parse = (xml: string, handlers: Handlers): void => finish(parseSteps(xml, handlers));

// A handler throws this to end the parse early, when what is left of the XML is not wanted. The rest is not checked.
export const STOP = Symbol("stop parsing");

// The same, as a job that yields after every `slice` characters of XML (see _job.ts).
export function* parseSteps(xml: string, handlers: Handlers, slice = SLICE_BYTES): Job<void> {
  const parser = new SaxesParser();
  let depth = 0;
  parser.on("xmldecl", decl => {
    if (decl.encoding && !/^utf-?8$/i.test(decl.encoding)) throw new Error("Save a UTF-8 Office document and try again.");
  });
  parser.on("error", () => { throw new Error("Damaged Office XML. Save a new copy and try again."); });
  parser.on("doctype", () => { throw new Error("Office XML with a DTD is not supported."); });
  parser.on("opentag", tag => {
    if (++depth > 128) throw new Error("Office XML is nested too deeply.");
    handlers.open?.(tag.name, tag.attributes, parser.position);
  });
  if (handlers.text) {
    parser.on("text", handlers.text);
    parser.on("cdata", handlers.text);
  }
  parser.on("closetag", tag => {
    handlers.close?.(tag.name, parser.position);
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

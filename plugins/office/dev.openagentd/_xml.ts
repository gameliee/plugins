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
  const invalid = () => new Error("This file is not valid UTF-8. Save a UTF-8 copy and try again.");
  // UTF-16 code units, turned into text in slices small enough for fromCharCode.apply.
  const units = new Uint16Array(bytes.length);
  let n = 0;
  for (let i = 0; i < bytes.length;) {
    let cp = bytes[i++];
    if (cp >= 128) {
      if (cp < 194 || cp > 244) throw invalid();
      const count = cp < 224 ? 1 : cp < 240 ? 2 : 3;
      cp &= 63 >> count;
      for (let k = 0; k < count; k++) {
        const next = bytes[i++];
        if ((next & 192) !== 128) throw invalid();
        cp = (cp << 6) | (next & 63);
      }
      if ((count === 2 && cp < 2048) || (count === 3 && cp < 65536) ||
          (cp >= 0xd800 && cp <= 0xdfff) || cp > 0x10ffff) throw invalid();
    }
    if (cp >= 65536) {
      units[n++] = 0xd800 + ((cp - 65536) >> 10);
      units[n++] = 0xdc00 + ((cp - 65536) & 1023);
    } else units[n++] = cp;
  }
  const chunks: string[] = [];
  for (let k = 0; k < n; k += 8192) chunks.push(String.fromCharCode.apply(null, units.subarray(k, Math.min(k + 8192, n)) as unknown as number[]));
  return chunks.join("");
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
  do {
    parser.write(xml.slice(at, at + slice));
    at += slice;
    if (at < xml.length) yield;
  } while (at < xml.length);
  parser.close();
}

// Subset used by Office. Keep this self-contained: no node_modules in a plugin installation.
export function inflateSync(data: Uint8Array, options: { out: Uint8Array }): Uint8Array;
export function deflateSync(data: Uint8Array, options?: { level: 1 | 3 | 6 }): Uint8Array;

interface Tag {
  name: string;
  attributes: Record<string, string>;
  isSelfClosing: boolean;
}

export class SaxesParser {
  constructor(options?: { xmlns?: false; position?: boolean });
  readonly position: number;
  on(event: 'opentagstart', handler: (tag: Omit<Tag, 'isSelfClosing'>) => void): void;
  on(event: 'opentag' | 'closetag', handler: (tag: Tag) => void): void;
  on(event: 'text' | 'cdata' | 'doctype' | 'comment', handler: (text: string) => void): void;
  on(event: 'error', handler: (error: Error) => void): void;
  on(event: 'xmldecl', handler: (decl: { encoding?: string }) => void): void;
  write(xml: string): this;
  close(): this;
}

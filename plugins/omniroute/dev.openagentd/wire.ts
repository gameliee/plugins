// Which wire format a model is talked to in.
//
// OmniRoute translates between formats, but a model answers most faithfully on
// its own: thinking blocks, tool-call ids and cache control survive. So a
// Claude-family id goes out as Anthropic Messages (reusing OpenAgentd's own
// Anthropic provider, with its streaming and prompt caching), and everything
// else as OpenAI Chat Completions.

import { matchesAny, type ModelEntry } from "./catalog.ts";
import { PROVIDER_ALIASES, splitModelId } from "./registry.ts";

export type Wire = "anthropic" | "openai";

/** An override list entry: `<glob>=<wire>`, e.g. `cc/*=anthropic`. */
export interface WireOverride {
  pattern: string;
  wire: Wire;
}

/** `cc/*=anthropic, codex/*=openai` as overrides; malformed entries are dropped. */
export function parseOverrides(entries: string[]): WireOverride[] {
  const out: WireOverride[] = [];
  for (const raw of entries) {
    const [pattern, wire] = raw.split("=").map((s) => s.trim());
    if (!pattern || (wire !== "anthropic" && wire !== "openai")) continue;
    out.push({ pattern, wire });
  }
  return out;
}

export interface WireOptions {
  /** `auto`, or one wire forced for every model. */
  mode?: string;
  overrides?: WireOverride[];
  /** The cached catalog, for the `owned_by` of an id with no provider prefix. */
  catalog?: ModelEntry[];
}

/** Whether a provider prefix or owner is Anthropic's. */
const isAnthropic = (name: string): boolean => PROVIDER_ALIASES[name.toLowerCase()] === "anthropic";

/**
 * The wire format for `model`. An explicit override wins, then a forced mode,
 * then the model's provider; anything unrecognised speaks OpenAI, which is
 * what every non-Claude upstream behind OmniRoute does natively.
 */
export function wireFor(model: string, opts: WireOptions = {}): Wire {
  for (const o of opts.overrides ?? []) if (matchesAny(model, [o.pattern])) return o.wire;
  if (opts.mode === "anthropic" || opts.mode === "openai") return opts.mode;
  const { prefixes } = splitModelId(model);
  if (prefixes.some(isAnthropic)) return "anthropic";
  if (prefixes.length) return "openai";
  const owner = (opts.catalog ?? []).find((m) => m.id === model)?.owned_by ?? "";
  return owner && isAnthropic(owner) ? "anthropic" : "openai";
}

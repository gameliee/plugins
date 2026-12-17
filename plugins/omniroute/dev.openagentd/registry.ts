// Turning the OmniRoute catalog into model metadata OpenAgentd understands.
//
// Two routes, both fed by the cached catalog:
//
//  a. `modelRegistryAliases` on the provider — `omniroute:<id>` pointing at the
//     registry key of the model it really routes to, so OpenAgentd reuses the
//     context window, prices and capabilities it already has from models.dev.
//     The host reads this map when the module loads and rebuilds the registry
//     when it changes; a pair whose target is unknown is simply never resolved,
//     so an over-eager guess costs nothing.
//  b. `model_registry.yaml` text — for models models.dev does not know, where
//     OmniRoute's own price and the probed context window are all there is.
//
// No `openagentd` import: the tests run this file directly.

import { type ModelEntry, type PerMillion, perMillion } from "./catalog.ts";

/**
 * OmniRoute's provider prefixes mapped onto OpenAgentd provider ids. The left
 * side holds both OmniRoute's short alias and its canonical provider id, since
 * a catalog can be fetched either way (`?prefix=`).
 */
export const PROVIDER_ALIASES: Record<string, string> = {
  // Anthropic
  cc: "anthropic",
  claude: "anthropic",
  anthropic: "anthropic",
  "claude-code": "anthropic",
  // OpenAI
  oai: "openai",
  openai: "openai",
  codex: "openai",
  chatgpt: "openai",
  // Google
  gemini: "googlegenai",
  google: "googlegenai",
  googleaistudio: "googlegenai",
  antigravity: "googlegenai",
  agy: "googlegenai",
  vertex: "vertexai",
  vertexai: "vertexai",
  // Z.AI
  glm: "zai",
  zai: "zai",
  zhipu: "zai",
  // the rest
  xai: "xai",
  grok: "xai",
  deepseek: "deepseek",
  openrouter: "openrouter",
  or: "openrouter",
  nvidia: "nvidia",
  nim: "nvidia",
  bedrock: "bedrock",
  cloudflare: "cf",
  cf: "cf",
  copilot: "copilot",
  github: "copilot",
  opencode: "opencode",
};

/** Prefixes OmniRoute adds that are not providers; stripped before mapping. */
const SYNTHETIC_PREFIXES = ["claude-3-omniroute-no-thinking", "no-think", "omniroute"];

/** Owners whose rows are routes, not models: they borrow no metadata. */
const NON_MODEL_OWNERS = ["combo", "omniroute"];

/** Suffixes OmniRoute appends for reasoning-effort variants of one model. */
const EFFORT_SUFFIXES = ["-low", "-medium", "-high", "-minimal", "-max"];

export interface RegistryTarget {
  /** The OmniRoute id, as sent to the gateway. */
  id: string;
  /** The registry key it borrows metadata from, e.g. `anthropic:claude-sonnet-4-6`. */
  target: string;
}

/** An id split into OmniRoute's prefix chain and the bare model name. */
export function splitModelId(id: string): { prefixes: string[]; model: string } {
  const parts = id.split("/").filter((p) => p !== "");
  if (parts.length < 2) return { prefixes: [], model: parts[0] ?? id };
  return { prefixes: parts.slice(0, -1), model: parts[parts.length - 1] };
}

/**
 * The registry key an OmniRoute id borrows its metadata from, or null when its
 * provider is unknown, it is a combo, or it carries no provider prefix at all.
 */
export function registryTarget(entry: ModelEntry): string | null {
  const owner = (entry.owned_by ?? "").toLowerCase();
  if (NON_MODEL_OWNERS.includes(owner)) return null;
  const { prefixes, model } = splitModelId(entry.id);
  const usable = prefixes.filter((p) => !SYNTHETIC_PREFIXES.includes(p.toLowerCase()));
  // The provider prefix is the last one left (`no-think/claude/opus` → `claude`).
  const prefix = usable.length ? usable[usable.length - 1].toLowerCase() : owner;
  const provider = PROVIDER_ALIASES[prefix];
  if (!provider || !model) return null;
  return `${provider}:${bareModel(model)}`;
}

/** A model name with OmniRoute's reasoning-effort suffix removed. */
export function bareModel(model: string): string {
  const lower = model.toLowerCase();
  for (const s of EFFORT_SUFFIXES) {
    if (lower.endsWith(s) && lower.length > s.length) return model.slice(0, -s.length);
  }
  return model;
}

/**
 * `modelRegistryAliases` for the provider: `omniroute:<id>` → the registry key
 * of the model behind it. Ids whose provider is unknown are left out, so they
 * keep whatever `model_registry.yaml` says about them.
 */
export function registryAliases(models: ModelEntry[]): Record<string, string> {
  const out: Record<string, string> = {};
  for (const m of models) {
    const target = registryTarget(m);
    if (target) out[`omniroute:${m.id}`] = target;
  }
  return out;
}

/** The ids with no alias target: the ones that need an overlay entry to be known. */
export function unmappedModels(models: ModelEntry[]): ModelEntry[] {
  return models.filter((m) => registryTarget(m) === null);
}

export interface OverlayEntry {
  key: string;
  cost?: PerMillion;
  contextLength?: number;
}

/** One overlay entry per model that has a price or a known context window. */
export function overlayEntries(models: ModelEntry[], contexts: Record<string, number> = {}): OverlayEntry[] {
  const out: OverlayEntry[] = [];
  for (const m of models) {
    const cost = perMillion(m.pricing);
    const contextLength = m.context_length ?? contexts[m.id];
    if (!cost && !contextLength) continue;
    out.push({ key: `omniroute:${m.id}`, ...(cost ? { cost } : {}), ...(contextLength ? { contextLength } : {}) });
  }
  return out;
}

/** A YAML scalar key, quoted because OmniRoute ids carry `/`, `:` and `.`. */
function yamlKey(key: string): string {
  return `"${key.replace(/\\/g, "\\\\").replace(/"/g, '\\"')}"`;
}

/** A price as plain decimal text: YAML has no exponent-free number formatting. */
function yamlNumber(n: number): string {
  if (!Number.isFinite(n)) return "0";
  if (Number.isInteger(n)) return String(n);
  return n.toFixed(10).replace(/0+$/, "").replace(/\.$/, "");
}

/**
 * `model_registry.yaml` text for `entries`. The keys are lower-cased, which is
 * what OpenAgentd does when it reads the overlay, so a merge never duplicates
 * an entry that differs only in case.
 */
export function overlayYaml(entries: OverlayEntry[]): string {
  const lines: string[] = [];
  for (const e of [...entries].sort((a, b) => a.key.localeCompare(b.key))) {
    lines.push(`${yamlKey(e.key.toLowerCase())}:`);
    if (e.contextLength) {
      lines.push("  limits:");
      lines.push(`    context_length: ${Math.floor(e.contextLength)}`);
    }
    if (e.cost) {
      lines.push("  cost:");
      for (const k of ["input", "output", "cache_read", "cache_write"] as const) {
        const v = e.cost[k];
        if (v !== undefined) lines.push(`    ${k}: ${yamlNumber(v)}`);
      }
    }
  }
  return lines.length ? `${lines.join("\n")}\n` : "";
}

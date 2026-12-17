// The OmniRoute model catalog: reading `GET /v1/models`, scoping it, and
// reading prices and context windows out of it.
//
// No `openagentd` import, so the tests run this file directly (see
// plugins/media-generation/dev.openagentd/backends.ts for the same split).

/** The price object an entry carries when OmniRoute knows the model's price. */
export interface Pricing {
  /** USD per token, decimal strings (OpenRouter-compatible). */
  prompt?: string;
  completion?: string;
  input_cache_read?: string;
  input_cache_write?: string;
  /** USD per 1M tokens, numbers (earlier catalog versions, still emitted). */
  input?: number;
  output?: number;
  cached?: number;
  cache_creation?: number;
  reasoning?: number;
}

/** One row of `GET /v1/models`. */
export interface ModelEntry {
  id: string;
  owned_by?: string;
  name?: string;
  /** Catalog surface; a row without one is a chat model. */
  type?: string;
  pricing?: Pricing;
  /** A `dual`-mode mirror points at its primary id. */
  parent?: string;
  /** Rarely present; a lower bound learned from a `min_context` probe otherwise. */
  context_length?: number;
}

/** What the plugin caches in its data folder between runs. */
export interface CachedCatalog {
  /** Seconds since the epoch. */
  fetched_at: number;
  /** The `?prefix=` the catalog was fetched with. */
  prefix: string;
  models: ModelEntry[];
}

/** USD per 1M tokens, the shape `model_registry.yaml` wants under `cost`. */
export interface PerMillion {
  input?: number;
  output?: number;
  cache_read?: number;
  cache_write?: number;
}

/** How the catalog is narrowed before the user ever sees it. */
export interface Scope {
  /** Keep only ids matching one of these globs (empty: keep all). */
  allow?: string[];
  /** Drop ids matching one of these globs; checked first. */
  deny?: string[];
  /** Catalog surface (`chat`, `embedding`, …); rows without a `type` are `chat`. */
  kind?: string;
  /** Every listed capability must be true, server-side. */
  capabilities?: string[];
  minContext?: number;
  /** `alias` (one id per model), `canonical`, or `dual` (the server default). */
  prefix?: string;
}

export const CAPABILITIES = ["attachment", "reasoning", "structured_output", "temperature", "thinking", "tool_calling", "vision"];
export const KINDS = ["chat", "audio", "embedding", "image", "moderation", "music", "rerank", "video"];
export const PREFIXES = ["alias", "canonical", "dual"];

/**
 * Context sizes probed with `POST /v1/models/query`. Eleven requests give every
 * model in the catalog a lower bound, instead of one bisection per model.
 */
export const CONTEXT_PROBES = [8192, 16384, 32768, 65536, 131072, 200000, 262144, 400000, 524288, 1000000, 2000000];

/** Trailing `/` and a trailing `/v1` removed, so `base + "/v1/…"` is right either way. */
export function normalizeBaseUrl(raw: unknown): string {
  const text = typeof raw === "string" ? raw.trim() : "";
  if (!text) return "";
  return text.replace(/\/+$/, "").replace(/\/v1$/i, "").replace(/\/+$/, "");
}

/** A glob of `*` and `?` as an anchored, case-insensitive regular expression. */
export function globToRegExp(pattern: string): RegExp {
  const body = pattern
    .trim()
    .replace(/[.+^${}()|[\]\\]/g, "\\$&")
    .replace(/\*/g, ".*")
    .replace(/\?/g, ".");
  return new RegExp(`^${body}$`, "i");
}

/** Whether `id` matches any of `patterns` (an empty list matches nothing). */
export function matchesAny(id: string, patterns: string[] | undefined): boolean {
  return (patterns ?? []).some((p) => p.trim() !== "" && globToRegExp(p).test(id));
}

/** A comma- or newline-separated setting as a list, blanks dropped. */
export function splitList(raw: unknown): string[] {
  if (Array.isArray(raw)) return raw.map((v) => String(v).trim()).filter(Boolean);
  if (typeof raw !== "string") return [];
  return raw
    .split(/[,\n]/)
    .map((s) => s.trim())
    .filter(Boolean);
}

/** `{object:"list",data:[…]}`, a bare array, or `{models:[…]}`; junk rows dropped. */
export function parseCatalog(body: unknown): ModelEntry[] {
  const rows = Array.isArray(body)
    ? body
    : Array.isArray((body as any)?.data)
      ? (body as any).data
      : Array.isArray((body as any)?.models)
        ? (body as any).models
        : [];
  const out: ModelEntry[] = [];
  const seen = new Set<string>();
  for (const row of rows) {
    const id = typeof row === "string" ? row : typeof row?.id === "string" ? row.id.trim() : "";
    if (!id || seen.has(id)) continue;
    seen.add(id);
    const r = typeof row === "string" ? {} : row;
    const entry: ModelEntry = { id };
    if (typeof r.owned_by === "string") entry.owned_by = r.owned_by;
    if (typeof r.name === "string") entry.name = r.name;
    if (typeof r.type === "string") entry.type = r.type;
    if (typeof r.parent === "string") entry.parent = r.parent;
    const ctx = Number(r.context_length ?? r?.limits?.context_length);
    if (Number.isFinite(ctx) && ctx > 0) entry.context_length = Math.floor(ctx);
    if (r.pricing && typeof r.pricing === "object") entry.pricing = r.pricing as Pricing;
    out.push(entry);
  }
  return out;
}

/** The client-side half of a scope: the globs, applied to ids. */
export function scopeModels(models: ModelEntry[], scope: Scope): ModelEntry[] {
  const allow = (scope.allow ?? []).filter((p) => p.trim() !== "");
  return models.filter((m) => !matchesAny(m.id, scope.deny) && (allow.length === 0 || matchesAny(m.id, allow)));
}

/** The query string for `GET /v1/models` (no leading `?` when empty). */
export function catalogQuery(scope: Scope): string {
  const parts: string[] = [];
  const prefix = scope.prefix && PREFIXES.includes(scope.prefix) ? scope.prefix : "alias";
  parts.push(`prefix=${prefix}`);
  for (const c of scope.capabilities ?? []) if (CAPABILITIES.includes(c)) parts.push(`capability=${encodeURIComponent(c)}`);
  if (scope.kind && KINDS.includes(scope.kind)) parts.push(`kind=${encodeURIComponent(scope.kind)}`);
  if (Number.isFinite(scope.minContext) && (scope.minContext as number) > 0) parts.push(`min_context=${Math.floor(scope.minContext as number)}`);
  return parts.join("&");
}

const perToken = (v: unknown): number | undefined => {
  const n = typeof v === "string" || typeof v === "number" ? Number(v) : NaN;
  return Number.isFinite(n) && n >= 0 ? n * 1e6 : undefined;
};
const perMillionField = (v: unknown): number | undefined => {
  const n = typeof v === "number" ? v : typeof v === "string" ? Number(v) : NaN;
  return Number.isFinite(n) && n >= 0 ? n : undefined;
};

/**
 * Prices as USD per 1M tokens. The numeric fields are used when present, and
 * the per-token decimal strings otherwise; a free model keeps its explicit `0`.
 */
export function perMillion(pricing: Pricing | undefined): PerMillion | undefined {
  if (!pricing || typeof pricing !== "object") return undefined;
  const out: PerMillion = {
    input: perMillionField(pricing.input) ?? perToken(pricing.prompt),
    output: perMillionField(pricing.output) ?? perToken(pricing.completion),
    cache_read: perMillionField(pricing.cached) ?? perToken(pricing.input_cache_read),
    cache_write: perMillionField(pricing.cache_creation) ?? perToken(pricing.input_cache_write),
  };
  for (const k of Object.keys(out) as (keyof PerMillion)[]) if (out[k] === undefined) delete out[k];
  return Object.keys(out).length ? out : undefined;
}

/**
 * Context lower bounds from probe results: `passed[n]` is the set of ids that
 * `min_context=n` still listed. A model's bound is the largest probe it passed.
 */
export function bucketContexts(passed: { threshold: number; ids: Iterable<string> }[]): Record<string, number> {
  const out: Record<string, number> = {};
  for (const { threshold, ids } of [...passed].sort((a, b) => a.threshold - b.threshold)) {
    if (!Number.isFinite(threshold) || threshold <= 0) continue;
    for (const id of ids) if (!out[id] || out[id] < threshold) out[id] = threshold;
  }
  return out;
}

/** A catalog refreshed into the cache shape. */
export function cacheOf(models: ModelEntry[], prefix: string, now: number): CachedCatalog {
  return { fetched_at: Math.floor(now / 1000), prefix, models };
}

/** Whether a cache is older than `hours` (0 or less: never refresh on age). */
export function isStale(cache: CachedCatalog | null, hours: number, now: number): boolean {
  if (!cache) return true;
  if (!Number.isFinite(hours) || hours <= 0) return false;
  return Math.floor(now / 1000) - cache.fetched_at > hours * 3600;
}

/** A cache parsed from its stored text; `null` when missing or unreadable. */
export function parseCache(text: string | null): CachedCatalog | null {
  if (!text) return null;
  try {
    const v = JSON.parse(text);
    const models = parseCatalog(v?.models);
    if (!models.length) return null;
    const at = Number(v?.fetched_at);
    return { fetched_at: Number.isFinite(at) ? at : 0, prefix: typeof v?.prefix === "string" ? v.prefix : "alias", models };
  } catch {
    return null;
  }
}

// The OpenAI Chat Completions wire format, for every model OmniRoute fronts
// that does not speak Anthropic natively.
//
// OpenAgentd performs the I/O for an `http` provider instance: this file only
// builds the request, folds the SSE deltas and reads the final body. Its types
// mirror the host's (`types/openagentd.d.ts`) without importing `openagentd`,
// so the tests run it directly.

export interface ToolCall {
  id: string;
  type: "function";
  function: { name: string; arguments: string };
}
export interface ContentBlock {
  type: string;
  text?: string;
  url?: string;
  data?: string;
  media_type?: string;
  detail?: string;
}
export interface ChatMessage {
  role: string;
  content?: string | null;
  parts?: ContentBlock[] | null;
  reasoning_content?: string | null;
  tool_calls?: ToolCall[] | null;
  tool_call_id?: string;
  name?: string | null;
}
export interface Usage {
  prompt_tokens: number;
  completion_tokens: number;
  total_tokens: number;
  cached_tokens?: number | null;
  thoughts_tokens?: number | null;
}
export interface Delta {
  role?: string | null;
  content?: string | null;
  reasoning_content?: string | null;
  tool_calls?: { index?: number | null; id?: string | null; function?: { name?: string | null; arguments?: string | null } | null }[] | null;
}
export interface StreamEvent {
  delta?: Delta;
  finishReason?: string | null;
  usage?: Usage | null;
}
export interface ModelCall {
  messages: ChatMessage[];
  tools: Record<string, any>[] | null;
  kwargs: Record<string, any>;
  stream: boolean;
}
export interface HttpRequest {
  url: string;
  method?: string;
  headers?: Record<string, string>;
  body: any;
  timeoutMs?: number | null;
}

/** Kwargs OpenAgentd may pass that the Chat Completions body has no room for. */
const DROPPED_KWARGS = ["prompt_cache_key", "thinking", "stream", "model", "messages", "tools"];

/** `thinking_level` → OpenAI's `reasoning_effort`. */
const EFFORT = new Set(["minimal", "low", "medium", "high"]);

const text = (v: unknown): string => (typeof v === "string" ? v : "");

/** One message's content: a plain string, or the parts array vision models want. */
export function contentOf(m: ChatMessage): string | any[] | null {
  const parts = Array.isArray(m.parts) ? m.parts : [];
  const images = parts.filter((p) => p.type === "image_url" || p.type === "image_data");
  if (!images.length) return m.content ?? null;
  const out: any[] = [];
  if (text(m.content)) out.push({ type: "text", text: m.content });
  for (const p of parts) {
    if (p.type === "text" && text(p.text)) out.push({ type: "text", text: p.text });
    else if (p.type === "image_url" && text(p.url)) out.push({ type: "image_url", image_url: { url: p.url, ...(p.detail ? { detail: p.detail } : {}) } });
    else if (p.type === "image_data" && text(p.data)) out.push({ type: "image_url", image_url: { url: `data:${p.media_type || "image/png"};base64,${p.data}` } });
  }
  return out.length ? out : (m.content ?? null);
}

/** OpenAgentd's internal messages as Chat Completions messages. */
export function convertMessages(messages: ChatMessage[]): any[] {
  const out: any[] = [];
  for (const m of messages) {
    if (m.role === "tool") {
      out.push({ role: "tool", tool_call_id: m.tool_call_id ?? "", content: m.content ?? "" });
      continue;
    }
    if (m.role === "assistant") {
      const calls = (m.tool_calls ?? []).map((c) => ({ id: c.id, type: "function", function: { name: c.function?.name ?? "", arguments: c.function?.arguments ?? "" } }));
      const a: any = { role: "assistant", content: m.content ?? null };
      if (calls.length) a.tool_calls = calls;
      out.push(a);
      continue;
    }
    out.push({ role: m.role, content: contentOf(m) });
  }
  return out;
}

/** The kwargs that belong in the body, with `thinking_level` translated. */
export function convertKwargs(kwargs: Record<string, any>): Record<string, any> {
  const out: Record<string, any> = {};
  for (const [k, v] of Object.entries(kwargs ?? {})) {
    if (v === undefined || v === null || DROPPED_KWARGS.includes(k)) continue;
    if (k === "thinking_level") {
      if (EFFORT.has(String(v))) out.reasoning_effort = String(v);
      continue;
    }
    out[k] = v;
  }
  return out;
}

export interface RequestOptions {
  baseUrl: string;
  apiKey: string;
  model: string;
  /** Extra headers, e.g. `x-omniroute-connection` to pin one account. */
  headers?: Record<string, string>;
  timeoutMs?: number | null;
}

/** The `POST /v1/chat/completions` request for one call. */
export function buildRequest(call: ModelCall, opts: RequestOptions): HttpRequest {
  const body: Record<string, any> = {
    model: opts.model,
    messages: convertMessages(call.messages ?? []),
    stream: !!call.stream,
    ...convertKwargs(call.kwargs ?? {}),
  };
  if (call.tools && call.tools.length) body.tools = call.tools;
  if (call.stream) body.stream_options = { include_usage: true };
  return {
    url: `${opts.baseUrl}/v1/chat/completions`,
    method: "POST",
    headers: { Authorization: `Bearer ${opts.apiKey}`, "Content-Type": "application/json", ...(opts.headers ?? {}) },
    body,
    timeoutMs: opts.timeoutMs ?? null,
  };
}

/** A usage object from either spelling OmniRoute's upstreams use. */
export function convertUsage(u: any): Usage | null {
  if (!u || typeof u !== "object") return null;
  const n = (v: unknown) => (Number.isFinite(Number(v)) ? Number(v) : 0);
  const prompt = n(u.prompt_tokens ?? u.input_tokens);
  const completion = n(u.completion_tokens ?? u.output_tokens);
  const usage: Usage = { prompt_tokens: prompt, completion_tokens: completion, total_tokens: n(u.total_tokens) || prompt + completion };
  const cached = u.prompt_tokens_details?.cached_tokens ?? u.cached_tokens ?? u.cache_read_input_tokens;
  if (cached !== undefined && cached !== null) usage.cached_tokens = n(cached);
  const thoughts = u.completion_tokens_details?.reasoning_tokens ?? u.reasoning_tokens;
  if (thoughts !== undefined && thoughts !== null) usage.thoughts_tokens = n(thoughts);
  return usage;
}

/** One SSE payload as a stream event; `null` for a frame with nothing in it. */
export function parseStreamEvent(data: any): StreamEvent | null {
  if (!data || typeof data !== "object") return null;
  const usage = convertUsage(data.usage);
  const choice = Array.isArray(data.choices) ? data.choices[0] : undefined;
  if (!choice) return usage ? { usage } : null;
  const raw = choice.delta ?? {};
  const delta: Delta = {};
  if (typeof raw.role === "string") delta.role = raw.role;
  if (typeof raw.content === "string" && raw.content !== "") delta.content = raw.content;
  // Reasoning travels under three names depending on the upstream.
  const reasoning = raw.reasoning_content ?? raw.reasoning ?? raw.thinking;
  if (typeof reasoning === "string" && reasoning !== "") delta.reasoning_content = reasoning;
  if (Array.isArray(raw.tool_calls) && raw.tool_calls.length) {
    delta.tool_calls = raw.tool_calls.map((c: any, i: number) => ({
      index: Number.isFinite(c?.index) ? c.index : i,
      ...(typeof c?.id === "string" ? { id: c.id } : {}),
      function: { ...(typeof c?.function?.name === "string" ? { name: c.function.name } : {}), ...(typeof c?.function?.arguments === "string" ? { arguments: c.function.arguments } : {}) },
    }));
  }
  const event: StreamEvent = {};
  if (Object.keys(delta).length) event.delta = delta;
  if (typeof choice.finish_reason === "string") event.finishReason = choice.finish_reason;
  if (usage) event.usage = usage;
  return Object.keys(event).length ? event : null;
}

export interface AssistantMessage {
  role: "assistant";
  content?: string | null;
  reasoning_content?: string | null;
  tool_calls?: ToolCall[] | null;
}

/** The non-streaming body as the assistant message and its usage. */
export function parseResponse(data: any): { message: AssistantMessage; usage?: Usage | null } {
  const choice = Array.isArray(data?.choices) ? data.choices[0] : undefined;
  const m = choice?.message ?? {};
  const message: AssistantMessage = { role: "assistant", content: typeof m.content === "string" ? m.content : null };
  const reasoning = m.reasoning_content ?? m.reasoning ?? m.thinking;
  if (typeof reasoning === "string" && reasoning !== "") message.reasoning_content = reasoning;
  const calls = Array.isArray(m.tool_calls) ? m.tool_calls : [];
  if (calls.length) {
    message.tool_calls = calls.map((c: any, i: number) => ({
      id: typeof c?.id === "string" && c.id ? c.id : `call_${i}`,
      type: "function" as const,
      function: { name: c?.function?.name ?? "", arguments: typeof c?.function?.arguments === "string" ? c.function.arguments : JSON.stringify(c?.function?.arguments ?? {}) },
    }));
  }
  return { message, usage: convertUsage(data?.usage) };
}

export interface HttpErrorInfo {
  status: number;
  url: string;
  headers: [string, string][];
  body: string;
  stream: boolean;
}
export interface MappedError {
  /** `auth`, `rate_limit`, `not_found`, `unavailable` or `http`. */
  kind: string;
  message: string;
  retryAfterSeconds?: number;
}

/** OmniRoute's error envelope, in either of its two shapes. */
export function errorMessage(body: string): string {
  try {
    const v = JSON.parse(body);
    const e = v?.error ?? v;
    const parts = [e?.message, e?.code && e.code !== e?.message ? `(${e.code})` : ""].filter(Boolean);
    if (parts.length) return parts.join(" ");
  } catch {
    /* not JSON: the raw body is the best message there is */
  }
  return body.trim().slice(0, 500);
}

const headerOf = (headers: [string, string][], name: string): string | undefined =>
  headers.find(([k]) => k.toLowerCase() === name.toLowerCase())?.[1];

/**
 * An HTTP failure as something the user can act on. OmniRoute's own failure
 * modes get a sentence naming what to do, since "404" on a gateway that routes
 * 400 providers is otherwise a mystery.
 */
export function mapError(err: HttpErrorInfo, model: string): MappedError {
  const detail = errorMessage(err.body);
  const suffix = detail ? `: ${detail}` : "";
  switch (err.status) {
    case 401:
    case 403:
      return { kind: "auth", message: `OmniRoute rejected the API key${suffix}. Check Settings → Models → OmniRoute, and that the key is still active in the OmniRoute dashboard.` };
    case 404:
      return { kind: "not_found", message: `OmniRoute does not serve the model '${model}'${suffix}. Run the omniroute_models tool to see what this key can reach.` };
    case 429: {
      const retry = Number(headerOf(err.headers, "retry-after"));
      return {
        kind: "rate_limit",
        message: `OmniRoute is rate-limited${suffix}.`,
        ...(Number.isFinite(retry) && retry > 0 ? { retryAfterSeconds: retry } : {}),
      };
    }
    case 503:
      return { kind: "unavailable", message: `OmniRoute had no healthy route for '${model}'${suffix}. A subscription-only combo returns this when no plan quota is left.` };
    default:
      return { kind: "http", message: `OmniRoute returned ${err.status}${suffix}` };
  }
}

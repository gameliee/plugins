// `GET /api/usage/om-usage?format=json` as OpenAgentd's usage report, so the
// key's spend and its providers' quotas show in the run picker.
//
// The endpoint answers for the caller's own key, but only when the key has
// `allowUsageCommand` turned on in the OmniRoute dashboard; otherwise it is a
// 403, which is a setting to change rather than a fault to hide.

export interface UsageWindow {
  used_percent: number;
  window_minutes?: number | null;
  resets_at?: number | null;
}
export interface UsageLimit {
  limit_id?: string | null;
  limit_name?: string | null;
  primary?: UsageWindow | null;
  secondary?: UsageWindow | null;
  spend?: any;
  plan_type?: string | null;
}
export interface UsageResponse {
  provider: string;
  limits: UsageLimit[];
}

const num = (v: unknown): number | undefined => {
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
};

/** Seconds since the epoch from an ISO timestamp, or null. */
export function isoToEpoch(iso: unknown): number | null {
  if (typeof iso !== "string" || !iso) return null;
  const ms = Date.parse(iso);
  return Number.isFinite(ms) ? Math.floor(ms / 1000) : null;
}

/** `spent / limit` as a percentage, clamped; `undefined` without a real limit. */
export function usedPercent(spent: unknown, limit: unknown): number | undefined {
  const s = num(spent);
  const l = num(limit);
  if (s === undefined || l === undefined || l <= 0) return undefined;
  return Math.min(100, Math.max(0, (s / l) * 100));
}

/** The window names OmniRoute uses in a connection's `quotas` object. */
const WINDOW_MINUTES: Record<string, number> = {
  fiveHour: 300,
  five_hour: 300,
  session: 300,
  daily: 1440,
  day: 1440,
  weekly: 10080,
  week: 10080,
  monthly: 43200,
  month: 43200,
};

/** One `quotas` window as a usage window; `null` when it says nothing usable. */
export function quotaWindow(name: string, q: any): UsageWindow | null {
  if (!q || typeof q !== "object") return null;
  const used = num(q.usedPercent ?? q.used_percent) ?? (num(q.remainingPercent ?? q.remaining_percent) !== undefined ? 100 - (num(q.remainingPercent ?? q.remaining_percent) as number) : undefined);
  if (used === undefined) return null;
  const resets = isoToEpoch(q.resetsAtIso ?? q.resetAtIso ?? q.resets_at) ?? num(q.resetsAt) ?? null;
  return { used_percent: Math.min(100, Math.max(0, used)), window_minutes: WINDOW_MINUTES[name] ?? null, resets_at: resets };
}

/** The limits of one connection snapshot, longest window last. */
export function connectionLimit(snapshot: any): UsageLimit | null {
  if (!snapshot || typeof snapshot !== "object") return null;
  const quotas = snapshot.quotas && typeof snapshot.quotas === "object" ? snapshot.quotas : {};
  const windows = Object.entries(quotas)
    .map(([name, q]) => ({ name, w: quotaWindow(name, q) }))
    .filter((x): x is { name: string; w: UsageWindow } => x.w !== null)
    .sort((a, b) => (a.w.window_minutes ?? 0) - (b.w.window_minutes ?? 0));
  if (!windows.length) return null;
  const provider = typeof snapshot.provider === "string" ? snapshot.provider : "provider";
  return {
    limit_id: typeof snapshot.connectionId === "string" ? snapshot.connectionId : null,
    limit_name: provider,
    primary: windows[0].w,
    secondary: windows[1]?.w ?? null,
    ...(typeof snapshot.plan === "string" ? { plan_type: snapshot.plan } : {}),
  };
}

/** The key's own USD limits as one limit entry. */
export function personalLimit(personal: any): UsageLimit | null {
  if (!personal || typeof personal !== "object") return null;
  const daily = usedPercent(personal.dailySpentUsd, personal.dailyLimitUsd);
  const weekly = usedPercent(personal.weeklySpentUsd, personal.weeklyLimitUsd);
  const spent = num(personal.dailySpentUsd) ?? num(personal.weeklySpentUsd);
  if (daily === undefined && weekly === undefined && spent === undefined) return null;
  return {
    limit_id: "omniroute-key",
    limit_name: "API key spend",
    primary: daily === undefined ? null : { used_percent: daily, window_minutes: 1440, resets_at: isoToEpoch(personal.dailyResetAtIso) },
    secondary: weekly === undefined ? null : { used_percent: weekly, window_minutes: 10080, resets_at: isoToEpoch(personal.weeklyResetAtIso) },
    ...(spent === undefined ? {} : { spend: { amount: spent, currency: "USD" } }),
  };
}

/** The error a refusal carries, or null when the body is a real answer. */
export function usageRefusal(body: any): string | null {
  if (body && typeof body === "object" && body.allowed === false) {
    const message = body?.error?.message;
    return typeof message === "string" && message ? message : "the OmniRoute key may not read its own usage.";
  }
  return null;
}

/** `?format=json` as a usage report: the key's spend first, then each connection. */
export function parseUsage(body: any): UsageResponse {
  const limits: UsageLimit[] = [];
  const personal = personalLimit(body?.personal);
  if (personal) limits.push(personal);
  const seen = new Set<string>();
  const snapshots = [body?.provider, ...(Array.isArray(body?.providers) ? body.providers : [])];
  for (const s of snapshots) {
    const limit = connectionLimit(s);
    if (!limit) continue;
    const key = `${limit.limit_id ?? ""}:${limit.limit_name ?? ""}`;
    if (seen.has(key)) continue;
    seen.add(key);
    limits.push(limit);
  }
  return { provider: "omniroute", limits };
}

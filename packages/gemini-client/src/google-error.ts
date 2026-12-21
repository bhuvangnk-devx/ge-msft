/**
 * A content-free summary of a Google API error body, for error events and Copy diagnostics.
 *
 * Google answers errors as `{ error: { code, status, message, details } }` (streamAssist wraps it
 * in an array). The free-text `message` and field `description`s can echo request content, so they
 * are dropped. Only the HTTP status, the google.rpc status, ErrorInfo reasons and BadRequest field
 * paths are kept, and only when they look like identifiers. The result has no quote, `:`, `!` or
 * " — ", so the pane's diagnostics redactor keeps all of it.
 *
 * Returns undefined when the body is not a Google error, so the caller keeps its own fallback.
 */
export function summarizeGoogleError(
  operation: string,
  httpStatus: number,
  body: string,
): string | undefined {
  const err = parseError(body);
  if (!err) return undefined;
  const parts = [`${operation} failed (${httpStatus})`];
  const status = ident(err['status'], STATUS);
  if (status) parts.push(status);
  const reasons = new Set<string>();
  const fields = new Set<string>();
  const details = Array.isArray(err['details']) ? err['details'] : [];
  for (const d of details) {
    if (!isRecord(d)) continue;
    const reason = ident(d['reason'], STATUS);
    if (reason) reasons.add(reason);
    const violations = Array.isArray(d['fieldViolations']) ? d['fieldViolations'] : [];
    for (const v of violations) {
      const field = isRecord(v) ? ident(v['field'], FIELD) : undefined;
      if (field) fields.add(field);
    }
  }
  const list = (s: Set<string>) => [...s].slice(0, MAX_ITEMS).join(',');
  if (reasons.size) parts.push(`reason=${list(reasons)}`);
  if (fields.size) parts.push(`field=${list(fields)}`);
  return parts.join(' ');
}

const STATUS = /^[A-Z][A-Z0-9_]{0,63}$/;
const FIELD = /^[A-Za-z_][\w.[\]-]{0,79}$/;
const MAX_ITEMS = 5;

function ident(value: unknown, shape: RegExp): string | undefined {
  return typeof value === 'string' && shape.test(value) ? value : undefined;
}

function isRecord(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v);
}

function parseError(body: string): Record<string, unknown> | undefined {
  let json: unknown;
  try {
    json = JSON.parse(body);
  } catch {
    return undefined;
  }
  const first = Array.isArray(json) ? json[0] : json;
  const err = isRecord(first) ? first['error'] : undefined;
  return isRecord(err) ? err : undefined;
}

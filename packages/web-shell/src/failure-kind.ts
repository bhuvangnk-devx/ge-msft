/** Codes for a write that may have landed: someone must check the document. */
export const UNCERTAIN_CODES: ReadonlySet<string> = new Set([
  'outcome_unknown',
  'verification_incomplete',
]);
/** Codes for a sign-in or access refusal from Google. */
export const AUTH_CODES: ReadonlySet<string> = new Set(['auth_exchange', 'http_401', 'http_403']);
const TOO_LARGE_CODES: ReadonlySet<string> = new Set([
  'command_context_budget',
  'evidence_context_budget',
  'http_413',
]);
const NO_RESPONSE_CODES: ReadonlySet<string> = new Set(['timeout', 'network', 'http_429']);

/** The kinds of failure the error card explains. A policy block has its own card text. */
export type FailureKind =
  | 'uncertain'
  | 'auth'
  | 'tooLarge'
  | 'noResponse'
  | 'notAccepted'
  | 'noText'
  | 'shapeNotFound';

/** The kind of failure behind an error code, or undefined when the code says nothing useful. */
export function failureKind(code: string | undefined): FailureKind | undefined {
  if (!code) return undefined;
  if (UNCERTAIN_CODES.has(code)) return 'uncertain';
  if (AUTH_CODES.has(code)) return 'auth';
  if (TOO_LARGE_CODES.has(code)) return 'tooLarge';
  if (NO_RESPONSE_CODES.has(code) || /^http_5\d\d$/.test(code)) return 'noResponse';
  if (code === 'http_400') return 'notAccepted';
  if (code === 'no_text') return 'noText';
  if (code === 'shape_not_found') return 'shapeNotFound';
  return undefined;
}

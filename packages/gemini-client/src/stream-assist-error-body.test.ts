import { describe, it, expect, vi } from 'vitest';
import type { AssistRequest, SseEvent } from '@ge/contracts';
import { StreamAssistClient } from './stream-assist.js';
import type { GeminiClientConfig } from './config.js';

// T1 (CIMB Report Error Logs): every http_400 in Copy diagnostics read only `[{ […]`. streamAssist
// answers an error as a JSON array, so the raw body starts `[{ "error"` and the diagnostics
// redactor (which cuts at the first quote) kept nothing useful. The error event must instead carry
// a content-free summary: HTTP status, the google.rpc status, reasons and field names — never the
// free-text message, which can echo request content.

const cfg: GeminiClientConfig = {
  assistant: { project: 'proj', location: 'global', engine: 'eng1' },
  identity: 'u@acme',
};
const tokens = { getAccessToken: () => Promise.resolve('goog-token'), invalidate: vi.fn() };
const noSleep = { sleep: async () => {}, random: () => 0 };

const SECRET = 'Q3 revenue for Bank Rahasia was 4.2T';

function req(): AssistRequest {
  return {
    intent: 'ask',
    query: SECRET,
    unit: { connectors: [], surfaceContext: { kind: 'word', selection: SECRET } },
  };
}

async function firstError(body: string, status = 400): Promise<SseEvent & { type: 'error' }> {
  const f = vi.fn(async () => new Response(body, { status }));
  const client = new StreamAssistClient(tokens, cfg, f as never, noSleep);
  for await (const ev of client.stream(req())) {
    if (ev.type === 'error') return ev;
  }
  throw new Error('no error event');
}

/** The same cut the pane's diagnostics redactor makes: stop at a quote, `:`, `!` or " — ". */
function keptByRedactor(message: string): string {
  const cut = message.search(/["'“”‘’«»„「:!]| — /);
  return cut >= 0 ? message.slice(0, cut) : message;
}

const GOOGLE_400 = JSON.stringify([
  {
    error: {
      code: 400,
      message: `Invalid value at 'query.text' "${SECRET}"`,
      status: 'INVALID_ARGUMENT',
      details: [
        {
          '@type': 'type.googleapis.com/google.rpc.BadRequest',
          fieldViolations: [{ field: 'query.text', description: `bad: ${SECRET}` }],
        },
        {
          '@type': 'type.googleapis.com/google.rpc.ErrorInfo',
          reason: 'SESSION_TURN_LIMIT_EXCEEDED',
          domain: 'discoveryengine.googleapis.com',
        },
      ],
    },
  },
]);

describe('StreamAssistClient — Google error body in the error event (T1)', () => {
  it('keeps status, reason and field names through the diagnostics redactor', async () => {
    const ev = await firstError(GOOGLE_400);
    expect(ev.code).toBe('http_400');
    const kept = keptByRedactor(ev.message);
    expect(kept).toContain('(400)');
    expect(kept).toContain('INVALID_ARGUMENT');
    expect(kept).toContain('SESSION_TURN_LIMIT_EXCEEDED');
    expect(kept).toContain('query.text');
  });

  it('never carries the free-text message or request content', async () => {
    const ev = await firstError(GOOGLE_400);
    expect(ev.message).not.toContain('Rahasia');
    expect(ev.message).not.toContain('Invalid value');
  });

  it('reads a single error object as well as the array form', async () => {
    const one = JSON.stringify({
      error: { code: 403, status: 'PERMISSION_DENIED', message: SECRET },
    });
    const ev = await firstError(one, 403);
    expect(ev.code).toBe('http_403');
    expect(keptByRedactor(ev.message)).toContain('PERMISSION_DENIED');
    expect(ev.message).not.toContain('Rahasia');
  });

  it('drops reason or field values that are not plain identifiers', async () => {
    const odd = JSON.stringify([
      {
        error: {
          code: 400,
          status: 'INVALID_ARGUMENT',
          details: [
            { reason: `${SECRET} drop me` },
            { fieldViolations: [{ field: `x "${SECRET}"` }, { field: 'context.file_parts[2]' }] },
          ],
        },
      },
    ]);
    const ev = await firstError(odd);
    expect(ev.message).not.toContain('Rahasia');
    expect(keptByRedactor(ev.message)).toContain('context.file_parts[2]');
  });

  it('gives only the status for JSON it cannot read, such as a cut-off body', async () => {
    const cut = GOOGLE_400.slice(0, 60);
    const ev = await firstError(cut);
    expect(ev.message).toBe('streamAssist failed (400)');
  });
});

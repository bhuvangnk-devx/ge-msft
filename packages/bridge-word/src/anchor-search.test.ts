/**
 * T15: Word loses the text it should change. The fake follows the search rules measured in real
 * Word on the web (2026-12-22): quote style, dash style and a non-breaking space are ignored, but a
 * hit never crosses a paragraph, and spacing must be exact. The model quotes text whose spacing was
 * collapsed for the prompt, so its anchor often differs from the document only by spacing.
 */
import { afterEach, describe, expect, it } from 'vitest';
import type { ActuationRequest } from '@ge/contracts';
import { OfficeWordHost } from './host-port.js';
import { WordBridge } from './word-bridge.js';

const fold = (s: string): string =>
  s
    .replace(/[“”]/g, '"')
    .replace(/[‘’]/g, "'")
    .replace(/[–—]/g, '-')
    .replace(/\u00a0/g, ' ');

interface Doc {
  text: string;
  selection: [number, number];
  inTable: boolean;
}

class FakeRange {
  readonly tableNestingLevel: number;
  constructor(
    private readonly doc: Doc,
    readonly start: number,
    readonly end: number,
  ) {
    this.tableNestingLevel = doc.inTable ? 1 : 0;
  }
  get text(): string {
    return this.doc.text.slice(this.start, this.end);
  }
  load(): this {
    return this;
  }
  getRange(): FakeRange {
    return this;
  }
  expandTo(other: FakeRange): FakeRange {
    return new FakeRange(
      this.doc,
      Math.min(this.start, other.start),
      Math.max(this.end, other.end),
    );
  }
  search(query: string, o: { matchCase?: boolean } = {}): { items: FakeRange[]; load(): void } {
    const cased = (s: string): string => (o.matchCase ? fold(s) : fold(s).toLowerCase());
    const hay = cased(this.text);
    const needle = cased(query);
    const items: FakeRange[] = [];
    if (!/[\r\n]/.test(needle))
      for (let at = hay.indexOf(needle); at >= 0; at = hay.indexOf(needle, at + needle.length))
        items.push(new FakeRange(this.doc, this.start + at, this.start + at + needle.length));
    return { items, load: () => undefined };
  }
  get paragraphs(): { items: FakeRange[]; load(): void } {
    const items: FakeRange[] = [];
    let at = 0;
    for (const p of this.doc.text.split('\r')) {
      items.push(new FakeRange(this.doc, at, at + p.length));
      at += p.length + 1;
    }
    return { items, load: () => undefined };
  }
  insertText(text: string, where: string): { font: Record<string, unknown> } {
    const from = where === 'After' ? this.end : this.start;
    this.doc.text = this.doc.text.slice(0, from) + text + this.doc.text.slice(this.end);
    return { font: {} };
  }
}

function setup(
  paragraphs: string[],
  opts: { selection?: [number, number]; inTable?: boolean } = {},
): Doc {
  const doc: Doc = {
    text: paragraphs.join('\r'),
    selection: opts.selection ?? [0, 0],
    inTable: opts.inTable ?? false,
  };
  const context = {
    sync: () => Promise.resolve(),
    document: {
      changeTrackingMode: 'Off',
      load: () => undefined,
      get body() {
        return new FakeRange(doc, 0, doc.text.length);
      },
      getSelection: () => new FakeRange(doc, ...doc.selection),
    },
  };
  Object.assign(globalThis, {
    Word: {
      run: (batch: (ctx: unknown) => Promise<unknown>) => batch(context),
      ChangeTrackingMode: { trackAll: 'TrackAll', off: 'Off' },
      InsertLocation: { replace: 'Replace', after: 'After', before: 'Before' },
    },
    // Only the base API: word-level edits and tracked-deletion reads have their own tests.
    Office: { context: { requirements: { isSetSupported: () => false } } },
  });
  return doc;
}

afterEach(() => {
  Reflect.deleteProperty(globalThis, 'Word');
  Reflect.deleteProperty(globalThis, 'Office');
});

const first = (hits: readonly string[]): number => (hits.length ? 0 : -1);
const insertAfter = (query: string) =>
  new OfficeWordHost().insertText(query, { matchCase: false }, ' [X]', first);

describe('anchored Word writes find text that differs only by spacing (T15)', () => {
  it('finds text the document writes with a double space', async () => {
    const doc = setup(['Judul', 'Dua  spasi disini. Lanjut.']);
    expect((await insertAfter('Dua spasi disini.')).status).toBe('applied');
    expect(doc.text).toBe('Judul\rDua  spasi disini. [X] Lanjut.');
  });

  it('finds text with a manual line break in it', async () => {
    const doc = setup(['Baris satu\u000bbaris dua.']);
    expect((await insertAfter('Baris satu baris dua.')).status).toBe('applied');
    expect(doc.text).toBe('Baris satu\u000bbaris dua. [X]');
  });

  it('finds text that runs across paragraphs, with an empty one between', async () => {
    const doc = setup(['Awal. Kalimat satu.', '', 'Kalimat dua. Akhir.']);
    expect((await insertAfter('Kalimat satu.\nKalimat dua.')).status).toBe('applied');
    expect(doc.text).toBe('Awal. Kalimat satu.\r\rKalimat dua. [X] Akhir.');
  });

  it('finds text with a trailing space and an escaped ampersand', async () => {
    const doc = setup(['Riset & Data']);
    expect((await insertAfter('Riset &amp; Data ')).status).toBe('applied');
    expect(doc.text).toBe('Riset & Data [X]');
  });

  it('replaces the exact occurrence when its first words appear earlier too', async () => {
    const doc = setup(['Total biaya naik. Total  biaya turun.']);
    const outcome = await new OfficeWordHost().applyTrackedChange(
      'Total biaya turun.',
      { matchCase: false },
      'Biaya turun.',
      first,
    );
    expect(outcome.status).toBe('applied');
    expect(doc.text).toBe('Total biaya naik. Biaya turun.');
  });

  it('never guesses between two places that both match', async () => {
    const doc = setup(['Dua  spasi.', 'Dua  spasi.']);
    expect((await insertAfter('Dua spasi.')).status).toBe('drift');
    expect(doc.text).not.toContain('[X]');
  });

  it('does not join separate words, or reach across table cells', async () => {
    setup(['Please re  sign here.']);
    expect((await insertAfter('Please resign here.')).status).toBe('drift');
    setup(['Sel satu', 'Sel dua'], { inTable: true });
    expect((await insertAfter('Sel satu Sel dua')).status).toBe('drift');
  });
});

describe('replace-selection when the selection is lost before the write (T15)', () => {
  const request: ActuationRequest = {
    changeId: 'c1',
    surface: 'word',
    kind: 'replace-selection',
    params: { text: 'Biaya naik.' },
  } as ActuationRequest;

  async function run(paragraphs: string[], selection: [number, number]) {
    const doc = setup(paragraphs, { selection });
    const bridge = new WordBridge(new OfficeWordHost());
    await bridge.captureDocState();
    doc.selection = [0, 0];
    return { doc, bridge, result: await bridge.actuate(request) };
  }

  it('replaces the text that was selected when the request was read', async () => {
    const { doc, result } = await run(['Awal.', 'Total biaya telah naik.'], [6, 29]);
    expect(result.ok).toBe(true);
    expect(doc.text).toBe('Awal.\rBiaya naik.');
  });

  it('stops when the same text is in two places', async () => {
    const { doc, result } = await run(['Biaya', 'Biaya'], [6, 11]);
    expect(result).toMatchObject({ ok: false, error: { code: 'no_selection' } });
    expect(doc.text).toBe('Biaya\rBiaya');
  });

  it('stops when nothing was ever selected', async () => {
    const { result } = await run(['Biaya'], [0, 0]);
    expect(result).toMatchObject({ ok: false, error: { code: 'no_selection' } });
  });
});

describe('find-replace finds text that differs only by spacing (T17)', () => {
  const findReplace = (find: string, replace: string, matchWholeWord = false) =>
    new OfficeWordHost().findReplace(find, replace, { matchCase: false, matchWholeWord });

  it('replaces text the document writes with a double space', async () => {
    const doc = setup(['Judul', 'Dikirim  setiap bulan. Lanjut.']);
    expect(await findReplace('Dikirim setiap bulan.', 'Dikirim bulanan.')).toEqual({
      status: 'applied',
      replacedCount: 1,
    });
    expect(doc.text).toBe('Judul\rDikirim bulanan. Lanjut.');
  });

  it('replaces text with a manual line break in it', async () => {
    const doc = setup(['Baris satu\u000bbaris dua. Akhir.']);
    expect((await findReplace('Baris satu baris dua.', 'Satu baris.')).status).toBe('applied');
    expect(doc.text).toBe('Satu baris. Akhir.');
  });

  it('replaces a whole-word match, but never part of a longer word', async () => {
    const doc = setup(['Biaya  naik.']);
    expect((await findReplace('biaya naik', 'Biaya turun', true)).status).toBe('applied');
    expect(doc.text).toBe('Biaya turun.');
    const longer = setup(['Biaya  naiknya.']);
    expect((await findReplace('biaya naik', 'X', true)).status).toBe('none');
    expect(longer.text).toBe('Biaya  naiknya.');
  });

  it('never guesses between two places that match only by spacing', async () => {
    const doc = setup(['Dua  spasi.', 'Dua  spasi.']);
    expect((await findReplace('Dua spasi.', 'X')).status).toBe('none');
    expect(doc.text).toBe('Dua  spasi.\rDua  spasi.');
  });

  it('still replaces every exact match', async () => {
    const doc = setup(['Bank A dan Bank A.']);
    expect(await findReplace('Bank A', 'Bank B')).toEqual({ status: 'applied', replacedCount: 2 });
    expect(doc.text).toBe('Bank B dan Bank B.');
  });
});

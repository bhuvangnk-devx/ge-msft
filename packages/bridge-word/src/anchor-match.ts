/**
 * Locate quoted text in paragraphs when Word's own search cannot. The model sees document text with
 * its whitespace collapsed to one line, so its anchor can differ from the document by a double
 * space, a manual line break or a paragraph mark. Pure, so it is testable without Office.js.
 */

const WORD_UNIT = /[\p{L}\p{N}_]/u;

/** Where one end of a match sits: the `occurrence`-th (0-based) hit of `token` in a paragraph. */
export interface TokenAt {
  readonly paragraph: number;
  readonly token: string;
  readonly occurrence: number;
}

export interface AnchorSpan {
  readonly start: TokenAt;
  readonly end: TokenAt;
}

const SAME: Readonly<Record<string, string>> = {
  '“': '"',
  '”': '"',
  '‘': "'",
  '’': "'",
  '–': '-',
  '—': '-',
};

/** Fold one UTF-16 unit the way Word's search does; always one unit, so offsets stay valid. */
function foldUnit(unit: string, matchCase: boolean): string {
  const same = SAME[unit] ?? unit;
  if (matchCase) return same;
  const lower = same.toLowerCase();
  return lower.length === 1 ? lower : same;
}

function fold(text: string, matchCase: boolean): string {
  return text
    .split('')
    .map((unit) => foldUnit(unit, matchCase))
    .join('');
}

/** Word-search folding plus collapsed whitespace: equal strings differ only by spacing. */
export function normalizeAnchor(text: string, matchCase: boolean): string {
  return fold(text.replace(/\s+/g, ' ').trim(), matchCase);
}

/** The prompt escapes host text, and a model sometimes quotes the escaped form back. */
export function unescapeAnchor(text: string): string {
  return text
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&amp;/g, '&');
}

/** The one place `query` matches, ignoring spacing. None or several → undefined, never a guess. */
export function locateAnchor(
  paragraphs: readonly string[],
  query: string,
  matchCase: boolean,
  matchWholeWord = false,
): AnchorSpan | undefined {
  const needle = normalizeAnchor(query, matchCase);
  if (!needle) return undefined;
  let hay = '';
  const origin: { paragraph: number; offset: number }[] = [];
  let gap = false;
  paragraphs.forEach((text, paragraph) => {
    for (let offset = 0; offset < text.length; offset++) {
      const unit = text[offset]!;
      if (/\s/.test(unit)) {
        gap = true;
        continue;
      }
      if (gap && hay) {
        hay += ' ';
        origin.push({ paragraph, offset });
      }
      gap = false;
      hay += foldUnit(unit, matchCase);
      origin.push({ paragraph, offset });
    }
    gap = true;
  });
  const at = hay.indexOf(needle);
  if (at < 0 || hay.indexOf(needle, at + 1) >= 0) return undefined;
  const splitsWord = (i: number): boolean =>
    WORD_UNIT.test(hay[i - 1] ?? '') && WORD_UNIT.test(hay[i] ?? '');
  if (matchWholeWord && (splitsWord(at) || splitsWord(at + needle.length))) return undefined;
  const from = origin[at]!;
  const to = origin[at + needle.length - 1]!;

  const first = paragraphs[from.paragraph]!;
  const startLimit = to.paragraph === from.paragraph ? to.offset + 1 : first.length;
  const startToken = /^\S+/.exec(first.slice(from.offset, startLimit))![0];
  const last = paragraphs[to.paragraph]!;
  const endFloor = to.paragraph === from.paragraph ? from.offset : 0;
  const endToken = /\S+$/.exec(last.slice(endFloor, to.offset + 1))![0];

  const start = tokenAt(paragraphs, from.paragraph, startToken, from.offset);
  const end = tokenAt(paragraphs, to.paragraph, endToken, to.offset + 1 - endToken.length);
  return start && end ? { start, end } : undefined;
}

/** Number the token's occurrence as Word's case-insensitive, non-overlapping search counts it. */
function tokenAt(
  paragraphs: readonly string[],
  paragraph: number,
  token: string,
  offset: number,
): TokenAt | undefined {
  const hay = fold(paragraphs[paragraph]!, false);
  const needle = fold(token, false);
  let occurrence = 0;
  for (let i = hay.indexOf(needle); i >= 0; i = hay.indexOf(needle, i + needle.length)) {
    if (i === offset) return { paragraph, token, occurrence };
    occurrence += 1;
  }
  return undefined;
}

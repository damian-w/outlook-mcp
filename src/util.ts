/** Small, dependency-free helpers: dates, HTML to text, file names, text matching. */

const APPLE_BASE_UTC = Date.UTC(2001, 0, 1);

/**
 * Converts AppleScript "seconds since 1 Jan 2001 00:00 local time" (a wall-clock value, because
 * AppleScript dates carry no time zone) into a real instant, interpreting it in this Mac's zone.
 */
export function fromAppleSeconds(secs: unknown): Date | null {
  if (typeof secs !== 'number' || !Number.isFinite(secs)) return null;
  const wall = new Date(APPLE_BASE_UTC + Math.round(secs) * 1000);
  return new Date(
    wall.getUTCFullYear(),
    wall.getUTCMonth(),
    wall.getUTCDate(),
    wall.getUTCHours(),
    wall.getUTCMinutes(),
    wall.getUTCSeconds()
  );
}

/** ISO 8601 in this Mac's local time with its UTC offset, e.g. 2026-12-04T09:30:00+08:00. */
export function toLocalIso(d: Date | null): string | null {
  if (!d || Number.isNaN(d.getTime())) return null;
  const pad = (n: number) => String(Math.abs(n)).padStart(2, '0');
  const off = -d.getTimezoneOffset();
  const sign = off >= 0 ? '+' : '-';
  return (
    `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}` +
    `T${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}` +
    `${sign}${pad(Math.trunc(off / 60))}:${pad(off % 60)}`
  );
}

export function appleSecondsToIso(secs: unknown): string | null {
  return toLocalIso(fromAppleSeconds(secs));
}

/**
 * Parses a date filter from a tool call ("2026-11-01" or full ISO). A date alone means the start of
 * that local day, or with `edge: 'end'` its last millisecond, so `until: 2026-11-30` includes the 30th.
 */
export function parseDateInput(s: string, edge: 'start' | 'end' = 'start'): Date {
  const dateOnly = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  const d = dateOnly
    ? new Date(
        Number(dateOnly[1]),
        Number(dateOnly[2]) - 1,
        Number(dateOnly[3]) + (edge === 'end' ? 1 : 0),
        0,
        0,
        0,
        edge === 'end' ? -1 : 0
      )
    : new Date(s);
  if (Number.isNaN(d.getTime())) throw new Error(`Invalid date: ${s}`);
  return d;
}

const ENTITIES: Record<string, string> = {
  nbsp: ' ',
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  ndash: '–',
  mdash: '—',
  hellip: '…',
  lsquo: '‘',
  rsquo: '’',
  ldquo: '“',
  rdquo: '”',
  bull: '•',
  middot: '·',
  copy: '©',
  reg: '®',
  trade: '™',
  euro: '€',
  pound: '£',
};

/** Good-enough HTML → plain text for email bodies that have no plain-text part. */
export function htmlToText(html: string): string {
  let s = html
    .replace(/<(head|style|script|title)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, ' ')
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<li\b[^>]*>/gi, '\n• ')
    .replace(/<\/(p|div|li|tr|h[1-6]|blockquote|table|ul|ol)\s*>/gi, '\n')
    .replace(/<(p|div|tr|h[1-6]|blockquote|table)\b[^>]*>/gi, '\n')
    .replace(/<\/t[dh]\s*>/gi, '\t')
    .replace(/<[^>]+>/g, '');
  s = s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e: string) => {
    if (e[0] === '#') {
      const code =
        e[1]?.toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return Number.isFinite(code) && code > 0 && code < 0x110000 ? String.fromCodePoint(code) : m;
    }
    return ENTITIES[e.toLowerCase()] ?? m;
  });
  return s
    .replace(/\r\n?/g, '\n')
    .replace(/[ \t ]+\n/g, '\n')
    .replace(/\n[ \t ]+/g, '\n')
    .replace(/[  ]{2,}/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** Longest prefix of `s` that fits in `maxBytes` of UTF-8, never splitting a character. */
export function clipUtf8(s: string, maxBytes: number): string {
  if (Buffer.byteLength(s, 'utf8') <= maxBytes) return s;
  let out = '';
  let used = 0;
  for (const ch of s) {
    const n = Buffer.byteLength(ch, 'utf8');
    if (used + n > maxBytes) break;
    out += ch;
    used += n;
  }
  return out;
}

/**
 * A safe single path component from an untrusted name (attachment or folder name): no separators,
 * control characters, leading dots or reserved names, and at most `maxBytes` of UTF-8 (macOS allows
 * 255 per component; the default leaves room for prefixes). Keeps a short extension when clipping.
 */
export function safeFileName(
  name: string | null | undefined,
  fallback = 'file',
  maxBytes = 180
): string {
  let s = (name ?? '')
    .normalize('NFC')
    .replace(/[\u0000-\u001f\u007f]/g, '')
    // bidi overrides and zero-width characters can disguise an extension ("invoice\u202Etxt.exe")
    .replace(/[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]/g, '')
    .replace(/[/\\:*?"<>|]/g, '_')
    .replace(/^[.\s]+/, '')
    .replace(/[.\s]+$/, '')
    .trim();
  if (!s || s === '.' || s === '..') s = fallback;
  if (Buffer.byteLength(s, 'utf8') > maxBytes) {
    const dot = s.lastIndexOf('.');
    const ext = dot > 0 && s.length - dot <= 10 ? s.slice(dot) : '';
    s =
      clipUtf8(s.slice(0, s.length - ext.length), maxBytes - Buffer.byteLength(ext, 'utf8')) + ext;
  }
  return s;
}

/** Lower-case, accent-free text for case- and accent-insensitive matching. */
export function foldText(s: string | null | undefined): string {
  return (s ?? '')
    .normalize('NFKD')
    .replace(/\p{M}+/gu, '')
    .toLowerCase();
}

/** Splits a query into terms; "quoted phrases" stay together. */
export function queryTerms(q: string): string[] {
  const terms: string[] = [];
  for (const m of q.matchAll(/"([^"]+)"|(\S+)/g)) {
    const t = foldText(m[1] ?? m[2] ?? '').trim();
    if (t) terms.push(t);
  }
  return terms;
}

/** Cuts to at most `max` UTF-16 units without leaving half a surrogate pair. */
export function truncate(s: string, max: number): { text: string; truncated: boolean } {
  if (s.length <= max) return { text: s, truncated: false };
  const code = s.charCodeAt(max - 1);
  const end = code >= 0xd800 && code <= 0xdbff ? max - 1 : max;
  return { text: s.slice(0, end), truncated: true };
}

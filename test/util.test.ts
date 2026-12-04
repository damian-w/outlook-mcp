import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  appleSecondsToIso,
  clipUtf8,
  foldText,
  fromAppleSeconds,
  htmlToText,
  parseDateInput,
  queryTerms,
  safeFileName,
  toLocalIso,
  truncate,
} from '../src/util.ts';

// Node applies a changed TZ immediately; this file runs in its own process.
process.env.TZ = 'America/New_York';

test('AppleScript seconds are local wall-clock time', () => {
  assert.equal(appleSecondsToIso(0), '2001-01-01T00:00:00-05:00');
  assert.equal(appleSecondsToIso(181 * 86400), '2001-07-01T00:00:00-04:00');
  assert.equal(fromAppleSeconds(0)?.toISOString(), '2001-01-01T05:00:00.000Z');
  assert.equal(fromAppleSeconds('x'), null);
  assert.equal(fromAppleSeconds(null), null);
  assert.equal(toLocalIso(null), null);
});

test('toLocalIso handles half-hour offsets', () => {
  process.env.TZ = 'America/St_Johns';
  try {
    assert.equal(
      toLocalIso(new Date(Date.UTC(2026, 0, 15, 12, 0, 0))),
      '2026-01-15T08:30:00-03:30'
    );
  } finally {
    process.env.TZ = 'America/New_York';
  }
});

test('parseDateInput: date-only is local midnight; ISO is exact; junk throws', () => {
  assert.equal(toLocalIso(parseDateInput('2026-11-01')), '2026-11-01T00:00:00-04:00');
  assert.equal(parseDateInput('2026-11-01T09:00:00Z').toISOString(), '2026-11-01T09:00:00.000Z');
  assert.throws(() => parseDateInput('last tuesday'));
});

test('htmlToText keeps text and structure, drops code and styling', () => {
  const html =
    '<html><head><title>T</title><style>p{color:red}</style></head><body>' +
    '<p>Hello&nbsp;<b>world</b> &amp; friends</p><div>Line&#160;2<br>Line 3</div>' +
    '<ul><li>one</li><li>two</li></ul><table><tr><td>a</td><td>b</td></tr></table>' +
    '<script>alert(1)</script><!-- hidden -->&#x2014;&ndash;&unknown;</body></html>';
  const text = htmlToText(html);
  assert.match(text, /Hello\s+world & friends/);
  assert.match(text, /Line\s2\nLine 3/);
  assert.match(text, /• one\n+• two/);
  assert.match(text, /a\tb/);
  assert.match(text, /—–&unknown;/);
  for (const gone of ['alert', 'color:red', 'hidden', '<', 'T\n'])
    assert.ok(!text.includes(gone), gone);
});

test('safeFileName produces one harmless path component', () => {
  assert.equal(safeFileName('report.pdf'), 'report.pdf');
  assert.equal(safeFileName('../../etc/passwd'), '_.._etc_passwd');
  assert.equal(safeFileName('a/b\\c:d*e?f"g<h>i|j'), 'a_b_c_d_e_f_g_h_i_j');
  assert.equal(safeFileName('..'), 'file');
  assert.equal(safeFileName('   '), 'file');
  assert.equal(safeFileName(null, 'attachment'), 'attachment');
  assert.equal(safeFileName('.hidden'), 'hidden');
  assert.equal(safeFileName('bad\u0000\u0007name'), 'badname');
  assert.equal(safeFileName('invoice‮txt.exe'), 'invoicetxt.exe');
  for (const bad of ['', '.', '..']) assert.notEqual(safeFileName(bad), bad);
});

test('safeFileName clips by UTF-8 bytes and keeps the extension', () => {
  const long = '日本語'.repeat(100) + '.pdf'; // 900+ bytes
  const out = safeFileName(long);
  assert.ok(Buffer.byteLength(out, 'utf8') <= 180);
  assert.ok(out.endsWith('.pdf'));
  assert.ok(!out.includes('�'));
  const ascii = safeFileName('x'.repeat(300) + '.docx', 'file', 50);
  assert.equal(ascii.length, 50);
  assert.ok(ascii.endsWith('.docx'));
});

test('clipUtf8 never splits a character', () => {
  assert.equal(clipUtf8('a😀b', 4), 'a');
  assert.equal(clipUtf8('a😀b', 5), 'a😀');
  assert.equal(clipUtf8('abc', 10), 'abc');
});

test('truncate keeps surrogate pairs whole', () => {
  assert.deepEqual(truncate('abc', 5), { text: 'abc', truncated: false });
  assert.deepEqual(truncate('ab😀', 3), { text: 'ab', truncated: true });
  assert.deepEqual(truncate('abcdef', 3), { text: 'abc', truncated: true });
});

test('query terms fold case and accents and keep quoted phrases', () => {
  assert.equal(foldText('Café RÉSUMÉ'), 'cafe resume');
  assert.deepEqual(queryTerms('Quarterly "Board Pack" Réunion'), [
    'quarterly',
    'board pack',
    'reunion',
  ]);
  assert.deepEqual(queryTerms('   '), []);
});

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { ASParseError, parseASValue } from '../src/applescript/value-parser.ts';
import { classifyError } from '../src/applescript/runner.ts';

test('parses scalars', () => {
  assert.equal(parseASValue('"hello"'), 'hello');
  assert.equal(parseASValue('"say \\"hi\\" \\\\ ok"'), 'say "hi" \\ ok');
  assert.equal(parseASValue('"line1\nline2\tTab"'), 'line1\nline2\tTab');
  assert.equal(parseASValue('42'), 42);
  assert.equal(parseASValue('-7'), -7);
  assert.equal(parseASValue('1.5'), 1.5);
  assert.equal(parseASValue('1.234567891E+9'), 1234567891);
  assert.equal(parseASValue('true'), true);
  assert.equal(parseASValue('false'), false);
  assert.equal(parseASValue('missing value'), null);
});

test('parses lists and records, nested', () => {
  assert.deepEqual(parseASValue('{}'), []);
  assert.deepEqual(parseASValue('{1, "a", {true, missing value}}'), [1, 'a', [true, null]]);
  const rec = parseASValue('{vIds:{1, 2}, vName:"x", vSub:{vOk:true}}');
  assert.deepEqual(JSON.parse(JSON.stringify(rec)), {
    vIds: [1, 2],
    vName: 'x',
    vSub: { vOk: true },
  });
  // records have no prototype, so keys can never reach Object.prototype
  assert.equal(Object.getPrototypeOf(rec), null);
  assert.deepEqual(
    { ...(parseASValue('  {vA:"{not:a record}"}\n') as object) },
    { vA: '{not:a record}' }
  );
});

test('rejects anything else', () => {
  for (const bad of ['date "Monday"', '«class abcd»', '"unterminated', '{1, 2', 'foo', '1 2']) {
    assert.throws(() => parseASValue(bad), ASParseError, bad);
  }
});

test('classifies osascript errors without leaking script positions', () => {
  assert.equal(
    classifyError('123:456: execution error: OUTLOOK_MCP:FOLDER_NOT_FOUND (1002)').code,
    'FOLDER_NOT_FOUND'
  );
  assert.equal(
    classifyError(
      'execution error: Not authorized to send Apple events to Microsoft Outlook. (-1743)'
    ).code,
    'PERMISSION_DENIED'
  );
  assert.equal(classifyError('execution error: AppleEvent timed out. (-1712)').code, 'TIMEOUT');
  assert.equal(
    classifyError('execution error: Application isn’t running. (-600)').code,
    'NOT_RUNNING'
  );
  const other = classifyError('10:20: execution error: something odd (-2700)');
  assert.equal(other.code, 'SCRIPT_ERROR');
  assert.doesNotMatch(other.message, /^10:20/);
});

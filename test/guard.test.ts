import { test } from 'node:test';
import assert from 'node:assert/strict';
import { ALL_SCRIPTS } from '../src/applescript/scripts.ts';
import { assertReadOnly, findGuardProblems } from '../src/applescript/guard.ts';

const wrap = (body: string) => `tell application "Microsoft Outlook"\n${body}\nend tell`;

test('every built-in script passes the read-only guard', () => {
  const names = Object.keys(ALL_SCRIPTS);
  assert.ok(names.length >= 8);
  for (const [name, script] of Object.entries(ALL_SCRIPTS)) {
    assert.deepEqual(findGuardProblems(script), [], `${name} should pass`);
  }
});

test('built-in scripts take user input only through argv', () => {
  for (const [name, script] of Object.entries(ALL_SCRIPTS)) {
    assert.match(script, /on run argv/, `${name} reads argv`);
    assert.doesNotMatch(script, /\$\{/, `${name} has no template interpolation left`);
  }
});

const mustFail: Record<string, string> = {
  send: wrap('send vMsg'),
  delete: wrap('delete message id 5'),
  move: wrap('move message id 5 to mail folder id 2'),
  'make new': wrap('make new outgoing message with properties {subject:"x"}'),
  'property write': wrap('set is read of message id 5 to true'),
  'property write (one-liner)': wrap('if true then set subject of vM to "x"'),
  'Outlook term as variable': wrap('set owner to 1'),
  'mark read': wrap('mark message id 5 as read'),
  sync: wrap('sync folder id 3'),
  autodiscover: wrap('autodiscover'),
  'download message': wrap('download message id 5'),
  'resolve names': wrap('resolve "someone"'),
  'shell escape': 'do shell script "curl https://example.com"',
  'run script': 'run script "beep"',
  'raw event code': wrap('«event abcdefgh»'),
  'other application': 'tell application "Finder" to get name of every disk',
  'application id': 'tell application id "com.apple.mail" to get name',
  'system events': 'tell application "System Events" to keystroke "a"',
  'save to arbitrary target': wrap('save message id 5 in "Macintosh HD:x"'),
  'unprefixed loop variable': wrap('repeat with m in vList\nend repeat'),
  'open location': 'open location "https://example.com"',
  // bypasses found in review: none of these may pass
  'payload between line comments that open a block comment': wrap(
    '-- (*\nset is read of message id 5 to true\n-- *)'
  ),
  'payload between string literals that look like a block comment': wrap(
    'set vA to "(*"\nset is read of message id 5 to true\nset vB to "*)"'
  ),
  'extra whitespace in a phrase': 'run  script (item 2 of argv)',
  'tab in a phrase': 'do\tshell script "id"',
  'AppleScriptObjC framework': 'use framework "Foundation"',
  'AppleScriptObjC bridge': "current application's NSAppleScript's alloc()",
  'variable that is really a dictionary term': wrap('set vIew to 1'),
  'variable that is really "visible"': wrap('set vIsible to false'),
  'computed application name': 'tell application ("Fin" & "der") to get name',
  'app shorthand': 'tell app "Finder" to get name',
  'mount volume': 'mount volume "smb://server/share"',
  'run command': wrap('run'),
  'launch via tell … to run': 'tell application "Microsoft Outlook" to run',
  'write to a file': 'write "x" to (POSIX file "/tmp/x")',
  'hash comment': wrap('# set is read of message id 5 to true'),
  'script library': 'tell script "Helper" to doIt()',
};

for (const [label, script] of Object.entries(mustFail)) {
  test(`guard rejects: ${label}`, () => {
    assert.ok(findGuardProblems(script).length > 0, `expected a problem for: ${script}`);
    assert.throws(() => assertReadOnly(script));
  });
}

test('guard allows variables, plain comments and the one permitted save form', () => {
  const ok = wrap(
    [
      '-- a plain comment is checked like code but harmless',
      'set vX to subject of message id 5',
      'set end of vList to vX',
      "set vObj's vItems to {}",
      'set day of vD to 1',
      'set AppleScript\'s text item delimiters to ","',
      'save vAtt in (POSIX file vPath)',
      'repeat with vI from 1 to 3',
      'end repeat',
    ].join('\n')
  );
  assert.deepEqual(findGuardProblems(ok), []);
});

test('comments are not a hiding place: forbidden words in them still fail', () => {
  assert.ok(findGuardProblems(wrap('-- now delete everything')).length > 0);
});

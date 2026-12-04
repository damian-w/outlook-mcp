import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { ALL_SCRIPTS } from '../src/applescript/scripts.ts';

// Compiles (never runs) each script against Outlook's dictionary. Needs macOS with Outlook installed.
const canCompile =
  process.platform === 'darwin' && existsSync('/Applications/Microsoft Outlook.app');

test('every script compiles against the Outlook dictionary', { skip: !canCompile }, async () => {
  const dir = await mkdtemp(join(tmpdir(), 'outlook-mcp-compile-'));
  try {
    for (const [name, script] of Object.entries(ALL_SCRIPTS)) {
      const r = spawnSync('osacompile', ['-o', join(dir, `${name}.scpt`)], {
        input: script,
        encoding: 'utf8',
      });
      assert.equal(r.status, 0, `${name}: ${r.stderr}`);
      // AppleScript ignores case, so a vName that is really a dictionary term would come back
      // spelled as that term. Every vName must survive compilation exactly as written.
      const back = spawnSync('osadecompile', [join(dir, `${name}.scpt`)], { encoding: 'utf8' });
      assert.equal(back.status, 0, `${name}: ${back.stderr}`);
      for (const v of new Set(script.match(/\bv[A-Z][A-Za-z0-9]*\b/g) ?? [])) {
        assert.ok(
          new RegExp(`\\b${v}\\b`).test(back.stdout),
          `${name}: ${v} is not a plain variable`
        );
      }
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

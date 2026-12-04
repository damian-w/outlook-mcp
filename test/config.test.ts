import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdir, mkdtemp, rm, stat } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  checkExportPath,
  ensureExportRoot,
  ExportLocationError,
  findGitRoot,
  loadConfig,
} from '../src/config.ts';

const HOME = '/Users/tester';

test('loadConfig accepts only a plain email address', () => {
  assert.equal(
    loadConfig({ OUTLOOK_MCP_ACCOUNT: ' someone@example.com ' }).account,
    'someone@example.com'
  );
  for (const bad of ['', 'not-an-email', 'a@b', 'x"y@example.com', 'a b@example.com']) {
    assert.equal(loadConfig({ OUTLOOK_MCP_ACCOUNT: bad }).account, null, bad);
  }
  assert.equal(loadConfig({}).account, null);
  assert.match(loadConfig({}).exportRoot, /outlook-mcp-exports$/);
  assert.doesNotMatch(loadConfig({}).exportRoot, /^~/);
});

test('export path rules', () => {
  checkExportPath(`${HOME}/outlook-mcp-exports`, HOME);
  const refused = [
    'relative/path',
    '/etc/outlook',
    `${HOME}/Documents/mail`,
    `${HOME}/desktop/mail`,
    `${HOME}/Library/Mobile Documents/mail`,
    `${HOME}/Library/CloudStorage/OneDrive-Example/mail`,
    `${HOME}/OneDrive - Example/mail`,
    `${HOME}/Dropbox/mail`,
    `${HOME}/Developer/mail`,
    `${HOME}/Developing/some-repo/exports`,
    `${HOME}/Projects/mail`,
    '/Volumes/GoogleDrive/mail',
    '/Volumes/NetworkShare/mail',
    `${HOME}/Sync/mail`,
    `${HOME}/Library/CloudStorage/Nextcloud/mail`,
    `${HOME}/workspace/mail`,
  ];
  for (const p of refused) assert.throws(() => checkExportPath(p, HOME), ExportLocationError, p);
});

test('exports are refused inside any git working tree, and the root is owner-only', async () => {
  const base = await mkdtemp(join(tmpdir(), 'outlook-mcp-test-'));
  try {
    const repo = join(base, 'repo');
    await mkdir(join(repo, '.git'), { recursive: true });
    assert.equal(await findGitRoot(join(repo, 'a', 'b')), repo);
    assert.equal(await findGitRoot(join(base, 'elsewhere')), null);
    await assert.rejects(ensureExportRoot(join(repo, 'exports')), ExportLocationError);

    const root = await ensureExportRoot(join(base, 'exports'));
    assert.equal((await stat(root)).mode & 0o777, 0o700);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('this repository itself is never a valid export location', async () => {
  await assert.rejects(
    ensureExportRoot(join(import.meta.dirname, '..', 'exports')),
    ExportLocationError
  );
});

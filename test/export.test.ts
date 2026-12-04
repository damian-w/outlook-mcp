import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, relative } from 'node:path';
import { downloadStatus, exportFolder } from '../src/export.ts';
import { FakeOutlook, makeMessages } from './fake-outlook.ts';

const NEWEST = new Date('2026-12-01T12:00:00Z');

async function withTemp(fn: (base: string) => Promise<void>) {
  const base = await mkdtemp(join(tmpdir(), 'outlook-mcp-test-'));
  try {
    await fn(base);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
}

async function walk(dir: string): Promise<string[]> {
  const out: string[] = [];
  for (const e of await readdir(dir, { withFileTypes: true })) {
    const p = join(dir, e.name);
    out.push(p);
    if (e.isDirectory()) out.push(...(await walk(p)));
  }
  return out;
}

test('download status counts what is still headers-only', async () => {
  const fake = new FakeOutlook();
  fake.messages = [
    ...makeMessages(2, 10, 1, NEWEST),
    ...makeMessages(3, 5, 100, NEWEST, { downloaded: false }),
  ];
  const tree = fake.tree();
  const s = await downloadStatus(fake.asOutlook(), tree.folders);
  assert.equal(s.messages, 15);
  assert.equal(s.notDownloaded, 5);
  assert.equal(s.folders[0]!.path, 'Inbox/Projects');
  assert.ok(
    !fake.calls.some((c) => c.method === 'downloadCount' && c.args[0] === 1),
    'empty root skipped'
  );
});

test('export writes nothing until every selected message is downloaded', async () => {
  await withTemp(async (base) => {
    const fake = new FakeOutlook();
    fake.messages = makeMessages(2, 5, 1, NEWEST);
    fake.messages[3]!.downloaded = false;
    const tree = fake.tree();
    const root = join(base, 'exports');
    const r = await exportFolder(fake.asOutlook(), {
      tree,
      folder: tree.byId.get(2)!,
      includeSubfolders: false,
      includeEml: true,
      includeAttachments: true,
      maxMessages: 100,
      exportRootSetting: root,
    });
    assert.equal(r.status, 'waiting_for_download');
    assert.equal(r.written, false);
    assert.equal(r.notDownloaded, 1);
    assert.equal(existsSync(root), false, 'export root not even created');
    assert.ok(!fake.calls.some((c) => c.method === 'exportBatch'));
  });
});

test('export is owner-only, contained, resumable, and sanitises attachment names', async () => {
  await withTemp(async (base) => {
    const fake = new FakeOutlook();
    fake.messages = [
      ...makeMessages(2, 3, 1, NEWEST, {
        attachments: [
          { name: '../../escape.txt', data: 'x' },
          { name: 'report‮fdp.exe', data: 'y' },
        ],
      }),
      ...makeMessages(3, 2, 50, NEWEST),
    ];
    const tree = fake.tree();
    const opts = {
      tree,
      folder: tree.byId.get(2)!,
      includeSubfolders: true,
      includeEml: true,
      includeAttachments: true,
      maxMessages: 4,
      exportRootSetting: join(base, 'exports'),
    };

    const r1 = await exportFolder(fake.asOutlook(), opts);
    assert.equal(r1.status, 'partial');
    assert.ok(r1.written);
    assert.equal(r1.exportedThisRun, 4);
    assert.equal(r1.remaining, 1);

    const r2 = await exportFolder(fake.asOutlook(), opts);
    assert.equal(r2.status, 'complete');
    assert.ok(r2.written);
    assert.equal(r2.exportedThisRun, 1);
    assert.equal(r2.alreadyExported, 4);

    const dir = r2.directory;
    const lines = (await readFile(join(dir, 'messages.jsonl'), 'utf8')).trim().split('\n');
    assert.equal(lines.length, 5);
    const ids = lines.map((l) => (JSON.parse(l) as { id: number }).id).sort((a, b) => a - b);
    assert.deepEqual(ids, [1, 2, 3, 50, 51]);

    const first = JSON.parse(lines.find((l) => l.includes('"id":1,'))!) as {
      eml: string;
      body: string;
      attachments: { file: string | null; name: string }[];
    };
    assert.equal(first.eml, 'eml/1.eml');
    assert.equal(first.body, 'Body of 1');
    assert.deepEqual(
      first.attachments.map((a) => a.file),
      ['attachments/1/1-_.._escape.txt', 'attachments/1/2-reportfdp.exe']
    );

    // Everything stays inside the export directory and is private to the owner.
    for (const p of await walk(join(base, 'exports'))) {
      assert.ok(!relative(join(base, 'exports'), p).startsWith('..'), p);
      const mode = (await stat(p)).mode & 0o777;
      const isDir = (await stat(p)).isDirectory();
      assert.equal(mode, isDir ? 0o700 : 0o600, `${p} mode ${mode.toString(8)}`);
    }
    const info = await readFile(join(dir, 'export-info.json'), 'utf8');
    assert.doesNotMatch(info, /@/, 'no addresses in export-info.json');
  });
});

function inboxExport(fake: FakeOutlook, base: string, maxMessages = 100) {
  const tree = fake.tree();
  return {
    tree,
    folder: tree.byId.get(2)!,
    includeSubfolders: false,
    includeEml: true,
    includeAttachments: true,
    maxMessages,
    exportRootSetting: join(base, 'exports'),
  };
}

async function jsonlIds(dir: string): Promise<number[]> {
  const text = await readFile(join(dir, 'messages.jsonl'), 'utf8');
  return text
    .split('\n')
    .filter(Boolean)
    .map((l) => (JSON.parse(l) as { id: number }).id)
    .sort((a, b) => a - b);
}

test('protected messages are recorded with headers only and nothing saved', async () => {
  await withTemp(async (base) => {
    const fake = new FakeOutlook();
    fake.messages = makeMessages(2, 3, 1, NEWEST, { attachments: [{ name: 'a.pdf', data: 'x' }] });
    fake.messages[1]!.protected = true;
    const r = await exportFolder(fake.asOutlook(), inboxExport(fake, base));
    assert.ok(r.written);
    assert.equal(r.status, 'complete');
    assert.equal(r.protectedHeadersOnly, 1);
    const line = (await readFile(join(r.directory, 'messages.jsonl'), 'utf8'))
      .split('\n')
      .find((l) => l.startsWith('{"id":2,'))!;
    const rec = JSON.parse(line) as {
      bodySource: string;
      body: unknown;
      eml: unknown;
      attachments: unknown[];
    };
    assert.equal(rec.bodySource, 'protected');
    assert.equal(rec.body, null);
    assert.equal(rec.eml, null);
    assert.deepEqual(rec.attachments, []);
    assert.equal(existsSync(join(r.directory, 'eml', '2.eml')), false);
    assert.equal(existsSync(join(r.directory, 'attachments', '2')), false);
  });
});

test('a message whose files did not all save is not recorded, and is retried next run', async () => {
  await withTemp(async (base) => {
    const fake = new FakeOutlook();
    fake.messages = makeMessages(2, 3, 1, NEWEST, { attachments: [{ name: 'a.pdf', data: 'x' }] });
    fake.failEml.add(2);
    const r1 = await exportFolder(fake.asOutlook(), inboxExport(fake, base));
    assert.ok(r1.written);
    assert.equal(r1.status, 'partial');
    assert.equal(r1.remaining, 1);
    assert.deepEqual(
      r1.problems.map((p) => p.id),
      [2]
    );
    assert.deepEqual(await jsonlIds(r1.directory), [1, 3]);
    assert.equal(existsSync(join(r1.directory, 'attachments', '2')), false, 'leftovers cleared');

    fake.failEml.clear();
    const r2 = await exportFolder(fake.asOutlook(), inboxExport(fake, base));
    assert.ok(r2.written);
    assert.equal(r2.status, 'complete');
    assert.deepEqual(await jsonlIds(r2.directory), [1, 2, 3]);
  });
});

test('a failing batch is retried one message at a time', async () => {
  await withTemp(async (base) => {
    const fake = new FakeOutlook();
    fake.messages = makeMessages(2, 5, 1, NEWEST);
    fake.poisonId = 3;
    const r = await exportFolder(fake.asOutlook(), inboxExport(fake, base));
    assert.ok(r.written);
    assert.equal(r.status, 'partial');
    assert.deepEqual(await jsonlIds(r.directory), [1, 2, 4, 5]);
    assert.deepEqual(
      r.problems.map((p) => p.id),
      [3]
    );
  });
});

test('a torn last line from an interrupted run is repaired, not duplicated', async () => {
  await withTemp(async (base) => {
    const fake = new FakeOutlook();
    fake.messages = makeMessages(2, 3, 1, NEWEST);
    const first = await exportFolder(fake.asOutlook(), inboxExport(fake, base, 1));
    assert.ok(first.written);
    // simulate a crash halfway through appending message 2
    await writeFile(join(first.directory, 'messages.jsonl'), '{"id":2,"subj', { flag: 'a' });
    const r = await exportFolder(fake.asOutlook(), inboxExport(fake, base));
    assert.ok(r.written);
    assert.equal(r.status, 'complete');
    assert.deepEqual(await jsonlIds(r.directory), [1, 2, 3]); // every line parses; no duplicates
  });
});

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { subtree } from '../src/folders.ts';
import { listMessages } from '../src/messages.ts';
import { SearchIndex } from '../src/search.ts';
import { FakeOutlook, makeMessages } from './fake-outlook.ts';

const NEWEST = new Date('2026-12-01T12:00:00Z');

test('buildTree hides the mailbox root name and builds paths', () => {
  const fake = new FakeOutlook();
  const tree = fake.tree();
  const root = tree.byId.get(1)!;
  assert.equal(root.role, 'root');
  assert.equal(root.name, '(mailbox root)');
  assert.ok(!tree.folders.some((f) => f.path.includes('example.com')), 'address never in paths');
  assert.equal(tree.byId.get(2)!.path, 'Inbox');
  assert.equal(tree.byId.get(3)!.path, 'Inbox/Projects');
  assert.equal(tree.byId.get(3)!.depth, 2);
  assert.equal(tree.byId.get(2)!.role, 'inbox');
  assert.equal(tree.byId.get(4)!.role, 'sent');
  assert.deepEqual(
    subtree(tree, 2, true).map((f) => f.id),
    [2, 3]
  );
  assert.deepEqual(
    subtree(tree, 2, false).map((f) => f.id),
    [2]
  );
  assert.deepEqual(subtree(tree, 99, true), []);
});

test('listMessages: one range read when unfiltered, extras only for downloaded mail', async () => {
  const fake = new FakeOutlook();
  fake.messages = makeMessages(2, 60, 1000, NEWEST);
  fake.messages[1]!.downloaded = false;
  const folder = fake.tree().byId.get(2)!;
  const r = await listMessages(fake.asOutlook(), {
    folder,
    offset: 0,
    limit: 25,
    unreadOnly: false,
    preview: true,
  });
  assert.equal(r.totalInFolder, 60);
  assert.equal(r.returned, 25);
  assert.equal(r.hasMore, true);
  assert.equal(r.messages[0]!.id, 1000);
  assert.equal(r.messages[0]!.preview, 'Body of 1000');
  assert.equal(r.messages[1]!.downloaded, false);
  assert.equal(r.messages[1]!.preview, undefined);
  assert.equal(fake.calls.filter((c) => c.method === 'listRange').length, 1);
  const extras = fake.calls.find((c) => c.method === 'pageExtras')!;
  assert.ok(!(extras.args[0] as number[]).includes(1001));
});

test('listMessages: since filter stops scanning once past the date', async () => {
  const fake = new FakeOutlook();
  fake.messages = makeMessages(2, 3000, 1, NEWEST); // one per hour, newest first
  const folder = fake.tree().byId.get(2)!;
  const since = new Date(NEWEST.getTime() - 48 * 3_600_000);
  const r = await listMessages(fake.asOutlook(), {
    folder,
    offset: 0,
    limit: 100,
    unreadOnly: false,
    since,
    preview: false,
  });
  assert.equal(r.returned, 49);
  assert.equal(r.hasMore, false);
  assert.ok(r.scanned! <= 500, `scanned ${r.scanned}`);
  assert.ok(r.messages.every((m) => new Date(m.received!).getTime() >= since.getTime()));
});

test('listMessages: unread only, with paging', async () => {
  const fake = new FakeOutlook();
  fake.messages = makeMessages(2, 90, 1, NEWEST); // every third is unread → 30
  const folder = fake.tree().byId.get(2)!;
  const page1 = await listMessages(fake.asOutlook(), {
    folder,
    offset: 0,
    limit: 20,
    unreadOnly: true,
    preview: false,
  });
  const page2 = await listMessages(fake.asOutlook(), {
    folder,
    offset: 20,
    limit: 20,
    unreadOnly: true,
    preview: false,
  });
  assert.equal(page1.returned, 20);
  assert.equal(page1.hasMore, true);
  assert.equal(page2.returned, 10);
  assert.equal(page2.hasMore, false);
  assert.ok([...page1.messages, ...page2.messages].every((m) => !m.isRead));
});

test('search matches subject and sender locally and tops up with new mail', async () => {
  const fake = new FakeOutlook();
  fake.messages = [
    ...makeMessages(2, 500, 1, NEWEST),
    ...makeMessages(3, 10, 5000, NEWEST, { subject: 'Quarterly Board Pack' }),
  ];
  const tree = fake.tree();
  const index = new SearchIndex(fake.asOutlook());
  const scope = subtree(tree, 2, true);

  const r1 = await index.search({ query: '"board pack"', folders: scope, offset: 0, limit: 5 });
  assert.equal(r1.totalMatches, 10);
  assert.equal(r1.returned, 5);
  assert.equal(r1.results[0]!.folderPath, 'Inbox/Projects');

  const r2 = await index.search({ query: 'cafe', folders: scope, offset: 0, limit: 100 });
  assert.equal(r2.totalMatches, 255); // accent-insensitive sender-name match (even indexes)

  const byFrom = await index.search({
    from: 'alex@example.com',
    folders: scope,
    offset: 0,
    limit: 1,
  });
  assert.equal(byFrom.totalMatches, 255); // odd indexes in both folders

  // New mail arrives at the top of the Inbox: only the head is re-read.
  const before = fake.calls.length;
  fake.messages.push(
    ...makeMessages(2, 3, 9000, new Date(NEWEST.getTime() + 3_600_000 * 5), {
      subject: 'Fresh news',
    })
  );
  const r3 = await index.search({ query: 'fresh', folders: scope, offset: 0, limit: 10 });
  assert.equal(r3.totalMatches, 3);
  const reads = fake.calls.slice(before).filter((c) => c.method === 'listRange');
  for (const c of reads) assert.ok((c.args[2] as number) <= 30, `small read ${String(c.args)}`);
});

test('search with fresh fingerprints skips unchanged folders entirely', async () => {
  const fake = new FakeOutlook();
  fake.messages = [...makeMessages(2, 200, 1, NEWEST), ...makeMessages(3, 50, 5000, NEWEST)];
  const index = new SearchIndex(fake.asOutlook());
  const run = () =>
    index.search({
      query: 'subject',
      folders: subtree(fake.tree(), 2, true),
      freshFingerprints: true,
      offset: 0,
      limit: 5,
    });

  assert.equal((await run()).totalMatches, 250);
  let before = fake.calls.length;
  assert.equal((await run()).totalMatches, 250);
  assert.equal(fake.calls.length, before, 'no Outlook reads when nothing changed');

  // New mail in the subfolder only: that folder alone is re-checked.
  fake.messages.push(
    ...makeMessages(3, 2, 7000, new Date(NEWEST.getTime() + 3_600_000), { subject: 'Subject new' })
  );
  before = fake.calls.length;
  assert.equal((await run()).totalMatches, 252);
  const touched = new Set(fake.calls.slice(before).map((c) => c.args[0]));
  assert.deepEqual([...touched], [3]);
});

test('a since-search skips folders whose newest message is older, without reading them', async () => {
  const fake = new FakeOutlook();
  const old = new Date('2025-01-01T00:00:00Z');
  fake.messages = [...makeMessages(2, 30, 1, NEWEST), ...makeMessages(3, 500, 5000, old)];
  const index = new SearchIndex(fake.asOutlook());
  const r = await index.search({
    query: 'subject',
    since: new Date(NEWEST.getTime() - 10 * 3_600_000),
    folders: subtree(fake.tree(), 2, true),
    freshFingerprints: true,
    offset: 0,
    limit: 5,
  });
  assert.equal(r.totalMatches, 11);
  assert.ok(!fake.calls.some((c) => c.args[0] === 3), 'old folder never read');
});

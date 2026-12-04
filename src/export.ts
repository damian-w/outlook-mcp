import { createReadStream } from 'node:fs';
import {
  appendFile,
  chmod,
  open,
  rename,
  rm,
  rmdir,
  stat,
  truncate,
  writeFile,
} from 'node:fs/promises';
import { createInterface } from 'node:readline';
import { join } from 'node:path';
import type { ExportItem, Outlook, MessageDetail } from './outlook.ts';
import { OutlookError } from './applescript/runner.ts';
import type { Folder, FolderTree } from './folders.ts';
import { subtree } from './folders.ts';
import type { Progress } from './messages.ts';
import { ensureExportRoot, mkdirPrivate } from './config.ts';
import { htmlToText, safeFileName } from './util.ts';

// ---------------------------------------------------------------------------
// Download status (read-only; counts only)
// ---------------------------------------------------------------------------

export interface FolderDownloadStatus {
  id: number;
  path: string;
  messages: number;
  notDownloaded: number;
}

export async function downloadStatus(
  outlook: Outlook,
  folders: Folder[],
  signal?: AbortSignal,
  progress?: Progress
): Promise<{ folders: FolderDownloadStatus[]; messages: number; notDownloaded: number }> {
  const out: FolderDownloadStatus[] = [];
  let messages = 0;
  let notDownloaded = 0;
  for (const f of folders) {
    if (signal?.aborted) break;
    if (f.messages === 0) continue;
    const c = await outlook.downloadCount(f.id, { signal, timeoutMs: 600_000 });
    messages += c.total;
    notDownloaded += c.notDownloaded;
    if (c.total > 0)
      out.push({ id: f.id, path: f.path, messages: c.total, notDownloaded: c.notDownloaded });
    await progress?.(`Checked ${f.path}: ${c.notDownloaded} of ${c.total} not downloaded yet`);
  }
  out.sort((a, b) => b.notDownloaded - a.notDownloaded || a.path.localeCompare(b.path));
  return { folders: out, messages, notDownloaded };
}

// ---------------------------------------------------------------------------
// Saving one message's attachments
// ---------------------------------------------------------------------------

async function fileSize(path: string): Promise<number | null> {
  try {
    return (await stat(path)).size;
  } catch {
    return null;
  }
}

/**
 * Outlook saved attachment N as "<dir>/N"; give each file a safe readable name "N-name.ext"
 * (owner-only) and report where it is. Names from the email never reach a path before this point.
 */
async function finishAttachmentFiles(
  dir: string,
  atts: { index: number; name: string; saved: boolean }[]
): Promise<{ index: number; file: string | null }[]> {
  const out: { index: number; file: string | null }[] = [];
  for (const a of atts) {
    const raw = join(dir, String(a.index));
    if (!a.saved || (await fileSize(raw)) === null) {
      out.push({ index: a.index, file: null });
      continue;
    }
    const name = `${a.index}-${safeFileName(a.name, 'attachment')}`;
    await rename(raw, join(dir, name));
    await chmod(join(dir, name), 0o600);
    out.push({ index: a.index, file: name });
  }
  return out;
}

export async function saveMessageAttachments(
  outlook: Outlook,
  exportRootSetting: string,
  messageId: number,
  signal?: AbortSignal
) {
  const root = await ensureExportRoot(exportRootSetting);
  const dir = join(root, 'attachments', String(messageId));
  await rm(dir, { recursive: true, force: true }); // a fresh copy each time
  await mkdirPrivate(dir);
  const saved = await outlook.saveAttachments(messageId, dir, { signal, timeoutMs: 600_000 });
  const files = await finishAttachmentFiles(dir, saved.attachments);
  if (saved.attachments.length === 0) await rmdir(dir).catch(() => undefined);
  return {
    messageId,
    directory: saved.attachments.length > 0 ? dir : null,
    attachments: saved.attachments.map((a, i) => ({
      index: a.index,
      name: a.name,
      contentType: a.contentType,
      size: a.size,
      path: files[i]?.file ? join(dir, files[i]!.file!) : null,
    })),
  };
}

// ---------------------------------------------------------------------------
// Folder export
// ---------------------------------------------------------------------------

export interface ExportOptions {
  tree: FolderTree;
  folder: Folder;
  includeSubfolders: boolean;
  since?: Date;
  until?: Date;
  includeEml: boolean;
  includeAttachments: boolean;
  maxMessages: number;
  exportRootSetting: string;
  signal?: AbortSignal;
  progress?: Progress;
}

interface Selected {
  id: number;
  folder: Folder;
  received: number | null;
  downloaded: boolean;
}

const SCAN_CHUNK = 5000;
const BATCH = 20;

/** Errors that affect every message, so retrying one by one would not help. */
const FATAL: ReadonlySet<string> = new Set([
  'CANCELLED',
  'NOT_RUNNING',
  'PERMISSION_DENIED',
  'ACCOUNT_NOT_FOUND',
]);

function throwIfAborted(signal?: AbortSignal): void {
  if (signal?.aborted) throw new OutlookError('CANCELLED', 'The request was cancelled.');
}

/** Every message in scope (ids, dates, download state) using plain reads, newest first per folder. */
async function selectMessages(outlook: Outlook, o: ExportOptions, scope: Folder[]) {
  const since = o.since?.getTime();
  const until = o.until?.getTime();
  const selected: Selected[] = [];
  const totals = new Map<number, number>();
  for (const f of scope) {
    let start = 1;
    let prev = Infinity;
    let ordered = true; // newest-first so far; only then may we stop early at `since`
    for (;;) {
      throwIfAborted(o.signal);
      const r = await outlook.listRange(f.id, start, start + SCAN_CHUNK - 1, false, {
        signal: o.signal,
        timeoutMs: 600_000,
      });
      totals.set(f.id, r.total);
      for (const row of r.rows) {
        const t = row.received ? row.received.getTime() : null;
        if (t !== null) {
          if (t > prev) ordered = false;
          prev = t;
        }
        if (since !== undefined && (t === null || t < since)) continue;
        if (until !== undefined && (t === null || t > until)) continue;
        selected.push({ id: row.id, folder: f, received: t, downloaded: row.downloaded });
      }
      start += r.rows.length;
      await o.progress?.(
        `Checked ${Math.min(start - 1, r.total)} of ${r.total} messages in ${f.path}`
      );
      if (r.rows.length === 0 || start > r.total) break;
      if (ordered && since !== undefined && prev < since) break; // the rest is older still
    }
  }
  // de-duplicate (a message moving between folders mid-scan) keeping the first sighting
  const seen = new Set<number>();
  return {
    selected: selected.filter((s) => (seen.has(s.id) ? false : (seen.add(s.id), true))),
    totals,
  };
}

function exportDirName(folder: Folder): string {
  return `${safeFileName(folder.path.split('/').join(' - '), 'folder', 100)} (${folder.id})`;
}

/**
 * Ids already in messages.jsonl. Streams the file (it can be gigabytes) and reads only each line's
 * leading `{"id":N,`. A torn last line from an interrupted run is cut off first, so that message is
 * simply exported again.
 */
async function alreadyExported(jsonlPath: string): Promise<Set<number>> {
  const done = new Set<number>();
  let size: number;
  try {
    size = (await stat(jsonlPath)).size;
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code === 'ENOENT') return done;
    throw e;
  }
  if (size > 0) await dropTornLastLine(jsonlPath, size);
  const lines = createInterface({ input: createReadStream(jsonlPath), crlfDelay: Infinity });
  for await (const line of lines) {
    const m = /^\{"id":(\d+),/.exec(line);
    if (m) done.add(Number(m[1]));
  }
  return done;
}

async function dropTornLastLine(path: string, size: number): Promise<void> {
  const fh = await open(path, 'r');
  try {
    const tailLen = Math.min(size, 1 << 20);
    const buf = Buffer.alloc(tailLen);
    await fh.read(buf, 0, tailLen, size - tailLen);
    if (buf[tailLen - 1] === 0x0a) return;
    const lastNl = buf.lastIndexOf(0x0a);
    const keep = lastNl === -1 ? (tailLen === size ? 0 : null) : size - tailLen + lastNl + 1;
    if (keep === null) return; // a single line over 1 MiB with no newline: leave it alone
    await fh.close();
    await truncate(path, keep);
  } finally {
    await fh.close().catch(() => undefined);
  }
}

function bodyOf(d: MessageDetail): { body: string; bodySource: 'plain' | 'html' | 'none' } {
  if (d.text && d.text.trim()) return { body: d.text, bodySource: 'plain' };
  if (d.html && d.html.trim()) return { body: htmlToText(d.html), bodySource: 'html' };
  return { body: '', bodySource: 'none' };
}

export type ExportResult =
  | {
      status: 'waiting_for_download';
      written: false;
      selected: number;
      notDownloaded: number;
      folders: { id: number; path: string; notDownloaded: number }[];
      note: string;
    }
  | {
      status: 'complete' | 'partial';
      written: true;
      directory: string;
      selected: number;
      exportedThisRun: number;
      alreadyExported: number;
      protectedHeadersOnly: number;
      remaining: number;
      problems: { id: number; problem: string }[];
      changedDuringExport: { id: number; path: string; before: number; after: number }[];
      note: string;
    };

/** Runs one batch; if the whole batch fails, retries its messages one at a time. */
async function runBatch(
  outlook: Outlook,
  dir: string,
  ids: number[],
  o: ExportOptions
): Promise<ExportItem[]> {
  const opts = { signal: o.signal, timeoutMs: 900_000 };
  try {
    return await outlook.exportBatch(dir, ids, o.includeEml, o.includeAttachments, opts);
  } catch (e) {
    if (e instanceof OutlookError && FATAL.has(e.code)) throw e;
    if (ids.length === 1) {
      return [{ id: ids[0]!, status: 'error', error: e instanceof Error ? e.message : String(e) }];
    }
    const out: ExportItem[] = [];
    for (const id of ids) out.push(...(await runBatch(outlook, dir, [id], o)));
    return out;
  }
}

/**
 * Exports a folder only once every selected message is fully downloaded by Outlook's own sync.
 * Writes <root>/<folder> (<id>)/messages.jsonl, eml/<id>.eml and attachments/<id>/<n>-<name>.
 * A message is added to messages.jsonl only after all of its requested files were saved, so the
 * file doubles as the progress record: running the export again continues where it stopped.
 */
export async function exportFolder(outlook: Outlook, o: ExportOptions): Promise<ExportResult> {
  const scope = subtree(o.tree, o.folder.id, o.includeSubfolders);
  const { selected, totals } = await selectMessages(outlook, o, scope);

  // Gate: nothing is written until every selected message is complete.
  const pending = selected.filter((s) => !s.downloaded);
  if (pending.length > 0) {
    const byFolder = new Map<number, { id: number; path: string; notDownloaded: number }>();
    for (const p of pending) {
      const e = byFolder.get(p.folder.id) ?? {
        id: p.folder.id,
        path: p.folder.path,
        notDownloaded: 0,
      };
      e.notDownloaded++;
      byFolder.set(p.folder.id, e);
    }
    return {
      status: 'waiting_for_download',
      written: false,
      selected: selected.length,
      notDownloaded: pending.length,
      folders: [...byFolder.values()].sort((a, b) => b.notDownloaded - a.notDownloaded),
      note: 'Nothing was written. Outlook is still downloading some of these messages through its normal sync; run the export again once outlook_download_status shows 0 not downloaded.',
    };
  }

  const root = await ensureExportRoot(o.exportRootSetting);
  const dir = join(root, exportDirName(o.folder));
  await mkdirPrivate(join(dir, 'eml'));
  await mkdirPrivate(join(dir, 'attachments'));
  const jsonlPath = join(dir, 'messages.jsonl');
  const done = await alreadyExported(jsonlPath);
  const todo = selected.filter((s) => !done.has(s.id));
  const thisRun = todo.slice(0, o.maxMessages);
  const problems: { id: number; problem: string }[] = [];
  let exported = 0;
  let protectedCount = 0;

  for (let i = 0; i < thisRun.length; i += BATCH) {
    throwIfAborted(o.signal);
    const batch = thisRun.slice(i, i + BATCH);
    // Clear leftovers of an earlier failed attempt, then give each message a private folder.
    for (const s of batch) {
      await rm(join(dir, 'eml', `${s.id}.eml`), { force: true });
      await rm(join(dir, 'attachments', String(s.id)), { recursive: true, force: true });
      if (o.includeAttachments) await mkdirPrivate(join(dir, 'attachments', String(s.id)));
    }
    const items = await runBatch(
      outlook,
      dir,
      batch.map((s) => s.id),
      o
    );
    const lines: string[] = [];
    for (const item of items) {
      const sel = batch.find((s) => s.id === item.id);
      const attDir = join(dir, 'attachments', String(item.id));
      if (item.status === 'not_downloaded' || item.status === 'error') {
        problems.push({
          id: item.id,
          problem:
            item.status === 'not_downloaded'
              ? 'not downloaded any more (skipped; will retry next run)'
              : `${item.error} (will retry next run)`,
        });
        await rm(attDir, { recursive: true, force: true });
        continue;
      }
      const d = item.detail;
      const base = {
        id: d.id,
        folderId: sel?.folder.id ?? d.folderId,
        folderPath: sel?.folder.path ?? null,
        subject: d.subject,
        from: d.from,
        to: d.to,
        cc: d.cc,
        bcc: d.bcc,
        sent: d.sent,
        received: d.received,
        isRead: d.isRead,
        priority: d.priority,
        flag: d.flag,
        categories: d.categories,
        rightsProtected: d.rightsProtected,
        encrypted: d.encrypted,
      };
      if (item.status === 'protected') {
        await rm(attDir, { recursive: true, force: true });
        lines.push(
          JSON.stringify({
            ...base,
            bodySource: 'protected',
            body: null,
            attachments: [],
            eml: null,
          })
        );
        protectedCount++;
        exported++;
        continue;
      }

      let attFiles: { index: number; file: string | null }[] = [];
      let failed: string | null = null;
      if (o.includeAttachments) {
        attFiles = await finishAttachmentFiles(
          attDir,
          d.attachments.map((a, k) => ({
            index: a.index,
            name: a.name,
            saved: item.attachmentsSaved[k] ?? false,
          }))
        );
        if (d.attachments.length === 0) await rmdir(attDir).catch(() => undefined);
        const missing = attFiles.filter((f) => f.file === null).length;
        if (missing > 0) failed = `${missing} attachment(s) could not be saved`;
      }
      let emlFile: string | null = null;
      if (o.includeEml && !failed) {
        const p = join(dir, 'eml', `${d.id}.eml`);
        if (item.emlSaved && (await fileSize(p))) {
          await chmod(p, 0o600);
          emlFile = `eml/${d.id}.eml`;
        } else {
          failed = '.eml file could not be saved';
        }
      }
      if (failed) {
        problems.push({ id: d.id, problem: `${failed} (will retry next run)` });
        await rm(join(dir, 'eml', `${d.id}.eml`), { force: true });
        await rm(attDir, { recursive: true, force: true });
        continue;
      }
      const { body, bodySource } = bodyOf(d);
      lines.push(
        JSON.stringify({
          ...base,
          bodySource,
          body,
          attachments: d.attachments.map((a, k) => ({
            index: a.index,
            name: a.name,
            contentType: a.contentType,
            size: a.size,
            file: attFiles[k]?.file ? `attachments/${d.id}/${attFiles[k]!.file}` : null,
          })),
          eml: emlFile,
        })
      );
      exported++;
    }
    if (lines.length > 0) await appendFile(jsonlPath, lines.join('\n') + '\n', { mode: 0o600 });
    await o.progress?.(`Exported ${exported} of ${thisRun.length} (${todo.length} to go in total)`);
  }

  // Did mail arrive in or leave these folders while we worked?
  const changed: { id: number; path: string; before: number; after: number }[] = [];
  for (const f of scope) {
    const r = await outlook.listRange(f.id, 1, 0, false, { signal: o.signal });
    const before = totals.get(f.id) ?? 0;
    if (r.total !== before) changed.push({ id: f.id, path: f.path, before, after: r.total });
  }

  const remaining = todo.length - exported;
  await writeFile(
    join(dir, 'export-info.json'),
    JSON.stringify(
      {
        folderId: o.folder.id,
        folderPath: o.folder.path,
        includeSubfolders: o.includeSubfolders,
        since: o.since?.toISOString() ?? null,
        until: o.until?.toISOString() ?? null,
        lastRun: new Date().toISOString(),
        messagesInFile: done.size + exported,
        remaining,
      },
      null,
      2
    ) + '\n',
    { mode: 0o600 }
  );
  return {
    status: remaining > 0 ? 'partial' : 'complete',
    written: true,
    directory: dir,
    selected: selected.length,
    exportedThisRun: exported,
    alreadyExported: done.size,
    protectedHeadersOnly: protectedCount,
    remaining,
    problems: problems.slice(0, 50),
    changedDuringExport: changed,
    note:
      remaining > 0
        ? `Exported ${exported} this run; call outlook_export_folder again with the same folder to continue (${remaining} left${problems.length ? `, including ${problems.length} that failed and will be retried` : ''}).`
        : changed.length > 0
          ? 'Export complete, but the folder changed during the export; run it again to pick up new messages.'
          : 'Export complete.',
  };
}

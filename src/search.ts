import type { Outlook, RangeRow } from './outlook.ts';
import type { Folder } from './folders.ts';
import type { Progress } from './messages.ts';
import { foldText, queryTerms, toLocalIso } from './util.ts';
import { OutlookError } from './applescript/runner.ts';

/**
 * In-memory index of subject / sender / date per folder, filled by plain bulk reads and matched in
 * this process. Outlook's own search is never used. Nothing is written to disk; the index lives only
 * while the server runs, and is topped up incrementally as new mail arrives.
 */

interface Entry {
  id: number;
  subject: string | null;
  fromName: string;
  fromAddress: string;
  received: number | null;
  hay: string;
  from: string;
}

interface FolderIndex {
  total: number;
  entries: Entry[];
  ids: Set<number>;
  /** 1-based position of the next message to read (always moves forward, even over duplicates). */
  next: number;
  /** Received dates never increased so far, so reading can stop at a `since` date. */
  ordered: boolean;
  complete: boolean;
}

const CHUNK = 2000;
/** With a `since` date, start small and double: most folders only need their newest few hundred. */
const FIRST_CHUNK_WITH_SINCE = 250;
const HEAD = 20;

function toEntry(r: RangeRow): Entry {
  const from = foldText(`${r.fromName} ${r.fromAddress}`);
  return {
    id: r.id,
    subject: r.subject,
    fromName: r.fromName,
    fromAddress: r.fromAddress,
    received: r.received ? r.received.getTime() : null,
    hay: `${foldText(r.subject)} ${from}`,
    from,
  };
}

export interface SearchOptions {
  query?: string;
  from?: string;
  since?: Date;
  until?: Date;
  folders: Folder[];
  /**
   * True when each folder's `messages`, `newestId` and `newestReceived` come from a recent bulk read:
   * an index whose total and newest id still match is reused without re-reading the folder head,
   * and folders with nothing newer than `since` are skipped.
   */
  freshFingerprints?: boolean;
  offset: number;
  limit: number;
  signal?: AbortSignal;
  progress?: Progress;
}

export interface SearchHit {
  id: number;
  folderId: number;
  folderPath: string;
  subject: string | null;
  from: { name: string; address: string };
  received: string | null;
}

export interface SearchResult {
  totalMatches: number;
  offset: number;
  returned: number;
  hasMore: boolean;
  foldersSearched: number;
  messagesSearched: number;
  results: SearchHit[];
}

export class SearchIndex {
  private readonly byFolder = new Map<number, FolderIndex>();

  private readonly outlook: Outlook;
  constructor(outlook: Outlook) {
    this.outlook = outlook;
  }

  /** Makes sure the folder's index covers everything received at or after `since` (or everything). */
  async ensure(
    folder: Folder,
    since: number | undefined,
    signal?: AbortSignal,
    progress?: Progress,
    freshFingerprint = false
  ): Promise<FolderIndex> {
    const opts = { signal, timeoutMs: 600_000 };
    let idx = this.byFolder.get(folder.id);

    const unchanged =
      idx !== undefined &&
      freshFingerprint &&
      folder.messages === idx.total &&
      (idx.total === 0 || (folder.newestId !== null && folder.newestId === idx.entries[0]?.id));

    if (idx && !unchanged) {
      const head = await this.outlook.listRange(folder.id, 1, HEAD, false, opts);
      const same =
        head.total === idx.total && head.rows.every((r, i) => idx!.entries[i]?.id === r.id);
      if (!same) {
        const added = head.total - idx.total;
        let refreshed = false;
        if (added > 0 && added <= CHUNK) {
          // New mail arrives at the top: read it, and check the old top follows directly after.
          const top = await this.outlook.listRange(folder.id, 1, added + HEAD, true, opts);
          const tail = top.rows.slice(added);
          if (top.stable && tail.every((r, i) => idx!.entries[i]?.id === r.id)) {
            const fresh = top.rows
              .slice(0, added)
              .filter((r) => !idx!.ids.has(r.id))
              .map(toEntry);
            idx.entries.unshift(...fresh);
            for (const e of fresh) idx.ids.add(e.id);
            idx.next += added; // everything already read moved down by `added`
            idx.total = top.total;
            refreshed = true;
          }
        }
        if (!refreshed) idx = undefined; // moved/deleted mail: rebuild this folder's index
      }
    }
    if (!idx) {
      idx = { total: 0, entries: [], ids: new Set(), next: 1, ordered: true, complete: false };
      this.byFolder.set(folder.id, idx);
    }

    let chunk = since !== undefined ? FIRST_CHUNK_WITH_SINCE : CHUNK;
    while (!idx.complete) {
      const last = idx.entries[idx.entries.length - 1];
      if (idx.ordered && since !== undefined && last?.received != null && last.received < since)
        break;
      let r = await this.outlook.listRange(folder.id, idx.next, idx.next + chunk - 1, true, opts);
      if (!r.stable)
        r = await this.outlook.listRange(folder.id, idx.next, idx.next + chunk - 1, true, opts);
      if (!r.stable) {
        throw new OutlookError(
          'SCRIPT_ERROR',
          `Messages in ${folder.path} kept changing while being read (Outlook is busy syncing). Try the search again shortly.`
        );
      }
      idx.total = r.total;
      idx.next += r.rows.length;
      chunk = Math.min(chunk * 2, CHUNK);
      for (const row of r.rows) {
        if (idx.ids.has(row.id)) continue;
        const e = toEntry(row);
        const prev = idx.entries[idx.entries.length - 1]?.received;
        if (prev != null && e.received !== null && e.received > prev) idx.ordered = false;
        idx.ids.add(row.id);
        idx.entries.push(e);
      }
      if (r.rows.length === 0 || idx.next > r.total) idx.complete = true;
      await progress?.(`Indexed ${idx.entries.length} of ${idx.total} messages in ${folder.path}`);
    }
    return idx;
  }

  async search(o: SearchOptions): Promise<SearchResult> {
    const terms = queryTerms(o.query ?? '');
    const fromTerms = queryTerms(o.from ?? '');
    const since = o.since?.getTime();
    const until = o.until?.getTime();
    const hits: (SearchHit & { t: number })[] = [];
    let searched = 0;

    for (const folder of o.folders) {
      if (o.signal?.aborted) break;
      // A folder whose newest message predates `since` has nothing to find: skip it unread.
      const newest = folder.newestReceived?.getTime();
      if (o.freshFingerprints && since !== undefined && newest !== undefined && newest < since)
        continue;
      const idx = await this.ensure(folder, since, o.signal, o.progress, o.freshFingerprints);
      for (const e of idx.entries) {
        if (since !== undefined && (e.received === null || e.received < since)) continue;
        if (until !== undefined && (e.received === null || e.received > until)) continue;
        searched++;
        if (!terms.every((t) => e.hay.includes(t))) continue;
        if (!fromTerms.every((t) => e.from.includes(t))) continue;
        hits.push({
          id: e.id,
          folderId: folder.id,
          folderPath: folder.path,
          subject: e.subject,
          from: { name: e.fromName, address: e.fromAddress },
          received: toLocalIso(e.received === null ? null : new Date(e.received)),
          t: e.received ?? 0,
        });
      }
    }
    hits.sort((a, b) => b.t - a.t);
    const page = hits.slice(o.offset, o.offset + o.limit).map(({ t: _t, ...h }) => h);
    return {
      totalMatches: hits.length,
      offset: o.offset,
      returned: page.length,
      hasMore: o.offset + page.length < hits.length,
      foldersSearched: o.folders.length,
      messagesSearched: searched,
      results: page,
    };
  }
}

import type { IdRange, Outlook, RangeRow } from './outlook.ts';
import type { Folder } from './folders.ts';
import type { Progress } from './messages.ts';
import { foldText, queryTerms, toLocalIso } from './util.ts';
import { OutlookError } from './applescript/runner.ts';

/**
 * In-memory index of subject / sender / date per folder, filled by plain bulk reads and matched in
 * this process. Outlook's own search is never used. Nothing is written to disk; the index lives only
 * while the server runs.
 *
 * Keeping it current:
 *  - new mail at the top of a folder is read on its own;
 *  - any other change to a folder's count or newest message (deleted, moved-in or older mail synced
 *    in) is found by comparing message ids, and only the new messages are read;
 *  - an index unchecked for `revalidateMs` is compared id by id even if nothing seems to have
 *    changed, which catches a change that kept a folder's count and newest message the same.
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
  /** When the indexed messages were last checked against the folder id by id (or first read). */
  verifiedAt: number;
}

/** How long an index is trusted, without new mail or a count change, before its ids are checked. */
export const REVALIDATE_MS = 15 * 60_000;
const CHUNK = 2000;
/** Ids are cheap to read, so they go in bigger steps. */
const ID_CHUNK = 10_000;
/** New messages closer together than this are read in one range. */
const GAP = 20;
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
  private readonly revalidateMs: number;
  private readonly now: () => number;
  constructor(outlook: Outlook, opts: { revalidateMs?: number; now?: () => number } = {}) {
    this.outlook = outlook;
    this.revalidateMs = opts.revalidateMs ?? REVALIDATE_MS;
    this.now = opts.now ?? Date.now;
  }

  private isStale(idx: FolderIndex): boolean {
    return this.now() - idx.verifiedAt >= this.revalidateMs;
  }

  /**
   * Brings an index in line with its folder by message ids: drops messages that are gone, reads the
   * ones that are new among those already indexed, and keeps the folder's order. Ids are read from
   * the top until every indexed message has been seen (or the folder ends); `first` may hold that
   * first read already. Returns false if the folder kept changing, so the caller rebuilds instead.
   */
  private async reconcile(
    folder: Folder,
    idx: FolderIndex,
    opts: { signal?: AbortSignal; timeoutMs: number },
    first?: IdRange | null
  ): Promise<boolean> {
    const startedAt = this.now();
    const current: number[] = [];
    const seen = new Set<number>();
    let total = -1;
    let chunk = Math.min(ID_CHUNK, Math.max(FIRST_CHUNK_WITH_SINCE, idx.next - 1 + HEAD));
    let pending = first ?? undefined;
    for (let start = 1; ;) {
      const r =
        pending ??
        (
          await this.outlook.listIds([{ folderId: folder.id, start, end: start + chunk - 1 }], opts)
        ).get(folder.id);
      pending = undefined;
      if (!r || !r.stable || (total !== -1 && r.total !== total)) return false;
      total = r.total;
      for (const id of r.ids) {
        current.push(id);
        if (idx.ids.has(id)) seen.add(id);
      }
      start += r.ids.length;
      if (r.ids.length === 0 || start > total || seen.size === idx.ids.size) break;
      chunk = Math.min(chunk * 2, ID_CHUNK);
    }

    // Positions 1..covered hold every indexed message that is still there; below that is unread.
    let covered = 0;
    for (let i = current.length - 1; i >= 0; i--) {
      if (idx.ids.has(current[i]!)) {
        covered = i + 1;
        break;
      }
    }

    // Read the new messages among them, in ranges.
    const ranges: [number, number][] = [];
    for (let p = 1; p <= covered; p++) {
      if (idx.ids.has(current[p - 1]!)) continue;
      const last = ranges[ranges.length - 1];
      if (last && p - last[1] <= GAP && p - last[0] < CHUNK) last[1] = p;
      else ranges.push([p, p]);
    }
    const fresh = new Map<number, Entry>();
    for (const [a, b] of ranges) {
      const r = await this.outlook.listRange(folder.id, a, b, true, opts);
      if (!r.stable || r.total !== total || r.rows.length !== b - a + 1) return false;
      for (const [k, row] of r.rows.entries()) {
        if (row.id !== current[a - 1 + k]) return false; // moved since the ids were read
        if (!idx.ids.has(row.id)) fresh.set(row.id, toEntry(row));
      }
    }

    const known = new Map(idx.entries.map((e) => [e.id, e]));
    const entries: Entry[] = [];
    const ids = new Set<number>();
    let ordered = true;
    let prev: number | null = null;
    for (const id of current.slice(0, covered)) {
      if (ids.has(id)) continue;
      const e = known.get(id) ?? fresh.get(id);
      if (!e) return false;
      if (prev !== null && e.received !== null && e.received > prev) ordered = false;
      if (e.received !== null) prev = e.received;
      entries.push(e);
      ids.add(id);
    }
    idx.entries = entries;
    idx.ids = ids;
    idx.total = total;
    idx.next = covered + 1;
    idx.complete = covered >= total;
    idx.ordered = ordered;
    idx.verifiedAt = startedAt;
    return true;
  }

  /** Makes sure the folder's index covers everything received at or after `since` (or everything). */
  async ensure(
    folder: Folder,
    since: number | undefined,
    o: {
      signal?: AbortSignal;
      progress?: Progress;
      freshFingerprint?: boolean;
      /** The folder's first ids, already read for a stale index. */
      prefetched?: IdRange | null;
    } = {}
  ): Promise<FolderIndex> {
    const opts = { signal: o.signal, timeoutMs: 600_000 };
    let idx = this.byFolder.get(folder.id);

    if (idx && this.isStale(idx)) {
      if (!(await this.reconcile(folder, idx, opts, o.prefetched))) idx = undefined;
    } else if (idx) {
      const unchanged =
        o.freshFingerprint === true &&
        folder.messages === idx.total &&
        (idx.total === 0 || (folder.newestId !== null && folder.newestId === idx.entries[0]?.id));
      if (!unchanged) {
        const head = await this.outlook.listRange(folder.id, 1, HEAD, false, opts);
        const same =
          head.total === idx.total && head.rows.every((r, i) => idx!.entries[i]?.id === r.id);
        if (!same) {
          const added = head.total - idx.total;
          // Mail added at the top pushes the old top down by `added`; if the top is unchanged, or
          // the head shows it did not move that way, the change is elsewhere.
          const atTop =
            added > 0 &&
            added <= CHUNK &&
            head.rows[0]?.id !== idx.entries[0]?.id &&
            (added >= HEAD || head.rows.slice(added).every((r, i) => idx!.entries[i]?.id === r.id));
          let refreshed = false;
          if (atTop) {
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
          // Deleted, moved or older mail: compare ids, read only what is new.
          if (!refreshed && !(await this.reconcile(folder, idx, opts))) idx = undefined;
        }
      }
    }
    if (!idx) {
      idx = {
        total: 0,
        entries: [],
        ids: new Set(),
        next: 1,
        ordered: true,
        complete: false,
        verifiedAt: this.now(),
      };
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
      await o.progress?.(
        `Indexed ${idx.entries.length} of ${idx.total} messages in ${folder.path}`
      );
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

    // A folder whose newest message predates `since` has nothing to find: skip it unread.
    const folders = o.folders.filter((f) => {
      const newest = f.newestReceived?.getTime();
      return !(
        o.freshFingerprints &&
        since !== undefined &&
        newest !== undefined &&
        newest < since
      );
    });

    // Indexes due for an id check get their first ids in one Outlook call for all folders.
    const due = folders.flatMap((f) => {
      const idx = this.byFolder.get(f.id);
      if (!idx || !this.isStale(idx)) return [];
      const grown = o.freshFingerprints ? Math.max(0, (f.messages ?? 0) - idx.total) : 0;
      return [{ folderId: f.id, start: 1, end: Math.max(1, idx.next - 1 + grown + HEAD) }];
    });
    let prefetched = new Map<number, IdRange | null>();
    if (due.length > 0) {
      await o.progress?.(`Checking ${due.length} indexed folders for moved or deleted mail`);
      prefetched = await this.outlook.listIds(due, { signal: o.signal, timeoutMs: 600_000 });
    }

    for (const folder of folders) {
      if (o.signal?.aborted) break;
      const idx = await this.ensure(folder, since, {
        signal: o.signal,
        progress: o.progress,
        freshFingerprint: o.freshFingerprints,
        prefetched: prefetched.get(folder.id),
      });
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

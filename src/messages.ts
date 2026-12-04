import type { Outlook, RangeRow } from './outlook.ts';
import type { Folder } from './folders.ts';
import { toLocalIso } from './util.ts';

export type Progress = (message: string) => Promise<void>;

export interface MessageSummary {
  id: number;
  subject: string | null;
  from: { name: string; address: string };
  received: string | null;
  isRead: boolean;
  /** false while Outlook's own sync has only fetched the headers. */
  downloaded: boolean;
  attachments?: number | null;
  preview?: string | null;
  /** Rights-protected or S/MIME-encrypted: content is never read by this server. */
  protected?: true;
}

export function summarize(r: RangeRow): MessageSummary {
  return {
    id: r.id,
    subject: r.subject,
    from: { name: r.fromName, address: r.fromAddress },
    received: toLocalIso(r.received),
    isRead: r.isRead,
    downloaded: r.downloaded,
  };
}

export interface ListOptions {
  folder: Folder;
  offset: number;
  limit: number;
  unreadOnly: boolean;
  since?: Date;
  until?: Date;
  preview: boolean;
  signal?: AbortSignal;
  progress?: Progress;
}

export interface ListResult {
  folder: { id: number; path: string };
  totalInFolder: number;
  offset: number;
  returned: number;
  hasMore: boolean;
  filtered: boolean;
  scanned?: number;
  messages: MessageSummary[];
}

const SCAN_CHUNK = 500;

/**
 * Lists messages newest first. Without filters this is one range read. With filters it scans in
 * chunks (plain reads, filtered here, never Outlook's search) and stops as early as it safely can.
 */
export async function listMessages(outlook: Outlook, o: ListOptions): Promise<ListResult> {
  const opts = { signal: o.signal, timeoutMs: 300_000 };
  const filtered = o.unreadOnly || o.since !== undefined || o.until !== undefined;
  let rows: RangeRow[];
  let total: number;
  let hasMore: boolean;
  let scanned: number | undefined;

  if (!filtered) {
    const r = await outlook.listRange(o.folder.id, o.offset + 1, o.offset + o.limit, true, opts);
    rows = r.rows;
    total = r.total;
    hasMore = o.offset + rows.length < total;
  } else {
    const since = o.since?.getTime();
    const until = o.until?.getTime();
    const want = o.offset + o.limit + 1; // one extra tells us whether there is more
    const matches: RangeRow[] = [];
    let unreadSeen = 0;
    let unreadInFolder: number | null = null;
    let prev = Infinity;
    let ordered = true; // newest-first across every chunk so far
    let start = 1;
    total = 0;
    for (;;) {
      const r = await outlook.listRange(o.folder.id, start, start + SCAN_CHUNK - 1, true, opts);
      total = r.total;
      unreadInFolder ??= r.unread;
      if (r.rows.length === 0) break;
      let olderThanSince = false;
      for (const row of r.rows) {
        if (!row.isRead) unreadSeen++;
        const t = row.received?.getTime();
        if (t !== undefined) {
          if (t > prev) ordered = false;
          prev = t;
        }
        if (since !== undefined && t !== undefined && t < since) {
          olderThanSince = true;
          continue;
        }
        if (until !== undefined && t !== undefined && t > until) continue;
        if (o.unreadOnly && row.isRead) continue;
        matches.push(row);
      }
      start += r.rows.length;
      await o.progress?.(`Scanned ${start - 1} of ${total} messages in ${o.folder.path}`);
      if (matches.length >= want) break;
      if (start > total) break;
      if (ordered && olderThanSince) break; // everything further down is older still
      if (
        o.unreadOnly &&
        since === undefined &&
        until === undefined &&
        unreadInFolder !== null &&
        unreadSeen >= unreadInFolder
      )
        break;
    }
    scanned = start - 1;
    hasMore = matches.length > o.offset + o.limit;
    rows = matches.slice(o.offset, o.offset + o.limit);
  }

  const messages = rows.map(summarize);
  const downloadedIds = rows.filter((r) => r.downloaded).map((r) => r.id);
  if (downloadedIds.length > 0) {
    const extras = await outlook.pageExtras(downloadedIds, o.preview, opts);
    for (const m of messages) {
      const x = extras.get(m.id);
      if (!x) continue;
      m.attachments = x.attachments;
      if (x.protected) m.protected = true;
      if (o.preview) m.preview = x.preview;
    }
  }
  return {
    folder: { id: o.folder.id, path: o.folder.path },
    totalInFolder: total,
    offset: o.offset,
    returned: messages.length,
    hasMore,
    filtered,
    ...(scanned !== undefined ? { scanned } : {}),
    messages,
  };
}

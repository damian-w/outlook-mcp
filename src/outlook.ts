import { runAppleScript, OutlookError, type RunOptions } from './applescript/runner.ts';
import * as S from './applescript/scripts.ts';
import type { ASValue } from './applescript/value-parser.ts';
import { appleSecondsToIso, fromAppleSeconds } from './util.ts';

// ---------------------------------------------------------------------------
// Narrowing helpers for parsed AppleScript values
// ---------------------------------------------------------------------------

type Rec = { [key: string]: ASValue };

function rec(v: ASValue, what: string): Rec {
  if (v && typeof v === 'object' && !Array.isArray(v)) return v;
  throw new OutlookError('SCRIPT_ERROR', `Unexpected Outlook output (${what})`);
}
function list(v: ASValue | undefined): ASValue[] {
  return Array.isArray(v) ? v : [];
}
function str(v: ASValue | undefined): string | null {
  return typeof v === 'string' ? v : typeof v === 'number' ? String(v) : null;
}
function num(v: ASValue | undefined): number | null {
  return typeof v === 'number' && Number.isFinite(v) ? v : null;
}
function bool(v: ASValue | undefined): boolean | null {
  return typeof v === 'boolean' ? v : null;
}

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

export interface AccountInfo {
  email: string;
  connected: boolean | null;
  /** Outlook's "download headers only" mode for this account. */
  headersOnlyMode: boolean | null;
  workingOffline: boolean | null;
  isDefault: boolean;
}

export type FolderRole = 'inbox' | 'sent' | 'drafts' | 'deleted' | 'junk' | 'outbox';
const ROLE_ORDER: FolderRole[] = ['inbox', 'sent', 'drafts', 'deleted', 'junk', 'outbox'];

/** 0: structure only; 1: plus message counts; 2: plus each folder's newest message id. */
export type FolderDetail = 0 | 1 | 2;

export interface RawFolder {
  id: number;
  name: string;
  parentId: number | null;
  unread: number;
  messages: number | null;
  /** Id of the newest message (detail level 2 only); with `messages` it fingerprints the folder. */
  newestId: number | null;
  /** When the newest message was received (detail level 2 only). */
  newestReceived: Date | null;
}
export interface RawFolders {
  folders: RawFolder[];
  roles: Partial<Record<FolderRole, number>>;
}

export interface RangeRow {
  id: number;
  subject: string | null;
  fromName: string;
  fromAddress: string;
  received: Date | null;
  isRead: boolean;
  downloaded: boolean;
}
/** Message ids of positions start..end of one folder. */
export interface IdRange {
  total: number;
  /** False when the folder's message count changed during the read. */
  stable: boolean;
  ids: number[];
}

export interface IdRequest {
  folderId: number;
  start: number;
  end: number;
}

export interface RangeResult {
  total: number;
  /** The folder's unread count, read together with the range. */
  unread: number | null;
  stable: boolean;
  rows: RangeRow[];
}

export interface Person {
  name: string;
  address: string;
}
export interface AttachmentInfo {
  index: number;
  name: string;
  contentType: string;
  size: number | null;
}
export interface MessageDetail {
  id: number;
  folderId: number | null;
  downloaded: boolean;
  subject: string | null;
  from: Person;
  to: Person[];
  cc: Person[];
  bcc: Person[];
  sent: string | null;
  received: string | null;
  isRead: boolean | null;
  priority: 'high' | 'normal' | 'low';
  flag: 'none' | 'flagged' | 'completed';
  categories: string[];
  hasHtml: boolean;
  rightsProtected: boolean;
  encrypted: boolean;
  text: string | null;
  html: string | null;
  headers: string | null;
  attachments: AttachmentInfo[];
}

export interface PageExtra {
  id: number;
  ok: boolean;
  downloaded: boolean | null;
  /** Rights-protected or S/MIME-encrypted: attachments and preview are not read. */
  protected: boolean | null;
  attachments: number | null;
  preview: string | null;
}

export interface SavedAttachments {
  attachments: (AttachmentInfo & { saved: boolean })[];
}

export type ExportItem =
  | {
      id: number;
      status: 'ok';
      detail: MessageDetail;
      emlSaved: boolean | null;
      attachmentsSaved: boolean[];
    }
  | { id: number; status: 'not_downloaded' }
  /** Rights-protected or S/MIME: headers only; nothing saved. */
  | { id: number; status: 'protected'; detail: MessageDetail }
  | { id: number; status: 'error'; error: string };

// ---------------------------------------------------------------------------
// Mapping
// ---------------------------------------------------------------------------

function people(v: ASValue | undefined): Person[] {
  if (!v || typeof v !== 'object' || Array.isArray(v)) return [];
  const names = list(v.vNames);
  const addrs = list(v.vAddrs);
  return addrs.map((a, i) => ({ name: str(names[i]) ?? '', address: str(a) ?? '' }));
}

function priority(s: string | null): MessageDetail['priority'] {
  if (s?.includes('high')) return 'high';
  if (s?.includes('low')) return 'low';
  return 'normal';
}

function flag(s: string | null): MessageDetail['flag'] {
  if (s === 'completed') return 'completed';
  if (s === 'not completed') return 'flagged';
  return 'none';
}

export function mapDetail(v: ASValue): MessageDetail {
  const r = rec(v, 'message');
  const names = list(r.vAttNames);
  const types = list(r.vAttTypes);
  const sizes = list(r.vAttSizes);
  return {
    id: num(r.vId) ?? 0,
    folderId: num(r.vFolderId),
    downloaded: bool(r.vPartial) === false,
    subject: str(r.vSubject),
    from: { name: str(r.vFromName) ?? '', address: str(r.vFromAddr) ?? '' },
    to: people(r.vTo),
    cc: people(r.vCc),
    bcc: people(r.vBcc),
    sent: appleSecondsToIso(r.vSent),
    received: appleSecondsToIso(r.vReceived),
    isRead: bool(r.vIsRead),
    priority: priority(str(r.vPriority)),
    flag: flag(str(r.vFlag)),
    categories: list(r.vCats)
      .map((c) => str(c) ?? '')
      .filter(Boolean),
    hasHtml: bool(r.vHasHtml) ?? false,
    rightsProtected: bool(r.vRights) ?? false,
    encrypted: bool(r.vEncrypted) ?? false,
    text: str(r.vText),
    html: str(r.vHtml),
    headers: str(r.vHeaders),
    attachments: names.map((n, i) => ({
      index: i + 1,
      name: str(n) ?? '',
      contentType: str(types[i]) ?? '',
      size: num(sizes[i]),
    })),
  };
}

// ---------------------------------------------------------------------------
// Operations (all read-only against Outlook; save* copy to local files only)
// ---------------------------------------------------------------------------

export class Outlook {
  private readonly account: string;
  constructor(account: string) {
    this.account = account;
  }

  private run(script: string, args: (string | number)[], opts?: RunOptions): Promise<ASValue> {
    return runAppleScript(script, [this.account, ...args.map(String)], opts);
  }

  async accountInfo(opts?: RunOptions): Promise<AccountInfo> {
    const r = rec(await this.run(S.ACCOUNT_INFO, [], opts), 'account');
    const partialMode = bool(r.vPartialMode);
    return {
      email: str(r.vEmail) ?? this.account,
      connected: bool(r.vConnected),
      headersOnlyMode: partialMode,
      workingOffline: bool(r.vOffline),
      isDefault: bool(r.vIsDefault) ?? false,
    };
  }

  async folders(detail: FolderDetail, opts?: RunOptions): Promise<RawFolders> {
    const r = rec(await this.run(S.FOLDERS, [detail], opts), 'folders');
    const ids = list(r.vIds);
    const names = list(r.vNames);
    const parents = list(r.vParents);
    const unread = list(r.vUnread);
    const counts = list(r.vCounts);
    const heads = list(r.vHeads);
    const headDates = list(r.vHeadDates);
    const folders: RawFolder[] = ids.map((id, i) => ({
      id: num(id) ?? 0,
      name: str(names[i]) ?? '',
      parentId: num(parents[i]),
      unread: num(unread[i]) ?? 0,
      messages: detail > 0 ? num(counts[i]) : null,
      newestId: detail > 1 ? num(heads[i]) : null,
      newestReceived: detail > 1 ? fromAppleSeconds(headDates[i]) : null,
    }));
    const roles: Partial<Record<FolderRole, number>> = {};
    list(r.vRoles).forEach((v, i) => {
      const id = num(v);
      const role = ROLE_ORDER[i];
      if (id !== null && role) roles[role] = id;
    });
    return { folders, roles };
  }

  /** Messages start..end (1-based, newest first). `full` adds subject and sender. */
  async listRange(
    folderId: number,
    start: number,
    end: number,
    full: boolean,
    opts?: RunOptions
  ): Promise<RangeResult> {
    const r = rec(
      await this.run(S.LIST_RANGE, [folderId, start, end, full ? '1' : '0'], opts),
      'range'
    );
    const ids = list(r.vIds);
    const subjects = list(r.vSubjects);
    const names = list(r.vNames);
    const addrs = list(r.vAddrs);
    const dates = list(r.vDates);
    const read = list(r.vRead);
    const partial = list(r.vPartial);
    return {
      total: num(r.vTotal) ?? 0,
      unread: num(r.vUnread),
      stable: bool(r.vStable) ?? false,
      rows: ids.map((id, i) => ({
        id: num(id) ?? 0,
        subject: str(subjects[i]),
        fromName: str(names[i]) ?? '',
        fromAddress: str(addrs[i]) ?? '',
        received: fromAppleSeconds(dates[i]),
        isRead: bool(read[i]) ?? false,
        downloaded: bool(partial[i]) === false,
      })),
    };
  }

  /**
   * Message ids only (newest first) for several folders in one call. A folder that failed the
   * account and mailbox checks, or could not be read, maps to null.
   */
  async listIds(reqs: IdRequest[], opts?: RunOptions): Promise<Map<number, IdRange | null>> {
    const out = new Map<number, IdRange | null>();
    if (reqs.length === 0) return out;
    const v = await this.run(
      S.LIST_IDS,
      reqs.map((r) => `${r.folderId},${r.start},${r.end}`),
      opts
    );
    for (const item of list(v)) {
      const r = rec(item, 'id range');
      const id = num(r.vFid);
      if (id === null) continue;
      out.set(
        id,
        bool(r.vOk)
          ? {
              total: num(r.vTotal) ?? 0,
              stable: bool(r.vStable) ?? false,
              ids: list(r.vIds).map((x) => num(x) ?? 0),
            }
          : null
      );
    }
    return out;
  }

  async downloadCount(
    folderId: number,
    opts?: RunOptions
  ): Promise<{ total: number; notDownloaded: number }> {
    const r = rec(await this.run(S.DOWNLOAD_COUNT, [folderId], opts), 'download count');
    return { total: num(r.vTotal) ?? 0, notDownloaded: num(r.vNotDownloaded) ?? 0 };
  }

  async pageExtras(
    ids: number[],
    withPreview: boolean,
    opts?: RunOptions
  ): Promise<Map<number, PageExtra>> {
    const out = new Map<number, PageExtra>();
    if (ids.length === 0) return out;
    const v = await this.run(S.PAGE_EXTRAS, [ids.join(','), withPreview ? '1' : '0'], opts);
    for (const item of list(v)) {
      const r = rec(item, 'page extra');
      const id = num(r.vId) ?? 0;
      const partial = bool(r.vPartial);
      out.set(id, {
        id,
        ok: bool(r.vOk) ?? false,
        downloaded: partial === null ? null : !partial,
        protected: bool(r.vProtected),
        attachments: num(r.vAttachments),
        preview: str(r.vPreview),
      });
    }
    return out;
  }

  async getMessage(
    id: number,
    html: boolean,
    headers: boolean,
    opts?: RunOptions
  ): Promise<MessageDetail> {
    return mapDetail(
      await this.run(S.GET_MESSAGE, [id, html ? '1' : '0', headers ? '1' : '0'], opts)
    );
  }

  async saveAttachments(id: number, dir: string, opts?: RunOptions): Promise<SavedAttachments> {
    const r = rec(await this.run(S.SAVE_ATTACHMENTS, [id, dir], opts), 'attachments');
    const names = list(r.vNames);
    const types = list(r.vTypes);
    const sizes = list(r.vSizes);
    const saved = list(r.vSaved);
    return {
      attachments: names.map((n, i) => ({
        index: i + 1,
        name: str(n) ?? '',
        contentType: str(types[i]) ?? '',
        size: num(sizes[i]),
        saved: bool(saved[i]) ?? false,
      })),
    };
  }

  async exportBatch(
    dir: string,
    ids: number[],
    eml: boolean,
    attachments: boolean,
    opts?: RunOptions
  ): Promise<ExportItem[]> {
    const v = await this.run(
      S.EXPORT_BATCH,
      [dir, ids.join(','), eml ? '1' : '0', attachments ? '1' : '0'],
      opts
    );
    return list(v).map((item): ExportItem => {
      const r = rec(item, 'export item');
      const id = num(r.vId) ?? 0;
      const status = str(r.vStatus);
      if (status === 'ok') {
        return {
          id,
          status: 'ok',
          detail: mapDetail(r.vDetail ?? null),
          emlSaved: bool(r.vEmlOk),
          attachmentsSaved: list(r.vAttSaved).map((b) => b === true),
        };
      }
      if (status === 'not_downloaded') return { id, status: 'not_downloaded' };
      if (status === 'protected')
        return { id, status: 'protected', detail: mapDetail(r.vDetail ?? null) };
      return { id, status: 'error', error: str(r.vError) ?? 'unknown error' };
    });
  }
}

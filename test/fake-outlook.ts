import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import type {
  ExportItem,
  IdRange,
  IdRequest,
  MessageDetail,
  Outlook,
  PageExtra,
  RangeResult,
  RangeRow,
  RawFolders,
} from '../src/outlook.ts';
import { buildTree, type FolderTree } from '../src/folders.ts';
import { OutlookError } from '../src/applescript/runner.ts';

/** Synthetic messages only; nothing here comes from a real mailbox. */
export interface FakeMessage {
  id: number;
  folderId: number;
  subject: string;
  fromName: string;
  fromAddress: string;
  received: Date;
  isRead: boolean;
  downloaded: boolean;
  body: string;
  attachments: { name: string; data: string }[];
  protected?: boolean;
}

export const RAW_FOLDERS: RawFolders = {
  folders: [
    {
      id: 1,
      name: 'someone@example.com',
      parentId: null,
      unread: 0,
      messages: 0,
      newestId: null,
      newestReceived: null,
    },
    {
      id: 2,
      name: 'Inbox',
      parentId: 1,
      unread: 0,
      messages: null,
      newestId: null,
      newestReceived: null,
    },
    {
      id: 3,
      name: 'Projects',
      parentId: 2,
      unread: 0,
      messages: null,
      newestId: null,
      newestReceived: null,
    },
    {
      id: 4,
      name: 'Sent Items',
      parentId: 1,
      unread: 0,
      messages: null,
      newestId: null,
      newestReceived: null,
    },
  ],
  roles: { inbox: 2, sent: 4 },
};

export function makeMessages(
  folderId: number,
  count: number,
  firstId: number,
  newest: Date,
  over: Partial<FakeMessage> = {}
): FakeMessage[] {
  return Array.from({ length: count }, (_, i) => ({
    id: firstId + i,
    folderId,
    subject: `Subject ${firstId + i}`,
    fromName: i % 2 ? 'Alex Example' : 'Café Owner',
    fromAddress: i % 2 ? 'alex@example.com' : 'owner@example.org',
    received: new Date(newest.getTime() - i * 3_600_000), // newest first, one per hour
    isRead: i % 3 !== 0,
    downloaded: true,
    body: `Body of ${firstId + i}`,
    attachments: [],
    ...over,
  }));
}

/** An in-memory stand-in for the Outlook class, recording calls. */
export class FakeOutlook {
  messages: FakeMessage[] = [];
  calls: { method: string; args: unknown[] }[] = [];
  /** Message ids whose .eml save "fails" (Outlook reports false and writes nothing). */
  failEml = new Set<number>();
  /** A batch containing this id throws, as a timed-out or crashed osascript would. */
  poisonId: number | null = null;

  folderMessages(folderId: number): FakeMessage[] {
    return this.messages
      .filter((m) => m.folderId === folderId)
      .sort((a, b) => b.received.getTime() - a.received.getTime());
  }

  tree(): FolderTree {
    const raw: RawFolders = {
      ...RAW_FOLDERS,
      folders: RAW_FOLDERS.folders.map((f) => ({
        ...f,
        messages: f.id === 1 ? 0 : this.folderMessages(f.id).length,
        unread: this.folderMessages(f.id).filter((m) => !m.isRead).length,
        newestId: this.folderMessages(f.id)[0]?.id ?? null,
        newestReceived: this.folderMessages(f.id)[0]?.received ?? null,
      })),
    };
    return buildTree(raw, 2);
  }

  async listRange(folderId: number, start: number, end: number): Promise<RangeResult> {
    this.calls.push({ method: 'listRange', args: [folderId, start, end] });
    const all = this.folderMessages(folderId);
    const rows: RangeRow[] =
      end < start
        ? []
        : all.slice(start - 1, end).map((m) => ({
            id: m.id,
            subject: m.subject,
            fromName: m.fromName,
            fromAddress: m.fromAddress,
            received: m.received,
            isRead: m.isRead,
            downloaded: m.downloaded,
          }));
    return {
      total: all.length,
      unread: all.filter((m) => !m.isRead).length,
      stable: true,
      rows,
    };
  }

  async listIds(reqs: IdRequest[]): Promise<Map<number, IdRange | null>> {
    this.calls.push({ method: 'listIds', args: [reqs] });
    const out = new Map<number, IdRange | null>();
    for (const r of reqs) {
      if (!RAW_FOLDERS.folders.some((f) => f.id === r.folderId)) {
        out.set(r.folderId, null);
        continue;
      }
      const all = this.folderMessages(r.folderId);
      const ids = r.end < r.start ? [] : all.slice(r.start - 1, r.end).map((m) => m.id);
      out.set(r.folderId, { total: all.length, stable: true, ids });
    }
    return out;
  }

  async downloadCount(folderId: number) {
    this.calls.push({ method: 'downloadCount', args: [folderId] });
    const all = this.folderMessages(folderId);
    return { total: all.length, notDownloaded: all.filter((m) => !m.downloaded).length };
  }

  async pageExtras(ids: number[], preview: boolean): Promise<Map<number, PageExtra>> {
    this.calls.push({ method: 'pageExtras', args: [ids, preview] });
    const out = new Map<number, PageExtra>();
    for (const id of ids) {
      const m = this.messages.find((x) => x.id === id);
      if (!m) continue;
      out.set(id, {
        id,
        ok: true,
        downloaded: m.downloaded,
        protected: false,
        attachments: m.attachments.length,
        preview: preview ? m.body.slice(0, 200) : null,
      });
    }
    return out;
  }

  detail(m: FakeMessage): MessageDetail {
    return {
      id: m.id,
      folderId: m.folderId,
      downloaded: m.downloaded,
      subject: m.subject,
      from: { name: m.fromName, address: m.fromAddress },
      to: [{ name: 'Me', address: 'someone@example.com' }],
      cc: [],
      bcc: [],
      sent: m.received.toISOString(),
      received: m.received.toISOString(),
      isRead: m.isRead,
      priority: 'normal',
      flag: 'none',
      categories: [],
      hasHtml: false,
      rightsProtected: false,
      encrypted: false,
      text: m.body,
      html: null,
      headers: null,
      attachments: m.attachments.map((a, i) => ({
        index: i + 1,
        name: a.name,
        contentType: 'application/octet-stream',
        size: a.data.length,
      })),
    };
  }

  /** Behaves like the EXPORT_BATCH script: files named only by numbers. */
  async exportBatch(
    dir: string,
    ids: number[],
    eml: boolean,
    attachments: boolean
  ): Promise<ExportItem[]> {
    this.calls.push({ method: 'exportBatch', args: [dir, ids, eml, attachments] });
    if (this.poisonId !== null && ids.includes(this.poisonId)) {
      throw new OutlookError('SCRIPT_ERROR', 'Outlook script error: simulated failure');
    }
    const out: ExportItem[] = [];
    for (const id of ids) {
      const m = this.messages.find((x) => x.id === id);
      if (!m) {
        out.push({ id, status: 'error', error: 'gone' });
        continue;
      }
      if (!m.downloaded) {
        out.push({ id, status: 'not_downloaded' });
        continue;
      }
      if (m.protected) {
        const detail = { ...this.detail(m), text: null, attachments: [], rightsProtected: true };
        out.push({ id, status: 'protected', detail });
        continue;
      }
      const emlOk = eml && !this.failEml.has(id);
      if (emlOk)
        await writeFile(join(dir, 'eml', `${id}.eml`), `Subject: ${m.subject}\r\n\r\n${m.body}`);
      const saved: boolean[] = [];
      if (attachments) {
        const attDir = join(dir, 'attachments', String(id));
        await mkdir(attDir, { recursive: true });
        for (const [i, a] of m.attachments.entries()) {
          await writeFile(join(attDir, String(i + 1)), a.data);
          saved.push(true);
        }
      }
      out.push({
        id,
        status: 'ok',
        detail: this.detail(m),
        emlSaved: emlOk,
        attachmentsSaved: saved,
      });
    }
    return out;
  }

  asOutlook(): Outlook {
    return this as unknown as Outlook;
  }
}

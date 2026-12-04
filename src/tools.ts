import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import type {
  CallToolResult,
  ServerNotification,
  ServerRequest,
} from '@modelcontextprotocol/sdk/types.js';
import type { RequestHandlerExtra } from '@modelcontextprotocol/sdk/shared/protocol.js';
import { z } from 'zod';
import { OutlookError } from './applescript/runner.ts';
import { ExportLocationError, type Config } from './config.ts';
import { FolderCache, subtree, type Folder } from './folders.ts';
import { Outlook } from './outlook.ts';
import { listMessages, type Progress } from './messages.ts';
import { SearchIndex } from './search.ts';
import { downloadStatus, exportFolder, saveMessageAttachments } from './export.ts';
import { htmlToText, parseDateInput, truncate } from './util.ts';

type Extra = RequestHandlerExtra<ServerRequest, ServerNotification>;

const READ_ONLY = {
  readOnlyHint: true,
  destructiveHint: false,
  idempotentHint: true,
  openWorldHint: false,
} as const;
/** Reads Outlook only, but writes copies to the local export folder. */
const LOCAL_WRITE = {
  readOnlyHint: false,
  destructiveHint: false,
  idempotentHint: true,
  openWorldHint: false,
} as const;

function json(value: unknown): CallToolResult {
  return { content: [{ type: 'text', text: JSON.stringify(value) }] };
}

function failure(err: unknown): CallToolResult {
  if (err instanceof OutlookError) {
    return {
      isError: true,
      content: [{ type: 'text', text: JSON.stringify({ error: err.code, message: err.message }) }],
    };
  }
  if (err instanceof ExportLocationError) {
    return {
      isError: true,
      content: [
        { type: 'text', text: JSON.stringify({ error: 'EXPORT_LOCATION', message: err.message }) },
      ],
    };
  }
  const message = err instanceof Error ? err.message : String(err);
  return {
    isError: true,
    content: [{ type: 'text', text: JSON.stringify({ error: 'ERROR', message }) }],
  };
}

function progressFor(extra: Extra): Progress {
  const token = extra._meta?.progressToken;
  let n = 0;
  return async (message: string) => {
    if (token === undefined) return;
    n++;
    await extra
      .sendNotification({
        method: 'notifications/progress',
        params: { progressToken: token, progress: n, message },
      })
      .catch(() => undefined);
  };
}

const dateInput = z
  .string()
  .refine((s) => {
    try {
      parseDateInput(s);
      return true;
    } catch {
      return false;
    }
  }, 'Use an ISO date such as 2026-11-01 or 2026-11-01T09:00:00+08:00')
  .optional();

const folderId = z.number().int().positive();

/** Searches over more folders than this use one bulk freshness check instead of one per folder. */
const FEW_FOLDERS = 8;
/** How stale those bulk fingerprints may be; new mail shows up in such searches within this time. */
const FINGERPRINT_MAX_AGE_MS = 60_000;
const messageId = z.number().int().positive();

export function registerTools(server: McpServer, config: Config): void {
  const account = config.account;
  const outlook = account ? new Outlook(account) : null;
  const folderCache = outlook ? new FolderCache(outlook) : null;
  const searchIndex = outlook ? new SearchIndex(outlook) : null;

  /** Runs a handler only when OUTLOOK_MCP_ACCOUNT is configured. */
  const guarded =
    <A>(
      fn: (
        args: A,
        extra: Extra,
        ctx: { outlook: Outlook; folders: FolderCache; search: SearchIndex }
      ) => Promise<unknown>
    ) =>
    async (args: A, extra: Extra): Promise<CallToolResult> => {
      if (!outlook || !folderCache || !searchIndex) {
        return failure(
          new Error(
            'OUTLOOK_MCP_ACCOUNT is not set (or is not an email address). Set it in your MCP client config to the Exchange account this server may read.'
          )
        );
      }
      try {
        return json(await fn(args, extra, { outlook, folders: folderCache, search: searchIndex }));
      } catch (err) {
        return failure(err);
      }
    };

  // ─── Account ──────────────────────────────────────────────────────────────
  server.registerTool(
    'outlook_list_accounts',
    {
      title: 'Show the Outlook account',
      description:
        'Shows the single Exchange account this server is limited to: connection state, whether Outlook is offline or set to download headers only, and message/folder totals. Other accounts, "On My Computer" folders and shared, delegated or public folders are never visible.',
      inputSchema: {},
      annotations: READ_ONLY,
    },
    guarded(async (_args: Record<string, never>, extra, { outlook, folders }) => {
      const info = await outlook.accountInfo({ signal: extra.signal });
      const tree = await folders.get(1, extra.signal, 15_000);
      const inbox = tree.roles.inbox !== undefined ? tree.byId.get(tree.roles.inbox) : undefined;
      return [
        {
          ...info,
          type: 'exchange',
          folders: tree.folders.length,
          messages: tree.folders.reduce((n, f) => n + (f.messages ?? 0), 0),
          inboxUnread: inbox?.unread ?? null,
        },
      ];
    })
  );

  // ─── Folders ──────────────────────────────────────────────────────────────
  server.registerTool(
    'outlook_list_folders',
    {
      title: 'List mail folders',
      description:
        'Lists every mail folder in the account with its id, full path, role (inbox, sent, …), message count and unread count. Use the ids with the other tools.',
      inputSchema: {
        include_empty: z.boolean().default(true).describe('Include folders that hold no messages'),
      },
      annotations: READ_ONLY,
    },
    guarded(async ({ include_empty }: { include_empty: boolean }, extra, { folders }) => {
      const tree = await folders.get(1, extra.signal, 15_000);
      const list = tree.folders
        .filter((f) => include_empty || (f.messages ?? 0) > 0)
        .map((f) => ({
          id: f.id,
          path: f.path,
          role: f.role,
          messages: f.messages,
          unread: f.unread,
        }));
      return { count: list.length, folders: list };
    })
  );

  // ─── List messages ────────────────────────────────────────────────────────
  server.registerTool(
    'outlook_list_messages',
    {
      title: 'List messages in a folder',
      description:
        'Lists messages in a folder, newest first, with paging (offset/limit). Optional filters: unread only, received since/until. "downloaded": false means Outlook has only synced the headers so far; such messages are not opened. Previews are optional because they read each body.',
      inputSchema: {
        folder_id: folderId
          .optional()
          .describe('Folder id from outlook_list_folders (default: Inbox)'),
        offset: z.number().int().min(0).default(0),
        limit: z.number().int().min(1).max(100).default(25),
        unread_only: z.boolean().default(false),
        since: dateInput.describe('Only messages received at or after this date/time'),
        until: dateInput.describe('Only messages received at or before this date/time'),
        include_preview: z
          .boolean()
          .default(false)
          .describe('Add the first 200 characters of each body'),
      },
      annotations: READ_ONLY,
    },
    guarded(
      async (
        a: {
          folder_id?: number;
          offset: number;
          limit: number;
          unread_only: boolean;
          since?: string;
          until?: string;
          include_preview: boolean;
        },
        extra,
        { outlook, folders }
      ) => {
        const { folder } = await folders.resolve(a.folder_id, extra.signal);
        return listMessages(outlook, {
          folder,
          offset: a.offset,
          limit: a.limit,
          unreadOnly: a.unread_only,
          since: a.since ? parseDateInput(a.since) : undefined,
          until: a.until ? parseDateInput(a.until, 'end') : undefined,
          preview: a.include_preview,
          signal: extra.signal,
          progress: progressFor(extra),
        });
      }
    )
  );

  // ─── Search ───────────────────────────────────────────────────────────────
  server.registerTool(
    'outlook_search_messages',
    {
      title: 'Search messages by subject and sender',
      description:
        'Finds messages whose subject or sender contains every word of `query` (case- and accent-insensitive; "quoted phrases" allowed), optionally limited by `from`, folder and date. Does not use Outlook\'s search: this server reads subjects/senders locally and matches them itself. The first search of a large folder takes roughly 1–2 s per 1,000 messages to read; later searches are near-instant. Use `since` to keep first searches fast. Bodies are not searched (export a folder for that).',
      inputSchema: {
        query: z.string().max(500).optional().describe('Words to find in subject or sender'),
        from: z
          .string()
          .max(200)
          .optional()
          .describe('Words that must appear in the sender name or address'),
        folder_id: folderId
          .optional()
          .describe('Search this folder (default: every folder in the account)'),
        include_subfolders: z.boolean().default(true),
        since: dateInput,
        until: dateInput,
        offset: z.number().int().min(0).default(0),
        limit: z.number().int().min(1).max(100).default(25),
      },
      annotations: READ_ONLY,
    },
    guarded(
      async (
        a: {
          query?: string;
          from?: string;
          folder_id?: number;
          include_subfolders: boolean;
          since?: string;
          until?: string;
          offset: number;
          limit: number;
        },
        extra,
        { folders, search }
      ) => {
        if (!a.query?.trim() && !a.from?.trim()) throw new Error('Give `query` and/or `from`.');
        const base =
          a.folder_id !== undefined
            ? await folders.resolve(a.folder_id, extra.signal)
            : { tree: await folders.get(0, extra.signal), folder: undefined };
        const ids = (
          base.folder ? subtree(base.tree, base.folder.id, a.include_subfolders) : base.tree.folders
        ).map((f) => f.id);
        // Across many folders, one bulk read of every folder's count and newest message (reused for
        // up to a minute) lets unchanged folders skip their own check for new mail, and lets a
        // `since` search skip folders with nothing that recent. A few folders are checked directly.
        const fresh = ids.length > FEW_FOLDERS;
        const tree = fresh ? await folders.get(2, extra.signal, FINGERPRINT_MAX_AGE_MS) : base.tree;
        const scope = ids
          .map((id) => tree.byId.get(id))
          .filter((f): f is Folder => f !== undefined && (!fresh || f.messages !== 0));
        return search.search({
          query: a.query,
          from: a.from,
          since: a.since ? parseDateInput(a.since) : undefined,
          until: a.until ? parseDateInput(a.until, 'end') : undefined,
          folders: scope,
          freshFingerprints: fresh,
          offset: a.offset,
          limit: a.limit,
          signal: extra.signal,
          progress: progressFor(extra),
        });
      }
    )
  );

  // ─── Read message ─────────────────────────────────────────────────────────
  server.registerTool(
    'outlook_read_message',
    {
      title: 'Read a message',
      description:
        'Reads one message: sender, To/CC/BCC, dates, flags, categories, attachment list and the body as plain text (converted from HTML when there is no plain-text part). If Outlook has not finished downloading it, only the headers are returned and nothing is fetched early.',
      inputSchema: {
        message_id: messageId,
        include_html: z.boolean().default(false).describe('Also return the raw HTML body'),
        include_headers: z
          .boolean()
          .default(false)
          .describe('Also return the raw internet headers'),
        max_body_chars: z.number().int().min(100).max(1_000_000).default(20_000),
      },
      annotations: READ_ONLY,
    },
    guarded(
      async (
        a: {
          message_id: number;
          include_html: boolean;
          include_headers: boolean;
          max_body_chars: number;
        },
        extra,
        { outlook }
      ) => {
        const d = await outlook.getMessage(a.message_id, a.include_html, a.include_headers, {
          signal: extra.signal,
          timeoutMs: 300_000,
        });
        const plain = d.text && d.text.trim() ? d.text : null;
        const fromHtml = !plain && d.html ? htmlToText(d.html) : null;
        const body = plain ?? fromHtml;
        const t = body !== null ? truncate(body, a.max_body_chars) : null;
        const { text: _text, html, headers, ...rest } = d;
        const notes: string[] = [];
        if (d.rightsProtected || d.encrypted)
          notes.push(
            'This message is rights-protected or S/MIME-encrypted, so its body and attachments are not read here (that could make Outlook contact a rights server or ask for keys). Open it in Outlook instead.'
          );
        if (!d.downloaded)
          notes.push(
            'Outlook has not finished downloading this message; only headers are available until its sync completes.'
          );
        return {
          ...rest,
          bodySource: plain ? 'plain' : fromHtml !== null ? 'html' : 'none',
          body: t?.text ?? null,
          bodyTruncated: t?.truncated ?? false,
          bodyLength: body?.length ?? 0,
          ...(a.include_html ? { html } : {}),
          ...(a.include_headers ? { headers } : {}),
          ...(notes.length ? { note: notes.join(' ') } : {}),
        };
      }
    )
  );

  // ─── Save attachments ─────────────────────────────────────────────────────
  server.registerTool(
    'outlook_save_attachments',
    {
      title: "Save a message's attachments",
      description:
        'Copies every attachment of one fully downloaded message into <export folder>/attachments/<message id>/ (owner-only permissions) and returns the file paths, so they can be opened locally. Does not change anything in Outlook.',
      inputSchema: { message_id: messageId },
      annotations: LOCAL_WRITE,
    },
    guarded(async (a: { message_id: number }, extra, { outlook }) =>
      saveMessageAttachments(outlook, config.exportRoot, a.message_id, extra.signal)
    )
  );

  // ─── Download status ──────────────────────────────────────────────────────
  server.registerTool(
    'outlook_download_status',
    {
      title: 'Check what Outlook has downloaded',
      description:
        "Reports how many messages Outlook already holds and how many it has only synced as headers so far, for the whole account or one folder (and its subfolders). Read-only: it never asks Outlook to download anything; Outlook's own sync fills the gaps. Large folders take a while (about 1 s per 1,000 messages).",
      inputSchema: {
        folder_id: folderId.optional().describe('Check this folder (default: the whole account)'),
        include_subfolders: z.boolean().default(true),
      },
      annotations: READ_ONLY,
    },
    guarded(
      async (
        a: { folder_id?: number; include_subfolders: boolean },
        extra,
        { outlook, folders }
      ) => {
        const info = await outlook.accountInfo({ signal: extra.signal });
        const tree = await folders.get(1, extra.signal, 60_000);
        const scope =
          a.folder_id !== undefined
            ? subtree(
                tree,
                (await folders.resolve(a.folder_id, extra.signal)).folder.id,
                a.include_subfolders
              )
            : tree.folders;
        const s = await downloadStatus(outlook, scope, extra.signal, progressFor(extra));
        const warnings: string[] = [];
        if (info.workingOffline)
          warnings.push('Outlook is set to Work Offline, so it is not syncing.');
        if (info.headersOnlyMode)
          warnings.push(
            'Outlook is set to download headers only for this account, so bodies will not arrive on their own.'
          );
        if (info.connected === false) warnings.push('The Exchange account is not connected.');
        return {
          complete: s.notDownloaded === 0,
          messages: s.messages,
          notDownloaded: s.notDownloaded,
          warnings,
          folders: s.folders.filter((f) => f.notDownloaded > 0).slice(0, 50),
          foldersComplete: s.folders.filter((f) => f.notDownloaded === 0).length,
          note: 'Counts cover what Outlook already holds locally. Whether it has fetched every message that exists on the server is shown in Outlook’s status bar.',
        };
      }
    )
  );

  // ─── Export ───────────────────────────────────────────────────────────────
  server.registerTool(
    'outlook_export_folder',
    {
      title: 'Export a folder to local files',
      description:
        'Exports a folder (optionally with subfolders and a date range) to the local export folder: messages.jsonl (one JSON object per message: headers, recipients, plain-text body, attachment list), eml/<id>.eml (complete original message) and attachments/<id>/<n>-<name>. It first checks every selected message is fully downloaded; if any is not, it writes nothing and reports what is pending. Resumable: run it again to continue a large export or pick up new mail. Rights-protected or S/MIME-encrypted messages are recorded with headers only. Never changes anything in Outlook.',
      inputSchema: {
        folder_id: folderId.describe('Folder id from outlook_list_folders'),
        include_subfolders: z.boolean().default(false),
        since: dateInput,
        until: dateInput,
        include_eml: z.boolean().default(true),
        include_attachments: z.boolean().default(true),
        max_messages: z
          .number()
          .int()
          .min(1)
          .max(20_000)
          .default(500)
          .describe('Most messages to export in this call; call again to continue'),
      },
      annotations: LOCAL_WRITE,
    },
    guarded(
      async (
        a: {
          folder_id: number;
          include_subfolders: boolean;
          since?: string;
          until?: string;
          include_eml: boolean;
          include_attachments: boolean;
          max_messages: number;
        },
        extra,
        { outlook, folders }
      ) => {
        const { tree, folder } = await folders.resolve(a.folder_id, extra.signal);
        return exportFolder(outlook, {
          tree,
          folder,
          includeSubfolders: a.include_subfolders,
          since: a.since ? parseDateInput(a.since) : undefined,
          until: a.until ? parseDateInput(a.until, 'end') : undefined,
          includeEml: a.include_eml,
          includeAttachments: a.include_attachments,
          maxMessages: a.max_messages,
          exportRootSetting: config.exportRoot,
          signal: extra.signal,
          progress: progressFor(extra),
        });
      }
    )
  );
}

# outlook-mcp (read-only)

An [MCP](https://modelcontextprotocol.io) server that gives AI agents **read-only** access to **one
Exchange mailbox in Legacy Outlook for Mac**, entirely on your Mac, through AppleScript.

This is a hardened fork of [prixite/outlook-mcp](https://github.com/prixite/outlook-mcp). Everything
that could send, reply, forward, delete, move, flag or mark mail is gone. Calendar tools are gone too.
What is left reads what Outlook already holds locally. Two tools can write **copies** of mail to a
private folder on your disk.

## What it guarantees

- **Nothing changes in Outlook.** Every AppleScript is fixed text in
  [`src/applescript/scripts.ts`](src/applescript/scripts.ts). A static guard
  ([`guard.ts`](src/applescript/guard.ts)) checks each script before every run. The guard rejects:
  - commands that change data or settings;
  - property writes;
  - any app other than Outlook;
  - `do shell script`, AppleScriptObjC and raw Apple Event codes.

  Tests also compile every script against Outlook's dictionary, to prove each variable stays a
  plain variable. Reading a message does not mark it read.

- **Nothing contacts Exchange or any server.** The server never triggers sync, autodiscover, name
  resolution, free/busy or downloads. It reads only what Outlook's own sync has already stored:
  - messages Outlook holds only as headers so far are reported as `"downloaded": false` and left alone;
  - rights-protected (IRM) and S/MIME-encrypted messages are never opened, because that could
    contact a rights server or prompt for keys.
- **One mailbox only.** Every script checks that a folder or message belongs to the configured
  Exchange account, by account class, id and address, and sits under that account's own mailbox
  root. These are all invisible:
  - "On My Computer" folders and other accounts;
  - shared, delegated and public folders that Outlook shows inside the account.
- **Outlook is never launched.** If Outlook isn't running, tools return `NOT_RUNNING`.
- **Tool input never becomes code.** Values reach AppleScript only as `argv`. File names from mail
  are sanitised before touching a path.
- **Exports stay private and local.** Export folders are created owner-only (0700, files 0600). The
  server refuses to export into:
  - cloud-synced folders (iCloud Desktop & Documents, OneDrive, Dropbox, Google Drive, …);
  - `~/Library`;
  - network volumes;
  - any git or other version-controlled working tree, or common source folders (`~/Developer`, …).

## Requirements

- macOS with **Legacy Outlook**. New Outlook for Mac has no AppleScript support. In Outlook, turn
  off "New Outlook".
- An Exchange account in Outlook.
- Node.js ≥ 24 (runs TypeScript natively) and pnpm.
- The first call triggers macOS's **Automation** prompt, which lets your MCP client control
  "Microsoft Outlook". Allow it. It is listed later under System Settings → Privacy & Security →
  Automation.

## Install

```bash
pnpm install
pnpm run build
```

## Configure

| Variable                 | Required | Meaning                                                                  |
| ------------------------ | -------- | ------------------------------------------------------------------------ |
| `OUTLOOK_MCP_ACCOUNT`    | yes      | Email address of the Exchange account this server may read               |
| `OUTLOOK_MCP_EXPORT_DIR` | no       | Where exports and saved attachments go (default `~/outlook-mcp-exports`) |

Keep your address in your local MCP client config only. It never needs to go into this repository.

Claude Code:

```bash
claude mcp add outlook --env OUTLOOK_MCP_ACCOUNT=you@example.com -- node /absolute/path/to/outlook-mcp/dist/index.js
```

Claude Desktop (`claude_desktop_config.json`):

```json
{
  "mcpServers": {
    "outlook": {
      "command": "node",
      "args": ["/absolute/path/to/outlook-mcp/dist/index.js"],
      "env": { "OUTLOOK_MCP_ACCOUNT": "you@example.com" }
    }
  }
}
```

## Tools

| Tool                       | What it does                                                                                                                       | Writes       |
| -------------------------- | ---------------------------------------------------------------------------------------------------------------------------------- | ------------ |
| `outlook_list_accounts`    | The configured account: connected, offline/headers-only settings, folder and message totals                                        | —            |
| `outlook_list_folders`     | Every folder with id, path, role (inbox, sent, …), message and unread counts                                                       | —            |
| `outlook_list_messages`    | A folder's messages, newest first, with paging; optional unread-only, `since`/`until`, previews                                    | —            |
| `outlook_search_messages`  | Words in subject or sender (case/accent-insensitive, `"quoted phrases"`), plus `from`, folder and date filters                     | —            |
| `outlook_read_message`     | One message: recipients, dates, flags, categories, attachment list, body as plain text (HTML converted), optional HTML and headers | —            |
| `outlook_download_status`  | How many messages Outlook holds per folder and how many are still headers only                                                     | —            |
| `outlook_save_attachments` | Copies one message's attachments to `<export dir>/attachments/<id>/`                                                               | local copies |
| `outlook_export_folder`    | Exports a folder (optionally with subfolders and dates) to `.eml`, attachments and `messages.jsonl`                                | local copies |

Dates are ISO 8601 with your Mac's UTC offset. A date alone in `since` means the start of that day,
and in `until` the end of that day.

### Search

`outlook_search_messages` never uses Outlook's search. The server reads subjects and senders in bulk
and matches them in memory:

- **First search:** a large folder takes a while to index. Using `since` keeps this short: folders
  with no mail that recent are skipped without being read.
- **Later searches:** near-instant.
- **New mail:** the index tops up as mail arrives. In searches across many folders, new mail
  shows up within about a minute.
- **Deleted, moved or older mail:** found by comparing message ids, so only the messages that
  changed are read again.
- **Every 15 minutes:** the index is also checked id by id, in one Outlook call for all folders.
  This catches the rare change that leaves a folder's message count and newest message the same.

Message bodies are not searched. Export a folder and search the files for that.

### Export

`outlook_export_folder` first checks that every selected message is fully downloaded. If any is not,
it writes nothing and reports what is pending, and Outlook's normal sync fills the gap. When
everything is ready, it writes:

```
~/outlook-mcp-exports/<Folder - Path> (<folder id>)/
  messages.jsonl        one JSON object per message: headers, recipients, plain-text body, attachment list
  eml/<id>.eml          the complete original message
  attachments/<id>/<n>-<name>
  export-info.json      what was exported and when (no addresses)
```

Large folders export in calls of `max_messages` (default 500); call again to continue. A message is
added to `messages.jsonl` only after all its files are saved. The file is also the progress record:
reruns skip what is done, retry what failed, and pick up new mail. Rights-protected or encrypted
messages are recorded with headers only. Expect about 0.5 s per message while Outlook is busy syncing.

### Speed

Measured on a ~70,000-message mailbox while Outlook was still syncing:

| Operation                                                     | Time    |
| ------------------------------------------------------------- | ------- |
| Read a message                                                | 0.6 s   |
| List a page of 25 (with previews)                             | 3–5 s   |
| Search one folder                                             | 0.5 s   |
| First search of the whole account, last 14 days (173 folders) | ~70 s   |
| Repeat searches                                               | instant |
| Id check of the whole account's index (every 15 minutes)      | ~7 s    |

## Limitations

- **Download status:** it shows what Outlook holds locally. Whether Outlook has fetched everything
  on the server is shown only in Outlook's status bar.
- **Search freshness:** the search index lives in memory and is rebuilt after a restart. A change
  that leaves a folder's message count and newest message the same can take up to 15 minutes to
  show in search.
- **Shared mail:** shared mailboxes, delegated folders and public folders cannot be read.
- **Legacy Outlook:** Microsoft is phasing it out. This server stops working once it is gone.

## Development

```bash
pnpm run check      # format check, lint, type-check, tests, build
pnpm test           # node --test; Outlook is replaced by an in-memory fake
pnpm run dev        # run from source
```

Tests never touch real mail. The only test that touches Outlook compiles the scripts without
running them, and it is skipped when Outlook isn't installed.

Ideas such as stdin `osascript`, direct id lookups, range reads and HTML-to-text came partly from
[hasan-imam/mcp-outlook-applescript](https://github.com/hasan-imam/mcp-outlook-applescript).

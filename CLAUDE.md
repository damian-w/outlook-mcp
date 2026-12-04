# CLAUDE.md

Guidance for Claude Code (claude.ai/code) in this repository.

## Commands

This machine uses pnpm (no npm). Node ≥ 24 runs the TypeScript sources directly.

```bash
pnpm run check   # format:check, lint, typecheck, test, build — run before committing
pnpm test        # node --test "test/**/*.test.ts" (in-memory fake Outlook; no real mail)
pnpm run build   # tsc → dist/
pnpm run dev     # node src/index.ts
```

## What this is

A **read-only** MCP server for one Exchange mailbox in **Legacy Outlook for Mac**, over AppleScript.
The fork is public: never put a real email address, real mail, or exports in the repo, tests or
commits. Use `example.com` addresses in fixtures.

## Architecture

- `src/index.ts` — entry: startup guard self-check, MCP server, stdio transport.
- `src/tools.ts` — the 8 tools (zod schemas, annotations, progress, error mapping).
- `src/applescript/scripts.ts` — every AppleScript (fixed text; user input only via `argv`).
- `src/applescript/guard.ts` — static read-only guard, run before every script execution.
- `src/applescript/runner.ts` — `osascript -s s -` with the script on stdin, one at a time,
  timeouts, abort, output cap, error classification.
- `src/applescript/value-parser.ts` — parses AppleScript's `-s s` output (lists, records, strings).
- `src/outlook.ts` — typed wrapper over the scripts. `src/folders.ts` — folder tree and cache.
- `src/messages.ts` — listing. `src/search.ts` — in-memory subject/sender index (never Outlook search).
- `src/export.ts` — download status, attachment saving, gated resumable folder export.
- `src/config.ts` — env config and export-location rules (owner-only, no cloud or repo folders).

## Rules for AppleScript changes

- Every variable, loop variable, script object and property is `vName` (the guard enforces this).
  Avoid v-names that equal a dictionary term ignoring case (`vIew` is `view`).
- No `whose` filters and no Outlook search: bulk-read properties (`subject of messages A thru B of f`)
  and filter in TypeScript.
- Never read content of partially downloaded, rights-protected or S/MIME messages.
- Check folders and messages with `checkFolder` / `checkMessage`: same account, and under the
  mailbox root (the Inbox's parent), so shared, delegated and public folders stay out.
- `save` only as `save vX in (POSIX file vPath)`, into directories TypeScript created.
- Run `pnpm test`; the osacompile test also checks every vName stays a plain variable.

#!/usr/bin/env node
import { readFileSync } from 'node:fs';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { ALL_SCRIPTS } from './applescript/scripts.ts';
import { assertReadOnly } from './applescript/guard.ts';
import { loadConfig } from './config.ts';
import { registerTools } from './tools.ts';

const pkg = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8')) as {
  version: string;
};

const INSTRUCTIONS = `Read-only access to one Exchange mailbox in Legacy Outlook for Mac, on this Mac only.
- Nothing here can send, reply, forward, delete, move, flag or mark messages, and nothing contacts Exchange directly: Outlook syncs on its own.
- Start with outlook_list_folders to get folder ids. Messages are listed newest first.
- "downloaded": false means Outlook has only synced the headers so far; the body and attachments arrive through Outlook's own sync.
- outlook_search_messages matches subject and sender only. For body text, export the folder and search the files.
- outlook_export_folder and outlook_save_attachments write copies to a local, owner-only folder and return the paths.`;

async function main(): Promise<void> {
  // Fail fast if any script ever stops passing the read-only guard.
  for (const [name, script] of Object.entries(ALL_SCRIPTS)) {
    try {
      assertReadOnly(script);
    } catch (e) {
      throw new Error(
        `Built-in script ${name} failed the read-only check: ${(e as Error).message}`
      );
    }
  }

  const config = loadConfig();
  const server = new McpServer(
    { name: 'outlook-mcp', version: pkg.version },
    { instructions: INSTRUCTIONS }
  );
  registerTools(server, config);
  await server.connect(new StdioServerTransport());
  process.stderr.write(
    `outlook-mcp ${pkg.version} running (read-only${config.account ? '' : '; OUTLOOK_MCP_ACCOUNT not set'})\n`
  );
}

main().catch((err) => {
  process.stderr.write(`Fatal error: ${err instanceof Error ? err.message : String(err)}\n`);
  process.exit(1);
});

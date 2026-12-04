import { spawn } from 'node:child_process';
import { assertReadOnly } from './guard.ts';
import { parseASValue, type ASValue } from './value-parser.ts';

/** Machine-readable error codes surfaced to tools. */
export type OutlookErrorCode =
  | 'NOT_RUNNING'
  | 'ACCOUNT_NOT_FOUND'
  | 'FOLDER_NOT_FOUND'
  | 'MESSAGE_NOT_FOUND'
  | 'NOT_DOWNLOADED'
  | 'PROTECTED'
  | 'PERMISSION_DENIED'
  | 'TIMEOUT'
  | 'CANCELLED'
  | 'OUTPUT_TOO_LARGE'
  | 'SCRIPT_ERROR';

export class OutlookError extends Error {
  readonly code: OutlookErrorCode;
  constructor(code: OutlookErrorCode, message: string) {
    super(message);
    this.name = 'OutlookError';
    this.code = code;
  }
}

const FRIENDLY: Partial<Record<OutlookErrorCode, string>> = {
  NOT_RUNNING:
    'Microsoft Outlook is not running. Open Outlook (Legacy Outlook) and try again; this server never launches it.',
  ACCOUNT_NOT_FOUND:
    'The configured Exchange account was not found in Outlook. Check OUTLOOK_MCP_ACCOUNT, and that Legacy Outlook (not New Outlook) is active.',
  FOLDER_NOT_FOUND: 'Folder not found in the configured account.',
  MESSAGE_NOT_FOUND: 'Message not found in the configured account.',
  NOT_DOWNLOADED:
    'Outlook has not finished downloading this message yet. It will arrive through Outlook’s normal sync; try again later.',
  PROTECTED:
    'This message is rights-protected (IRM) or S/MIME-encrypted. Its content is not read here, because that can make Outlook contact a rights server or ask for keys; open it in Outlook instead.',
  PERMISSION_DENIED:
    'macOS has not allowed this app to control Microsoft Outlook. Allow it in System Settings → Privacy & Security → Automation.',
  TIMEOUT: 'Outlook took too long to respond.',
  CANCELLED: 'The request was cancelled.',
  OUTPUT_TOO_LARGE: 'Outlook returned more data than this server accepts in one call.',
};

/** Largest osascript output accepted; batches are sized to stay far below this. */
const MAX_OUTPUT_BYTES = 128 * 1024 * 1024;

export interface RunOptions {
  /** Kill osascript after this many milliseconds. */
  timeoutMs?: number;
  signal?: AbortSignal;
}

// One osascript at a time: Outlook handles Apple Events serially anyway, and queuing keeps a long
// export batch from starving short calls (each batch is its own queue entry).
let queue: Promise<unknown> = Promise.resolve();

/**
 * Runs a fixed, guard-checked AppleScript with `args` as `argv` and returns the parsed result.
 * The script is sent on stdin to `osascript -s s -`; no shell and no temp files are involved.
 */
export function runAppleScript(
  script: string,
  args: readonly string[],
  opts: RunOptions = {}
): Promise<ASValue> {
  assertReadOnly(script);
  const run = queue.then(
    () => execute(script, args, opts),
    () => execute(script, args, opts)
  );
  queue = run.catch(() => undefined);
  return run;
}

function execute(script: string, args: readonly string[], opts: RunOptions): Promise<ASValue> {
  const timeoutMs = opts.timeoutMs ?? 120_000;
  return new Promise<ASValue>((resolve, reject) => {
    if (opts.signal?.aborted) {
      reject(new OutlookError('CANCELLED', FRIENDLY.CANCELLED!));
      return;
    }
    const child = spawn('osascript', ['-s', 's', '-', ...args], {
      stdio: ['pipe', 'pipe', 'pipe'],
    });
    const out: Buffer[] = [];
    const err: Buffer[] = [];
    let outBytes = 0;
    let failure: OutlookError | undefined;

    const kill = (e: OutlookError) => {
      failure ??= e;
      child.kill('SIGKILL');
    };
    const timer = setTimeout(
      () =>
        kill(new OutlookError('TIMEOUT', `${FRIENDLY.TIMEOUT} (${Math.round(timeoutMs / 1000)}s)`)),
      timeoutMs
    );
    const onAbort = () => kill(new OutlookError('CANCELLED', FRIENDLY.CANCELLED!));
    opts.signal?.addEventListener('abort', onAbort, { once: true });

    child.stdout.on('data', (b: Buffer) => {
      outBytes += b.length;
      if (outBytes > MAX_OUTPUT_BYTES)
        kill(new OutlookError('OUTPUT_TOO_LARGE', FRIENDLY.OUTPUT_TOO_LARGE!));
      else out.push(b);
    });
    child.stderr.on('data', (b: Buffer) => err.push(b));
    child.on('error', (e) =>
      kill(new OutlookError('SCRIPT_ERROR', `Could not start osascript: ${e.message}`))
    );
    child.on('close', (code) => {
      clearTimeout(timer);
      opts.signal?.removeEventListener('abort', onAbort);
      if (failure) return reject(failure);
      const stderr = Buffer.concat(err).toString('utf8').trim();
      if (code !== 0) return reject(classifyError(stderr));
      try {
        resolve(parseASValue(Buffer.concat(out).toString('utf8').trim()));
      } catch (e) {
        reject(
          new OutlookError(
            'SCRIPT_ERROR',
            `Could not parse Outlook output: ${(e as Error).message}`
          )
        );
      }
    });
    child.stdin.on('error', () => undefined);
    child.stdin.end(script, 'utf8');
  });
}

export function classifyError(stderr: string): OutlookError {
  const own = /OUTLOOK_MCP:([A-Z_]+)/.exec(stderr);
  if (own && own[1]! in FRIENDLY) {
    const code = own[1] as OutlookErrorCode;
    return new OutlookError(code, FRIENDLY[code]!);
  }
  const num = /\((-?\d+)\)\s*$/.exec(stderr)?.[1];
  switch (num) {
    case '-1743':
      return new OutlookError('PERMISSION_DENIED', FRIENDLY.PERMISSION_DENIED!);
    case '-1712':
      return new OutlookError('TIMEOUT', FRIENDLY.TIMEOUT!);
    case '-600':
    case '-609':
      return new OutlookError('NOT_RUNNING', FRIENDLY.NOT_RUNNING!);
  }
  // Keep only the error text; drop the script position prefix osascript adds.
  // Drop the script position prefix osascript adds, and anything that looks like an address.
  const msg = stderr
    .replace(/^.*?:\d+:\d+: (?:execution|script) error: /s, '')
    .replace(/[^\s"'<>()]+@[^\s"'<>()]+/g, '<address>')
    .slice(0, 500);
  return new OutlookError('SCRIPT_ERROR', `Outlook script error: ${msg || 'unknown error'}`);
}

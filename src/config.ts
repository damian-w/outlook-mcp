import { realpathSync } from 'node:fs';
import { mkdir, chmod, lstat, realpath, stat } from 'node:fs/promises';
import { homedir, tmpdir } from 'node:os';
import { dirname, isAbsolute, join, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

export interface Config {
  /** Email address of the single Exchange account this server may read. */
  account: string | null;
  /** Where exports and saved attachments go (validated lazily, on first write). */
  exportRoot: string;
}

const EMAIL = /^[^\s@"'\\]+@[^\s@"'\\]+\.[^\s@"'\\]+$/;

export function loadConfig(env: NodeJS.ProcessEnv = process.env): Config {
  const raw = env.OUTLOOK_MCP_ACCOUNT?.trim() ?? '';
  const account = EMAIL.test(raw) ? raw : null;
  const exportRoot = expandHome(env.OUTLOOK_MCP_EXPORT_DIR?.trim() || '~/outlook-mcp-exports');
  return { account, exportRoot };
}

export function expandHome(p: string): string {
  if (p === '~') return homedir();
  if (p.startsWith('~/')) return join(homedir(), p.slice(2));
  return p;
}

/** The repository / install directory, so exports can never land inside it (and get committed). */
const PROJECT_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '..');

/**
 * Locations an export must never go: folders that sync to the cloud (iCloud Desktop & Documents,
 * iCloud Drive, OneDrive/Dropbox/Google Drive via File Provider), app containers, common source-code
 * folders, and this project. (Any git working tree is refused separately, in ensureExportRoot.)
 */
export function forbiddenExportLocations(home = homedir()): string[] {
  const inHome = [
    'Desktop',
    'Documents',
    'Library',
    'Dropbox',
    'OneDrive',
    'Google Drive',
    'iCloud Drive',
    'Box',
    'Sync',
    'Nextcloud',
    'ownCloud',
    'MEGA',
    'pCloud Drive',
    'Creative Cloud Files',
    'Developer',
    'Developing',
    'Development',
    'dev',
    'Projects',
    'repos',
    'src',
    'code',
    'git',
    'work',
    'workspace',
  ];
  return [...inHome.map((d) => join(home, d)), PROJECT_DIR];
}

/** The temp folder as given and as resolved (/var → /private/var on macOS), plus /tmp. */
const TEMP_ROOTS = [...new Set([tmpdir(), safeRealpath(tmpdir()), '/tmp', '/private/tmp'])];

function safeRealpath(p: string): string {
  try {
    return realpathSync(p);
  } catch {
    return p;
  }
}

function isInside(child: string, parent: string): boolean {
  return child === parent || child.startsWith(parent.endsWith(sep) ? parent : parent + sep);
}

export class ExportLocationError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ExportLocationError';
  }
}

/** Checks a resolved path against the allow/deny rules (pure; used by tests and ensureExportRoot). */
export function checkExportPath(resolvedPath: string, home = homedir()): void {
  if (!isAbsolute(resolvedPath))
    throw new ExportLocationError('Export directory must be an absolute path.');
  const lower = resolvedPath.toLowerCase();
  for (const bad of forbiddenExportLocations(home)) {
    if (isInside(lower, bad.toLowerCase())) {
      throw new ExportLocationError(
        `Export directory ${resolvedPath} is inside ${bad}, which may sync to the cloud or is otherwise not allowed. Set OUTLOOK_MCP_EXPORT_DIR to a local folder such as ~/outlook-mcp-exports.`
      );
    }
  }
  if (
    /\/(onedrive|dropbox|google ?drive|icloud|box sync|cloudstorage|mobile documents|nextcloud|owncloud|mega|pcloud|sync\.com|creative cloud files|seafile|tresorit|syncthing)[^/]*\//i.test(
      lower + '/'
    )
  ) {
    throw new ExportLocationError(
      `Export directory ${resolvedPath} looks like a cloud-synced folder.`
    );
  }
  // Only the local home folder or a temp folder: /Volumes also holds network and cloud mounts.
  const allowedRoots = [home, ...TEMP_ROOTS];
  if (!allowedRoots.some((r) => isInside(resolvedPath, r))) {
    throw new ExportLocationError(
      `Export directory ${resolvedPath} must be inside your home folder (or a temporary folder).`
    );
  }
}

const VCS_MARKERS = ['.git', '.hg', '.svn', '.jj', '.bzr'];

/** Returns the enclosing version-controlled working tree (git, Mercurial, Subversion, …), if any. */
export async function findGitRoot(path: string): Promise<string | null> {
  let dir = path;
  for (;;) {
    for (const marker of VCS_MARKERS) {
      try {
        await lstat(join(dir, marker));
        return dir;
      } catch {
        // not here
      }
    }
    const parent = dirname(dir);
    if (parent === dir) return null;
    dir = parent;
  }
}

async function refuseGitTree(path: string): Promise<void> {
  const repo = await findGitRoot(path);
  if (repo) {
    throw new ExportLocationError(
      `Export directory ${path} is inside the version-controlled folder ${repo}; exported mail must never be committable. Set OUTLOOK_MCP_EXPORT_DIR to a folder outside any repository, such as ~/outlook-mcp-exports.`
    );
  }
}

/**
 * Creates (if needed) and validates the export root: owner-only permissions (0700), owned by the
 * current user, outside any git working tree, not a symlink into a forbidden place. Returns the real path.
 */
export async function ensureExportRoot(root: string): Promise<string> {
  const abs = resolve(expandHome(root));
  checkExportPath(abs);
  await refuseGitTree(abs);
  await mkdir(abs, { recursive: true, mode: 0o700 });
  const real = await realpath(abs);
  checkExportPath(real);
  await refuseGitTree(real);
  const st = await stat(real);
  if (!st.isDirectory()) throw new ExportLocationError(`${real} is not a directory.`);
  if (typeof process.getuid === 'function' && st.uid !== process.getuid()) {
    throw new ExportLocationError(`${real} is not owned by the current user.`);
  }
  if ((st.mode & 0o777) !== 0o700) await chmod(real, 0o700);
  return real;
}

/** mkdir -p with owner-only permissions. */
export async function mkdirPrivate(path: string): Promise<void> {
  await mkdir(path, { recursive: true, mode: 0o700 });
}

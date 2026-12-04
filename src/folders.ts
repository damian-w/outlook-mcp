import type { FolderDetail, FolderRole, Outlook, RawFolders } from './outlook.ts';
import { OutlookError } from './applescript/runner.ts';

export interface Folder {
  id: number;
  name: string;
  /** "Inbox/Projects/2026"; the account's root folder is left out of paths. */
  path: string;
  parentId: number | null;
  depth: number;
  role: FolderRole | 'root' | null;
  unread: number;
  messages: number | null;
  newestId: number | null;
  newestReceived: Date | null;
}

export interface FolderTree {
  folders: Folder[];
  byId: Map<number, Folder>;
  roles: Partial<Record<FolderRole, number>>;
  /** What was read: 0 structure, 1 + counts, 2 + newest ids. */
  detail: FolderDetail;
}

/** Builds paths and depths from the flat folder list Outlook returns. */
export function buildTree(raw: RawFolders, detail: FolderDetail = 1): FolderTree {
  const rawById = new Map(raw.folders.map((f) => [f.id, f]));

  // The mailbox root is the parent of the Inbox. Its name can be the account address, so it is never
  // used in paths.
  const inboxId = raw.roles.inbox;
  const rootId = inboxId !== undefined ? (rawById.get(inboxId)?.parentId ?? null) : null;

  // Only the root and folders below it are the account's own mailbox. Shared, delegated and public
  // folders that Outlook lists under the account hang elsewhere; the script already leaves them
  // out, and this keeps them out even if it did not.
  const inside = new Map<number, boolean>();
  const isInside = (id: number): boolean => {
    const chain: number[] = [];
    let found = false;
    for (let cur: number | null = id; cur !== null;) {
      const known = inside.get(cur);
      if (known !== undefined) {
        found = known;
        break;
      }
      if (cur === rootId) {
        found = true;
        break;
      }
      if (chain.includes(cur)) break; // a cycle: not under the root
      chain.push(cur);
      cur = rawById.get(cur)?.parentId ?? null;
    }
    for (const c of chain) inside.set(c, found);
    return found;
  };
  const own = rootId === null ? [] : raw.folders.filter((f) => isInside(f.id));

  const roles: Partial<Record<FolderRole, number>> = {};
  const roleById = new Map<number, FolderRole>();
  for (const [role, id] of Object.entries(raw.roles) as [FolderRole, number][]) {
    if (rootId !== null && isInside(id)) {
      roles[role] = id;
      roleById.set(id, role);
    }
  }

  const byId = new Map<number, Folder>();
  const resolve = (id: number, seen: Set<number>): Folder | undefined => {
    const cached = byId.get(id);
    if (cached) return cached;
    const f = rawById.get(id);
    if (!f || seen.has(id)) return undefined;
    seen.add(id);
    const isRoot = id === rootId;
    const parent =
      !isRoot && f.parentId !== null && rawById.has(f.parentId)
        ? resolve(f.parentId, seen)
        : undefined;
    // The mailbox root is usually named after the account address; never let an address into a
    // path (paths become export folder names), even if the Inbox could not be identified.
    const name = isRoot ? '(mailbox root)' : f.name.includes('@') && !parent ? '(mailbox)' : f.name;
    const parentPath = parent && parent.role !== 'root' ? parent.path : '';
    const folder: Folder = {
      id,
      name,
      path: isRoot ? name : parentPath ? `${parentPath}/${name}` : name,
      parentId: parent ? parent.id : null,
      depth: parent ? parent.depth + 1 : 0,
      role: isRoot ? 'root' : (roleById.get(id) ?? null),
      unread: f.unread,
      messages: f.messages,
      newestId: f.newestId,
      newestReceived: f.newestReceived,
    };
    byId.set(id, folder);
    return folder;
  };
  for (const f of own) resolve(f.id, new Set());

  const folders = [...byId.values()].sort((a, b) =>
    a.path.localeCompare(b.path, undefined, { sensitivity: 'base' })
  );
  return { folders, byId, roles, detail };
}

/** The folder and (optionally) every folder below it. */
export function subtree(tree: FolderTree, rootId: number, includeSubfolders: boolean): Folder[] {
  const root = tree.byId.get(rootId);
  if (!root) return [];
  if (!includeSubfolders) return [root];
  const children = new Map<number, Folder[]>();
  for (const f of tree.folders) {
    if (f.parentId !== null) {
      const arr = children.get(f.parentId) ?? [];
      arr.push(f);
      children.set(f.parentId, arr);
    }
  }
  const out: Folder[] = [];
  const walk = (f: Folder) => {
    out.push(f);
    for (const c of children.get(f.id) ?? []) walk(c);
  };
  walk(root);
  return out;
}

/**
 * Caches the folder tree briefly. Structure alone is cheap (~0.1 s); per-folder counts cost one
 * Apple Event per folder (1–4 s for ~200 folders while Outlook syncs), so callers say how fresh
 * the counts must be.
 */
export class FolderCache {
  private tree: FolderTree | null = null;
  private at = 0;
  private readonly outlook: Outlook;
  private readonly ttlMs: number;
  constructor(outlook: Outlook, ttlMs = 60_000) {
    this.outlook = outlook;
    this.ttlMs = ttlMs;
  }

  /** A tree with at least `detail`, read no longer than `maxAgeMs` ago. */
  async get(
    detail: FolderDetail = 0,
    signal?: AbortSignal,
    maxAgeMs = this.ttlMs
  ): Promise<FolderTree> {
    if (this.tree && this.tree.detail >= detail && Date.now() - this.at < maxAgeMs)
      return this.tree;
    const raw = await this.outlook.folders(detail, { signal, timeoutMs: 300_000 });
    const tree = buildTree(raw, detail);
    this.tree = tree;
    this.at = Date.now();
    return tree;
  }

  /** Resolves an optional folder id (default: Inbox), checking it belongs to the account. */
  async resolve(
    folderId: number | undefined,
    signal?: AbortSignal
  ): Promise<{ tree: FolderTree; folder: Folder }> {
    let tree = await this.get(0, signal);
    const id = folderId ?? tree.roles.inbox;
    if (id === undefined)
      throw new OutlookError('FOLDER_NOT_FOUND', 'The account has no Inbox folder.');
    let folder = tree.byId.get(id);
    if (!folder) {
      tree = await this.get(0, signal, 0); // refresh once: the folder may be new
      folder = tree.byId.get(id);
    }
    if (!folder)
      throw new OutlookError(
        'FOLDER_NOT_FOUND',
        `Folder ${id} not found in the configured account.`
      );
    return { tree, folder };
  }
}

/**
 * Folder references: an id, a well-known name, or a path.
 *
 * Wherever a tool takes a folder it takes `"Inbox/Dev/Jira"` too, matched
 * case-insensitively one segment at a time, so nobody has to list a folder's
 * parents just to learn an opaque id. `resolveFolder` turns any of the three
 * into what the REST path wants: an id, or a well-known name left as the API
 * itself resolves it.
 */
import { McpToolError } from '@chrischall/mcp-utils';
import type { OutlookClient } from '../client.js';

/**
 * Well-known folder names the API accepts wherever a folder id is taken.
 * All eight verified present on a live mailbox 2026-09-20.
 */
export const WELL_KNOWN = [
  'inbox',
  'drafts',
  'sentitems',
  'deleteditems',
  'archive',
  'junkemail',
  'outbox',
  'clutter',
] as const;

/** The top of the mailbox: the parent of Inbox, Archive and the folders beside them. */
export const ROOT = 'msgfolderroot';

const NAMED = new Set<string>([...WELL_KNOWN, ROOT]);

/** An Outlook folder or message id: long, base64-ish, always led by AAMk / AQMk. Never a path. */
const looksLikeId = (ref: string): boolean => /^A[AQ]Mk[A-Za-z0-9+/_=-]{8,}$/.test(ref);

type Kid = { Id?: string; DisplayName?: string };
type Page = { value?: Kid[]; '@odata.nextLink'?: string };

/** Every child of `parent` by id or name, following pages. */
export async function childFolders(client: OutlookClient, parent: string): Promise<Kid[]> {
  const path = `/me/mailfolders/${encodeURIComponent(parent)}/childfolders`;
  let page: Page | undefined = await client.get<Page>(path, { query: { $top: 250, $select: 'Id,DisplayName' } });
  const out: Kid[] = [];
  for (let guard = 0; page && guard < 20; guard++) {
    out.push(...(page.value ?? []));
    const next: string | undefined = page['@odata.nextLink'];
    if (!next) break;
    page = await client.getAbsolute<Page>(next);
  }
  return out;
}

/**
 * The id (or well-known name) a folder reference points at.
 *
 * - an id passes through, with no request;
 * - a bare well-known name is lowercased ("Inbox" -> "inbox");
 * - anything else bare is taken as an id and left for Outlook to judge, as it
 *   always was;
 * - a path ("Inbox/Dev/Jira", leading or trailing slashes ignored) is walked
 *   from its first segment: a well-known name, else a top-level folder.
 */
export async function resolveFolder(client: OutlookClient, ref: string): Promise<string> {
  const trimmed = ref.trim();
  if (!trimmed.includes('/') || looksLikeId(trimmed)) {
    return NAMED.has(trimmed.toLowerCase()) ? trimmed.toLowerCase() : trimmed;
  }
  const segments = trimmed.split('/').map((s) => s.trim()).filter((s) => s !== '');
  if (segments.length === 0) return ROOT;
  const first = segments[0] as string;
  let current: string;
  let walked: string;
  if (NAMED.has(first.toLowerCase())) {
    current = first.toLowerCase();
    walked = first;
    segments.shift();
  } else {
    current = ROOT;
    walked = '';
  }
  for (const seg of segments) {
    const kids = await childFolders(client, current);
    const want = seg.toLowerCase();
    const hit = kids.find((k) => k.DisplayName === seg) ?? kids.find((k) => k.DisplayName?.toLowerCase() === want);
    if (hit?.Id === undefined) {
      const where = walked === '' ? 'the top level' : `"${walked}"`;
      const there = kids.map((k) => k.DisplayName).filter((n): n is string => typeof n === 'string');
      throw new McpToolError(`No folder "${seg}" under ${where}${there.length ? `. Folders there: ${there.slice(0, 30).join(', ')}` : ' (it has no subfolders)'}.`, {
        hint: 'Check the spelling, or list the tree with outlook_list_folders recursive: true.',
      });
    }
    current = hit.Id;
    walked = walked === '' ? seg : `${walked}/${seg}`;
  }
  return current;
}

/** `resolveFolder` for an optional reference. */
export async function resolveFolderOpt(client: OutlookClient, ref: string | undefined): Promise<string | undefined> {
  return ref === undefined ? undefined : resolveFolder(client, ref);
}

/** A folder in a walked tree. */
export type TreeFolder = {
  Id?: string;
  DisplayName?: string;
  TotalItemCount?: number;
  UnreadItemCount?: number;
  ChildFolderCount?: number;
};

/** Past this many folders a recursive listing stops and says so. */
export const TREE_CAP = 1000;
const TREE_SELECT = 'Id,DisplayName,TotalItemCount,UnreadItemCount,ChildFolderCount';

async function listLevel(client: OutlookClient, parent: string | undefined): Promise<TreeFolder[]> {
  const path = parent === undefined ? '/me/mailfolders' : `/me/mailfolders/${encodeURIComponent(parent)}/childfolders`;
  let page: { value?: TreeFolder[]; '@odata.nextLink'?: string } | undefined = await client.get(path, {
    query: { $top: 250, $select: TREE_SELECT },
  });
  const out: TreeFolder[] = [];
  for (let guard = 0; page && guard < 20; guard++) {
    out.push(...(page.value ?? []));
    const next: string | undefined = page['@odata.nextLink'];
    if (!next) break;
    page = await client.getAbsolute(next);
  }
  return out;
}

/**
 * Every folder beneath `parent` (the whole mailbox when omitted), each with its
 * slash-joined path, one level of requests at a time. Folders with no children
 * are not asked about. Sorted so a folder sits directly above its subfolders.
 */
export async function walkFolders(
  client: OutlookClient,
  parent: string | undefined,
  prefix: string,
): Promise<{ folders: (TreeFolder & { Path: string })[]; truncated: boolean }> {
  const out: (TreeFolder & { Path: string })[] = [];
  let truncated = false;
  let level: { id: string | undefined; path: string }[] = [{ id: parent, path: prefix }];
  while (level.length > 0 && !truncated) {
    const next: typeof level = [];
    const listed = await Promise.all(level.map((l) => listLevel(client, l.id)));
    for (const [i, kids] of listed.entries()) {
      const base = (level[i] as { path: string }).path;
      for (const k of kids) {
        if (out.length >= TREE_CAP) {
          truncated = true;
          break;
        }
        const path = base === '' ? (k.DisplayName ?? '') : `${base}/${k.DisplayName ?? ''}`;
        out.push({ ...k, Path: path });
        if ((k.ChildFolderCount ?? 0) > 0 && k.Id !== undefined) next.push({ id: k.Id, path });
      }
    }
    level = next;
  }
  out.sort((a, b) => a.Path.toLowerCase().localeCompare(b.Path.toLowerCase()));
  return { folders: out, truncated };
}

import { describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { buildQueryString } from '@chrischall/mcp-utils';
import { resolveFolder } from '../src/tools/_folderpath.js';
import { registerMailTools } from '../src/tools/mail.js';
import { registerWriteTools } from '../src/tools/writes.js';
import { registerBulkTools } from '../src/tools/bulk.js';
import { registerExportTools } from '../src/tools/export.js';
import { registerFolderTools } from '../src/tools/folders.js';
import type { OutlookClient } from '../src/client.js';

type F = { Id: string; DisplayName: string; ParentFolderId: string; TotalItemCount?: number; UnreadItemCount?: number; ChildFolderCount?: number };

const tree: F[] = [
  { Id: 'root', DisplayName: 'Top of Information Store', ParentFolderId: 'store' },
  { Id: 'inbox-id', DisplayName: 'Inbox', ParentFolderId: 'root', TotalItemCount: 10, ChildFolderCount: 2 },
  { Id: 'dev-id', DisplayName: 'Dev', ParentFolderId: 'inbox-id', TotalItemCount: 5, ChildFolderCount: 1 },
  { Id: 'ops-id', DisplayName: 'Ops', ParentFolderId: 'inbox-id', TotalItemCount: 2 },
  { Id: 'jira-id', DisplayName: 'Jira', ParentFolderId: 'dev-id', TotalItemCount: 3, UnreadItemCount: 1 },
  { Id: 'sent-id', DisplayName: 'Sent Items', ParentFolderId: 'root' },
  { Id: 'eng-id', DisplayName: 'Engineering', ParentFolderId: 'root', ChildFolderCount: 1 },
  { Id: 'etl-id', DisplayName: 'ETL', ParentFolderId: 'eng-id' },
];
const WELL: Record<string, string> = { msgfolderroot: 'root', inbox: 'inbox-id', sentitems: 'sent-id' };

function stub() {
  const calls: { method: string; path: string; body?: unknown }[] = [];
  const idOf = (seg: string) => WELL[decodeURIComponent(seg).toLowerCase()] ?? decodeURIComponent(seg);
  const client = {
    get: vi.fn(async (p: string, opts?: { query?: Record<string, unknown> }) => {
      calls.push({ method: 'GET', path: `${p}${buildQueryString(opts?.query ?? {})}` });
      const kids = /^\/me\/mailfolders\/([^/]+)\/childfolders$/.exec(p);
      if (kids) return { value: tree.filter((f) => f.ParentFolderId === idOf(kids[1] as string)) };
      if (p === '/me/mailfolders') return { value: tree.filter((f) => f.ParentFolderId === 'root') };
      const one = /^\/me\/mailfolders\/([^/]+)$/.exec(p);
      if (one) {
        const f = tree.find((x) => x.Id === idOf(one[1] as string));
        if (!f) throw Object.assign(new Error('not found'), { status: 404 });
        return f;
      }
      return { value: [] };
    }),
    getAbsolute: vi.fn(async () => ({ value: [] })),
    write: vi.fn(async (method: string, path: string, body?: unknown) => {
      calls.push({ method, path, body });
      return { Id: 'new-1' };
    }),
  } as unknown as OutlookClient;
  return { client, calls };
}

describe('resolveFolder', () => {
  it('walks a path case-insensitively, starting at a well-known name', async () => {
    const { client } = stub();
    expect(await resolveFolder(client, 'Inbox/Dev/Jira')).toBe('jira-id');
    expect(await resolveFolder(client, 'inbox/dev')).toBe('dev-id');
    expect(await resolveFolder(client, 'INBOX/OPS/')).toBe('ops-id');
    expect(await resolveFolder(client, '/Inbox/Dev')).toBe('dev-id');
  });

  it('starts a path at a top-level folder of your own', async () => {
    const { client } = stub();
    expect(await resolveFolder(client, 'engineering/etl')).toBe('etl-id');
  });

  it('lowercases a bare well-known name and passes an id through without a request', async () => {
    const { client, calls } = stub();
    expect(await resolveFolder(client, 'Inbox')).toBe('inbox');
    expect(await resolveFolder(client, 'SentItems')).toBe('sentitems');
    expect(await resolveFolder(client, 'AAMkAGI2THVSAAA=')).toBe('AAMkAGI2THVSAAA=');
    expect(await resolveFolder(client, 'AAMkAGI2/THVSAAA=/x'.padEnd(60, 'A'))).toContain('AAMk');
    expect(calls).toEqual([]);
  });

  it('names the missing segment and what is there', async () => {
    const { client } = stub();
    await expect(resolveFolder(client, 'Inbox/Dev/Nope')).rejects.toThrow(/No folder "Nope" under "Inbox\/Dev".*Jira/s);
    await expect(resolveFolder(client, 'Nowhere/Dev')).rejects.toThrow(/No folder "Nowhere"/);
  });
});

describe('folder paths work wherever a folder is expected', () => {
  it('outlook_list_messages and outlook_list_unread_messages', async () => {
    const { client, calls } = stub();
    const h = await createTestHarness((s: McpServer) => registerMailTools(s, client));
    await h.callTool('outlook_list_messages', { folder: 'Inbox/Dev/Jira' });
    expect(calls.at(-1)?.path).toContain('/me/mailfolders/jira-id/messages');
    await h.callTool('outlook_list_unread_messages', { folder: 'Inbox/Dev' });
    expect(calls.at(-1)?.path).toContain('/me/mailfolders/dev-id/messages');
    await h.close();
  });

  it('outlook_list_folders parent', async () => {
    const { client, calls } = stub();
    const h = await createTestHarness((s: McpServer) => registerMailTools(s, client));
    await h.callTool('outlook_list_folders', { parent: 'Inbox/Dev' });
    expect(calls.at(-1)?.path).toContain('/me/mailfolders/dev-id/childfolders');
    await h.close();
  });

  it('outlook_export_messages', async () => {
    const { client, calls } = stub();
    const h = await createTestHarness((s: McpServer) => registerExportTools(s, client));
    await h.callTool('outlook_export_messages', { folder: 'Inbox/Dev/Jira' });
    expect(calls.some((c) => c.path.includes('/me/mailfolders/jira-id/messages'))).toBe(true);
    await h.close();
  });

  it('outlook_move_message destination is resolved to an id before it is sent', async () => {
    const { client } = stub();
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const first = parseToolResult<{ confirmToken: string }>(
      await h.callTool('outlook_move_message', { id: 'm1', destination: 'Inbox/Dev/Jira' }),
    );
    await h.callTool('outlook_move_message', { id: 'm1', destination: 'Inbox/Dev/Jira', confirmToken: first.confirmToken });
    const write = (client.write as ReturnType<typeof vi.fn>).mock.calls.at(-1);
    expect(write?.[2]).toEqual({ DestinationId: 'jira-id' });
    await h.close();
  });

  it('outlook_move_messages source and destination', async () => {
    const { client, calls } = stub();
    const h = await createTestHarness((s: McpServer) => registerBulkTools(s, client));
    await h.callTool('outlook_move_messages', { folder: 'Inbox/Dev', destination: 'Inbox/Ops', isRead: true });
    expect(calls.some((c) => c.path.includes('/me/mailfolders/dev-id/messages'))).toBe(true);
    await h.close();
  });

  it('outlook_create_folder parent', async () => {
    const { client } = stub();
    const h = await createTestHarness((s: McpServer) => registerFolderTools(s, client));
    await h.callTool('outlook_create_folder', { name: 'New', parent: 'Inbox/Dev' });
    const write = (client.write as ReturnType<typeof vi.fn>).mock.calls.at(-1);
    expect(write?.[1]).toContain('/me/mailfolders/dev-id/childfolders');
    await h.close();
  });
});

describe('outlook_list_folders recursive', () => {
  it('returns every folder with its path, id and total in one call', async () => {
    const { client } = stub();
    const h = await createTestHarness((s: McpServer) => registerMailTools(s, client));
    const res = parseToolResult<{ count: number; items: { Path: string; Id: string; Total?: number }[] }>(
      await h.callTool('outlook_list_folders', { recursive: true }),
    );
    const paths = res.items.map((i) => i.Path);
    expect(paths).toEqual(expect.arrayContaining(['Inbox', 'Inbox/Dev', 'Inbox/Dev/Jira', 'Inbox/Ops', 'Engineering/ETL', 'Sent Items']));
    expect(res.items.find((i) => i.Path === 'Inbox/Dev/Jira')).toMatchObject({ Id: 'jira-id', Total: 3 });
    expect(res.count).toBe(res.items.length);
    await h.close();
  });

  it('view "tree" is the same walk, and recursion can start below the top', async () => {
    const { client } = stub();
    const h = await createTestHarness((s: McpServer) => registerMailTools(s, client));
    const res = parseToolResult<{ items: { Path: string }[] }>(
      await h.callTool('outlook_list_folders', { view: 'tree', parent: 'Inbox' }),
    );
    expect(res.items.map((i) => i.Path)).toEqual(['Inbox/Dev', 'Inbox/Dev/Jira', 'Inbox/Ops']);
    await h.close();
  });
});

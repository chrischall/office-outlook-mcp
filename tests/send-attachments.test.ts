import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { mkdirSync, mkdtempSync, realpathSync, symlinkSync, truncateSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { createTestHarness, parseToolResult, type TestHarness } from '@chrischall/mcp-utils/test';
import type { BlobStore } from '@chrischall/mcp-utils/export';
import type { McpServer } from '@modelcontextprotocol/server';
import { registerWriteTools } from '../src/tools/writes.js';
import { registerDraftTools } from '../src/tools/drafts.js';
import { INLINE_ATTACHMENT_MAX, MAX_ATTACHMENT_BYTES, UPLOAD_CHUNK_BYTES } from '../src/tools/_attach.js';
import type { OutlookClient } from '../src/client.js';

/**
 * Sending files. Every Outlook call here is MOCKED: the wire shapes
 * (FileAttachment POST, createUploadSession + ranged PUTs, the draft → attach
 * → send order) follow Microsoft's documentation and were not round-tripped
 * live when this was written. Fixtures are synthetic (example.test addresses).
 */

type Obj = Record<string, unknown>;
type Att = { Id: string; Name: string; Size: number; ContentType?: string };
type Call = { method: string; path: string; body?: unknown };

const addr = (Address: string) => ({ EmailAddress: { Address } });

/** A mailbox in memory that records every call. */
function mailbox(opts: { scopes?: string[]; attachError?: Error; draftAtts?: Att[]; listError?: boolean; deleteError?: Error; hideAtts?: boolean; chunkError?: Error } = {}) {
  const calls: Call[] = [];
  const chunks: { url: string; start: number; total: number; length: number }[] = [];
  const atts = new Map<string, Att[]>([['d1', [...(opts.draftAtts ?? [])]]]);
  const messages = new Map<string, Obj>([
    ['m-1', { Id: 'm-1', Subject: 'Budget review', From: addr('alice@example.test'), ToRecipients: [addr('me@example.test')], CcRecipients: [], ReplyTo: [] }],
    ['d1', { Id: 'd1', IsDraft: true, Subject: 'Plan', Body: { ContentType: 'Text', Content: 'hi' }, ToRecipients: [addr('ann@example.test')], CcRecipients: [], BccRecipients: [], WebLink: 'https://outlook.example.test/d1' }],
  ]);
  let n = 0;
  const idOf = (path: string) => decodeURIComponent((path.split('/')[3] ?? '').split('?')[0]);
  let pending: { name: string; size: number; messageId: string } | undefined;

  const get = vi.fn(async (path: string) => {
    calls.push({ method: 'GET', path });
    const id = idOf(path);
    if (/\/attachments(\?|$)/.test(path)) {
      if (opts.listError) throw new Error('read failed');
      return { value: opts.hideAtts ? [] : atts.get(id) ?? [] };
    }
    const m = messages.get(id);
    if (!m) throw Object.assign(new Error('404'), { status: 404 });
    // After a send the draft leaves Drafts.
    return m;
  });
  const write = vi.fn(async (method: string, path: string, body?: Obj) => {
    calls.push({ method, path, body });
    if (method === 'POST' && path === '/me/messages') {
      const id = `new-${++n}`;
      messages.set(id, { Id: id, IsDraft: true, ...body, WebLink: `https://outlook.example.test/${id}` });
      atts.set(id, []);
      return messages.get(id);
    }
    if (method === 'POST' && /\/create(reply|replyall|forward)$/.test(path)) {
      const id = `r-${++n}`;
      messages.set(id, { Id: id, IsDraft: true, Body: { ContentType: 'HTML', Content: '<html><body>quoted</body></html>' }, ToRecipients: [addr('alice@example.test')], WebLink: `https://outlook.example.test/${id}` });
      atts.set(id, []);
      return messages.get(id);
    }
    if (method === 'POST' && /\/attachments$/.test(path)) {
      if (opts.attachError) throw opts.attachError;
      const a: Att = { Id: `att-${++n}`, Name: String(body!.Name), Size: Buffer.from(String(body!.ContentBytes), 'base64').length, ContentType: String(body!.ContentType) };
      atts.get(idOf(path))!.push(a);
      return a;
    }
    if (method === 'DELETE' && /\/attachments\//.test(path)) {
      if (opts.deleteError) throw opts.deleteError;
      const attId = decodeURIComponent(path.split('/').pop()!);
      atts.set(idOf(path), atts.get(idOf(path))!.filter((a) => a.Id !== attId));
      return undefined;
    }
    if (method === 'PATCH') {
      const id = idOf(path);
      const next = { ...messages.get(id), ...body };
      messages.set(id, next);
      return next;
    }
    if (method === 'POST' && path.endsWith('/send')) {
      messages.delete(idOf(path));
      return undefined;
    }
    if (method === 'POST' && path === '/me/sendmail') return undefined;
    throw new Error(`unexpected ${method} ${path}`);
  });
  const createAttachmentUploadSession = vi.fn(async (messageId: string, item: { Name: string; Size: number }) => {
    calls.push({ method: 'SESSION', path: messageId, body: item });
    pending = { name: item.Name, size: item.Size, messageId };
    return { uploadUrl: 'https://outlook.office.com/api/v2.0/Users(\'u\')/Messages(\'m\')/AttachmentSessions(\'s\')?authtoken=t', api: 'v2.0' as const };
  });
  const putAttachmentChunk = vi.fn(async (url: string, chunk: Uint8Array, start: number, total: number) => {
    chunks.push({ url, start, total, length: chunk.length });
    if (opts.chunkError && start > 0) throw opts.chunkError;
    if (start + chunk.length >= total) {
      const id = `att-${++n}`;
      atts.get(pending!.messageId)!.push({ Id: id, Name: pending!.name, Size: total });
      return { done: true, attachmentId: id };
    }
    return { done: false };
  });
  const tokenScopes = vi.fn(async () => opts.scopes);
  const client = { get, write, createAttachmentUploadSession, putAttachmentChunk, tokenScopes } as unknown as OutlookClient;
  const writes = () => calls.filter((c) => c.method !== 'GET');
  return { client, calls, chunks, writes, atts, putAttachmentChunk };
}

let home: string;
const env = () => ({ HOME: home });

beforeEach(() => {
  home = realpathSync(mkdtempSync(join(tmpdir(), 'oo-attach-')));
});
afterEach(() => {
  vi.unstubAllGlobals();
});

function file(name: string, content: Buffer | string): string {
  const p = join(home, name);
  writeFileSync(p, content);
  return p;
}

async function writeHarness(client: OutlookClient, extra: Obj = {}) {
  return createTestHarness((s: McpServer) => registerWriteTools(s, client, { env: env(), ...extra }));
}
async function draftHarness(client: OutlookClient, extra: Obj = {}) {
  return createTestHarness((s: McpServer) => registerDraftTools(s, client, { sendCheckDelayMs: 0, env: env(), ...extra }));
}

type Res = Obj & { status?: string; confirmToken?: string; warning?: string };

async function call(h: TestHarness, tool: string, args: Obj): Promise<{ out: Res; isError: boolean; text: string }> {
  const r = await h.callTool(tool, args);
  const text = JSON.stringify(r.content);
  let out: Res = {};
  try {
    out = parseToolResult<Res>(r);
  } catch {
    out = {};
  }
  return { out, isError: Boolean(r.isError), text };
}

async function confirmed(h: TestHarness, tool: string, args: Obj) {
  const first = await call(h, tool, args);
  expect(first.out.status, first.text).toBe('confirmation-required');
  return call(h, tool, { ...args, confirmToken: first.out.confirmToken });
}

const MSG = { to: ['bob@example.test'], subject: 'Report', body: 'See attached' };
const zipBytes = (size: number) => Buffer.concat([Buffer.from([0x50, 0x4b, 0x03, 0x04]), Buffer.alloc(size - 4, 7)]);

describe('outlook_send_message with attachments', () => {
  it('previews each file (name, size, type, destination) and uploads nothing until confirmed', async () => {
    const p = file('notes.txt', 'hello world');
    const s = mailbox();
    const h = await writeHarness(s.client);
    const first = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }] });
    expect(first.out.status).toBe('confirmation-required');
    expect(first.text).toContain('notes.txt');
    expect(first.text).toContain('text/plain');
    expect(first.text).toMatch(/11 bytes/);
    expect(first.text).toMatch(/bob@example\.test/);
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('sends one small file: draft, FileAttachment POST, read-back, then send', async () => {
    const p = file('notes.txt', 'hello world');
    const s = mailbox();
    const h = await writeHarness(s.client);
    const r = await confirmed(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }] });
    expect(r.isError, r.text).toBe(false);
    const w = s.writes();
    expect(w.map((c) => `${c.method} ${c.path}`)).toEqual([
      'POST /me/messages',
      'POST /me/messages/new-1/attachments',
      'POST /me/messages/new-1/send',
    ]);
    expect(w[1].body).toEqual({
      '@odata.type': '#Microsoft.OutlookServices.FileAttachment',
      Name: 'notes.txt',
      ContentType: 'text/plain',
      ContentBytes: Buffer.from('hello world').toString('base64'),
    });
    // The draft was read back with the file on it before the send.
    expect(s.calls.findIndex((c) => c.method === 'GET' && c.path.endsWith('/attachments'))).toBeLessThan(
      s.calls.findIndex((c) => c.path.endsWith('/send')),
    );
    expect(r.out).toMatchObject({ sent: true, messageId: 'new-1', attachments: [{ name: 'notes.txt', size: 11 }] });
    // Without saveToSentItems: false, the draft carries no delete-after-submit flag.
    expect(JSON.stringify(w[0].body)).not.toContain('0x0E01');
    await h.close();
  });

  it('sends a zip over the inline limit through an upload session, in 320 KiB-multiple ranges', async () => {
    // Over the inline limit, and over one range, so it takes two PUTs.
    const size = UPLOAD_CHUNK_BYTES + 1000;
    expect(size).toBeGreaterThan(INLINE_ATTACHMENT_MAX);
    const p = file('bundle.zip', zipBytes(size));
    const s = mailbox();
    const h = await writeHarness(s.client);
    const r = await confirmed(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }] });
    expect(r.isError, r.text).toBe(false);
    const session = s.calls.find((c) => c.method === 'SESSION');
    expect(session?.body).toEqual({ AttachmentType: 'File', Name: 'bundle.zip', Size: size });
    expect(s.chunks.map((c) => c.start)).toEqual([0, UPLOAD_CHUNK_BYTES]);
    expect(UPLOAD_CHUNK_BYTES % (320 * 1024)).toBe(0);
    expect(s.chunks.reduce((t, c) => t + c.length, 0)).toBe(size);
    // No inline POST for it.
    expect(s.writes().some((c) => c.path.endsWith('/attachments'))).toBe(false);
    expect(r.out).toMatchObject({ sent: true, attachments: [{ name: 'bundle.zip', size, type: 'application/zip', via: 'upload-session' }] });
    await h.close();
  });

  it('refuses a file over the limit before anything is sent', async () => {
    const p = join(home, 'huge.bin');
    writeFileSync(p, '');
    truncateSync(p, MAX_ATTACHMENT_BYTES + 1);
    const s = mailbox();
    const h = await writeHarness(s.client);
    const r = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }] });
    expect(r.isError).toBe(true);
    expect(r.text).toMatch(/too large/i);
    expect(r.text).toMatch(/25\.0 MiB/);
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('refuses several files that together go over the limit', async () => {
    const a = join(home, 'a.bin');
    const b = join(home, 'b.bin');
    writeFileSync(a, '');
    writeFileSync(b, '');
    truncateSync(a, 15 * 1024 * 1024);
    truncateSync(b, 15 * 1024 * 1024);
    const s = mailbox();
    const h = await writeHarness(s.client);
    const r = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: a }, { path: b }] });
    expect(r.isError).toBe(true);
    expect(r.text).toMatch(/add up to/);
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('refuses a missing path, naming it', async () => {
    const s = mailbox();
    const h = await writeHarness(s.client);
    const r = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: join(home, 'nope.pdf') }] });
    expect(r.isError).toBe(true);
    expect(r.text).toMatch(/No file at .*nope\.pdf/);
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('refuses a directory', async () => {
    mkdirSync(join(home, 'Reports'));
    const s = mailbox();
    const h = await writeHarness(s.client);
    const r = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: join(home, 'Reports') }] });
    expect(r.isError).toBe(true);
    expect(r.text).toMatch(/is a folder/);
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('refuses a path outside the home folder, a hidden file and a symlink', async () => {
    const outside = mkdtempSync(join(tmpdir(), 'oo-outside-'));
    writeFileSync(join(outside, 'x.txt'), 'x');
    mkdirSync(join(home, '.ssh'));
    writeFileSync(join(home, '.ssh', 'id_ed25519'), 'secret');
    const target = file('real.txt', 'r');
    symlinkSync(target, join(home, 'link.txt'));
    const s = mailbox();
    const h = await writeHarness(s.client);
    const out = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: join(outside, 'x.txt') }] });
    expect(out.text).toMatch(/outside the folders/);
    const hidden = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: join(home, '.ssh', 'id_ed25519') }] });
    expect(hidden.text).toMatch(/hidden/);
    const link = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: join(home, 'link.txt') }] });
    expect(link.text).toMatch(/symbolic link/);
    expect([out.isError, hidden.isError, link.isError]).toEqual([true, true, true]);
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('accepts a path outside home when OUTLOOK_ATTACHMENT_ROOTS allows it', async () => {
    const outside = realpathSync(mkdtempSync(join(tmpdir(), 'oo-shared-')));
    writeFileSync(join(outside, 'x.txt'), 'x');
    const s = mailbox();
    const h = await createTestHarness((srv: McpServer) =>
      registerWriteTools(srv, s.client, { env: { HOME: home, OUTLOOK_ATTACHMENT_ROOTS: outside } }),
    );
    const r = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: join(outside, 'x.txt') }] });
    expect(r.out.status).toBe('confirmation-required');
    await h.close();
  });

  it('refuses to send when the file changed after the preview', async () => {
    const p = file('notes.txt', 'version one');
    const s = mailbox();
    const h = await writeHarness(s.client);
    const first = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }] });
    writeFileSync(p, 'version two');
    const second = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }], confirmToken: first.out.confirmToken });
    expect(second.out.sent).toBeUndefined();
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('names a missing scope and sends nothing', async () => {
    const p = file('notes.txt', 'x');
    const s = mailbox({ scopes: ['Mail.ReadWrite', 'Calendars.ReadWrite'] });
    const h = await writeHarness(s.client);
    const r = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }] });
    expect(r.isError).toBe(true);
    expect(r.text).toMatch(/Mail\.Send/);
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('never sends without the file: a failed attach leaves the draft and says so', async () => {
    const p = file('notes.txt', 'x');
    const err = Object.assign(new Error('Outlook 403: ErrorAccessDenied'), { status: 403 });
    const s = mailbox({ attachError: err });
    const h = await writeHarness(s.client);
    const r = await confirmed(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }] });
    expect(r.out).toMatchObject({ sent: false, draftId: 'new-1' });
    expect(String(r.out.warning)).toMatch(/Mail\.ReadWrite/);
    expect(s.writes().some((c) => c.path.endsWith('/send'))).toBe(false);
    await h.close();
  });

  it('does not send when the draft cannot be read back to check the files', async () => {
    const p = file('notes.txt', 'x');
    const s = mailbox({ listError: true });
    const h = await writeHarness(s.client);
    const r = await confirmed(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }] });
    expect(r.out).toMatchObject({ sent: false, draftId: 'new-1' });
    expect(s.writes().some((c) => c.path.endsWith('/send'))).toBe(false);
    await h.close();
  });

  it('keeps saveToSentItems: false by flagging the draft delete-after-submit', async () => {
    const p = file('notes.txt', 'x');
    const s = mailbox();
    const h = await writeHarness(s.client);
    await confirmed(h, 'outlook_send_message', { ...MSG, saveToSentItems: false, attachments: [{ path: p }] });
    expect(s.writes()[0].body).toMatchObject({
      SingleValueExtendedProperties: [{ PropertyId: 'Boolean 0x0E01', Value: 'true' }],
    });
    await h.close();
  });

  it('still uses sendmail, unchanged, with no attachments', async () => {
    const s = mailbox();
    const h = await writeHarness(s.client);
    await confirmed(h, 'outlook_send_message', MSG);
    expect(s.writes().map((c) => `${c.method} ${c.path}`)).toEqual(['POST /me/sendmail']);
    await h.close();
  });

  it('takes an inline base64 file, with a name override', async () => {
    const s = mailbox();
    const h = await writeHarness(s.client);
    const r = await confirmed(h, 'outlook_send_message', {
      ...MSG,
      attachments: [{ inline: { filename: 'a.csv', contentBase64: Buffer.from('a,b\n1,2\n').toString('base64') }, name: 'figures.csv' }],
    });
    expect(r.out).toMatchObject({ sent: true, attachments: [{ name: 'figures.csv', type: 'text/csv' }] });
    await h.close();
  });

  it('refuses a local path on a hosted deployment and points at outlook_upload_slots', async () => {
    const s = mailbox();
    const h = await createTestHarness((srv: McpServer) =>
      registerWriteTools(srv, s.client, { env: { HOME: home, MCP_DATA_DIR: '/data' }, store: null }),
    );
    const r = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ path: '/Users/x/a.pdf' }] });
    expect(r.isError).toBe(true);
    expect(r.text).toMatch(/outlook_upload_slots/);
    await h.close();
  });

  it('reads a hosted upload by blobKey and deletes it only after the send', async () => {
    const bytes = Buffer.from('%PDF-1.7 fake');
    const key = `uploads/123e4567-e89b-42d3-a456-426614174000/${Buffer.from('scan.pdf').toString('base64url')}`;
    const deleted: string[] = [];
    const store = {
      get: vi.fn(async () => ({ key, bytes: new Uint8Array(bytes), contentType: 'application/pdf' })),
      delete: vi.fn(async (k: string) => {
        deleted.push(k);
      }),
    } as unknown as BlobStore;
    const s = mailbox();
    const h = await createTestHarness((srv: McpServer) =>
      registerWriteTools(srv, s.client, { env: { HOME: home, MCP_DATA_DIR: '/data' }, store }),
    );
    const first = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ blobKey: key }] });
    expect(first.text).toContain('scan.pdf');
    expect(deleted).toEqual([]);
    const r = await call(h, 'outlook_send_message', { ...MSG, attachments: [{ blobKey: key }], confirmToken: first.out.confirmToken });
    expect(r.out).toMatchObject({ sent: true, attachments: [{ name: 'scan.pdf', type: 'application/pdf' }] });
    expect(deleted).toEqual([key]);
    expect(createHash('sha256').update(bytes).digest('hex')).toHaveLength(64);
    await h.close();
  });
});

describe('outlook_create_draft with attachments', () => {
  it('asks first when files are attached, then creates the draft with them', async () => {
    const p = file('notes.txt', 'x');
    const s = mailbox();
    const h = await writeHarness(s.client);
    const first = await call(h, 'outlook_create_draft', { ...MSG, attachments: [{ path: p }] });
    expect(first.out.status).toBe('confirmation-required');
    expect(s.writes()).toEqual([]);
    const r = await call(h, 'outlook_create_draft', { ...MSG, attachments: [{ path: p }], confirmToken: first.out.confirmToken });
    expect(r.out).toMatchObject({ created: true, Id: 'new-1', attachments: [{ name: 'notes.txt', size: 1 }] });
    expect(s.writes().some((c) => c.path.endsWith('/send'))).toBe(false);
    await h.close();
  });

  it('still creates a plain draft without asking', async () => {
    const s = mailbox();
    const h = await writeHarness(s.client);
    const r = await call(h, 'outlook_create_draft', MSG);
    expect(r.out).toMatchObject({ created: true, Id: 'new-1' });
    await h.close();
  });
});

describe('outlook_update_draft attachments', () => {
  it('adds a file, then removes it by name', async () => {
    const p = file('notes.txt', 'abc');
    const s = mailbox();
    const h = await draftHarness(s.client);
    const added = await confirmed(h, 'outlook_update_draft', { id: 'd1', attachments: [{ path: p }] });
    expect(added.out).toMatchObject({ updated: true, attachmentsAdded: [{ name: 'notes.txt', size: 3 }] });
    expect(s.atts.get('d1')!.map((a) => a.Name)).toEqual(['notes.txt']);

    const first = await call(h, 'outlook_update_draft', { id: 'd1', removeAttachments: ['NOTES.txt'] });
    expect(first.text).toContain('notes.txt');
    const removed = await call(h, 'outlook_update_draft', { id: 'd1', removeAttachments: ['NOTES.txt'], confirmToken: first.out.confirmToken });
    expect(removed.out).toMatchObject({ updated: true, attachmentsRemoved: [{ name: 'notes.txt' }] });
    expect(s.writes().some((c) => c.method === 'DELETE' && /\/attachments\/att-/.test(c.path))).toBe(true);
    expect(s.atts.get('d1')).toEqual([]);
    // No PATCH: only attachments changed.
    expect(s.writes().some((c) => c.method === 'PATCH')).toBe(false);
    await h.close();
  });

  it('removes by attachment id, and refuses an unknown or ambiguous name', async () => {
    const s = mailbox({
      draftAtts: [
        { Id: 'a1', Name: 'x.pdf', Size: 1 },
        { Id: 'a2', Name: 'x.pdf', Size: 2 },
        { Id: 'a3', Name: 'y.pdf', Size: 3 },
      ],
    });
    const h = await draftHarness(s.client);
    const ambiguous = await call(h, 'outlook_update_draft', { id: 'd1', removeAttachments: ['x.pdf'] });
    expect(ambiguous.isError).toBe(true);
    expect(ambiguous.text).toMatch(/a1/);
    const unknown = await call(h, 'outlook_update_draft', { id: 'd1', removeAttachments: ['z.pdf'] });
    expect(unknown.isError).toBe(true);
    expect(unknown.text).toMatch(/y\.pdf/);
    const byId = await confirmed(h, 'outlook_update_draft', { id: 'd1', removeAttachments: ['a2'] });
    expect(byId.out).toMatchObject({ attachmentsRemoved: [{ id: 'a2', name: 'x.pdf' }] });
    expect(s.atts.get('d1')!.map((a) => a.Id)).toEqual(['a1', 'a3']);
    await h.close();
  });
});

describe('outlook_send_draft preview', () => {
  it('lists the attachments already on the draft', async () => {
    const s = mailbox({ draftAtts: [{ Id: 'a1', Name: 'contract.pdf', Size: 2048, ContentType: 'application/pdf' }] });
    const h = await draftHarness(s.client);
    const first = await call(h, 'outlook_send_draft', { id: 'd1' });
    expect(first.out.status).toBe('confirmation-required');
    expect(first.text).toContain('contract.pdf');
    await h.close();
  });

  it('says so when the attachments cannot be listed, instead of showing none', async () => {
    const s = mailbox({ draftAtts: [{ Id: 'a1', Name: 'contract.pdf', Size: 2048 }], listError: true });
    const h = await draftHarness(s.client);
    const first = await call(h, 'outlook_send_draft', { id: 'd1' });
    expect(first.out.status).toBe('confirmation-required');
    const preview = first.out.preview as { action: string; willSend: { Attachments?: unknown } };
    expect(preview.willSend.Attachments).toMatchObject({ unlisted: true, error: expect.stringContaining('read failed') });
    expect(preview.action).toMatch(/could not list its attachments/);
    expect(first.text).toMatch(/could not list/i);
    expect(s.writes()).toEqual([]);
    await h.close();
  });
});

describe('outlook_reply with attachments', () => {
  it('drafts the reply, attaches, checks, then sends', async () => {
    const p = file('answer.txt', 'the answer');
    const s = mailbox();
    const h = await writeHarness(s.client);
    const first = await call(h, 'outlook_reply', { messageId: 'm-1', mode: 'reply', comment: 'Here you go', attachments: [{ path: p }] });
    expect(first.out.status).toBe('confirmation-required');
    expect(first.text).toContain('answer.txt');
    expect(s.writes()).toEqual([]);
    const r = await call(h, 'outlook_reply', {
      messageId: 'm-1', mode: 'reply', comment: 'Here you go', attachments: [{ path: p }], confirmToken: first.out.confirmToken,
    });
    expect(r.isError, r.text).toBe(false);
    expect(s.writes().map((c) => `${c.method} ${c.path}`)).toEqual([
      'POST /me/messages/m-1/createreply',
      'PATCH /me/messages/r-1',
      'POST /me/messages/r-1/attachments',
      'POST /me/messages/r-1/send',
    ]);
    expect(r.text).toContain('answer.txt');
    await h.close();
  });

  it('asks first even with draftOnly when files are attached', async () => {
    const p = file('answer.txt', 'x');
    const s = mailbox();
    const h = await writeHarness(s.client);
    const first = await call(h, 'outlook_reply', { messageId: 'm-1', mode: 'reply', comment: 'c', draftOnly: true, attachments: [{ path: p }] });
    expect(first.out.status).toBe('confirmation-required');
    expect(s.writes()).toEqual([]);
    const r = await call(h, 'outlook_reply', {
      messageId: 'm-1', mode: 'reply', comment: 'c', draftOnly: true, attachments: [{ path: p }], confirmToken: first.out.confirmToken,
    });
    expect(r.out).toMatchObject({ drafted: true, draftId: 'r-1' });
    expect(s.writes().some((c) => c.path.endsWith('/send'))).toBe(false);
    await h.close();
  });
});

describe('outlook_upload_slots', () => {
  it('mints a signed PUT slot per file on a hosted server', async () => {
    const store = {
      signPutUrl: vi.fn((key: string) => ({ url: `https://host.example/b/reg/${key}?sig=x`, expiresAtMs: Date.now() + 60_000 })),
    } as unknown as BlobStore;
    const s = mailbox();
    const h = await createTestHarness((srv: McpServer) => registerWriteTools(srv, s.client, { env: { MCP_DATA_DIR: '/d' }, store }));
    const r = await call(h, 'outlook_upload_slots', { files: [{ filename: 'deck.pptx' }] });
    expect(r.isError, r.text).toBe(false);
    expect(r.text).toMatch(/uploads\//);
    expect(r.text).toContain('deck.pptx');
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('refuses without a blob store', async () => {
    const s = mailbox();
    const h = await createTestHarness((srv: McpServer) => registerWriteTools(srv, s.client, { env: {}, store: null }));
    const r = await call(h, 'outlook_upload_slots', { files: [{ filename: 'a.pdf' }] });
    expect(r.isError).toBe(true);
    expect(r.text).toMatch(/path/);
    await h.close();
  });
});

describe('attachment edge cases', () => {
  const send = (h: TestHarness, attachments: unknown[]) => call(h, 'outlook_send_message', { ...MSG, attachments });

  it('refuses a relative path, an empty file, and an item with zero or two sources', async () => {
    file('empty.txt', '');
    const s = mailbox();
    const h = await writeHarness(s.client);
    expect((await send(h, [{ path: 'notes.txt' }])).text).toMatch(/not an absolute path/);
    expect((await send(h, [{ path: '~/empty.txt' }])).text).toMatch(/empty/);
    expect((await send(h, [{}])).text).toMatch(/exactly one of path, blobKey or inline/);
    expect((await send(h, [{ path: '~/a', inline: { filename: 'a.txt', contentBase64: 'YQ==' } }])).text).toMatch(/exactly one/);
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('expands ~ against the home folder', async () => {
    file('notes.txt', 'abc');
    const s = mailbox();
    const h = await writeHarness(s.client);
    const r = await send(h, [{ path: '~/notes.txt' }]);
    expect(r.out.status).toBe('confirmation-required');
    expect(r.text).toContain(join(home, 'notes.txt'));
    await h.close();
  });

  it('refuses mangled base64, a path-like name and a blobKey with no blob store', async () => {
    const s = mailbox();
    const h = await createTestHarness((srv: McpServer) => registerWriteTools(srv, s.client, { env: env(), store: null }));
    expect((await send(h, [{ inline: { filename: 'a.txt', contentBase64: 'not base64!' } }])).text).toMatch(/Attachment 1.*base64/);
    expect((await send(h, [{ inline: { filename: 'a.txt', contentBase64: 'YQ==' }, name: '../evil.txt' }])).text).toMatch(/bare filename/);
    expect((await send(h, [{ blobKey: 'uploads/x/y' }])).text).toMatch(/blob store/);
    expect(s.writes()).toEqual([]);
    await h.close();
  });

  it('stops when an upload-session range fails, and sends nothing', async () => {
    const p = file('big.zip', zipBytes(UPLOAD_CHUNK_BYTES + 10));
    const s = mailbox({ chunkError: new Error('connection reset') });
    const h = await writeHarness(s.client);
    const r = await confirmed(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }] });
    expect(r.out).toMatchObject({ sent: false, draftId: 'new-1' });
    expect(String(r.out.warning)).toMatch(/big\.zip.*connection reset/);
    expect(s.writes().some((c) => c.path.endsWith('/send'))).toBe(false);
    await h.close();
  });

  it('does not send when Outlook\'s draft does not show a file', async () => {
    const p = file('notes.txt', 'x');
    const s = mailbox({ hideAtts: true });
    const h = await writeHarness(s.client);
    const r = await confirmed(h, 'outlook_send_message', { ...MSG, attachments: [{ path: p }] });
    expect(r.out).toMatchObject({ sent: false });
    expect(String(r.out.warning)).toMatch(/does not show notes\.txt/);
    await h.close();
  });

  it('reports a blob upload it could not delete, after a successful send', async () => {
    const key = `uploads/123e4567-e89b-42d3-a456-426614174000/${Buffer.from('a.txt').toString('base64url')}`;
    const store = {
      get: vi.fn(async () => ({ key, bytes: new Uint8Array(Buffer.from('hello')), contentType: 'text/plain' })),
      delete: vi.fn(async () => {
        throw new Error('gateway down');
      }),
    } as unknown as BlobStore;
    const s = mailbox();
    const h = await createTestHarness((srv: McpServer) => registerWriteTools(srv, s.client, { env: { MCP_DATA_DIR: '/d' }, store }));
    const r = await confirmed(h, 'outlook_send_message', { ...MSG, attachments: [{ blobKey: key }] });
    expect(r.out).toMatchObject({ sent: true, uploadsDeleted: [{ key, deleted: false, error: 'gateway down' }] });
    await h.close();
  });

  it('refuses a slot for a path-like filename', async () => {
    const store = { signPutUrl: vi.fn(() => ({ url: 'https://h/x', expiresAtMs: 1 })) } as unknown as BlobStore;
    const s = mailbox();
    const h = await createTestHarness((srv: McpServer) => registerWriteTools(srv, s.client, { env: {}, store }));
    const r = await call(h, 'outlook_upload_slots', { files: [{ filename: '../x.pdf' }] });
    expect(r.isError).toBe(true);
    expect(r.text).toMatch(/File 1/);
    await h.close();
  });

  it('create_draft reports a file that failed, keeping the draft', async () => {
    const p = file('notes.txt', 'x');
    const s = mailbox({ attachError: new Error('boom') });
    const h = await writeHarness(s.client);
    const r = await confirmed(h, 'outlook_create_draft', { ...MSG, attachments: [{ path: p }] });
    expect(r.out).toMatchObject({ created: true, Id: 'new-1' });
    expect(String(r.out.warning)).toMatch(/boom/);
    await h.close();
  });

  it('reply: a failed attach leaves the reply draft unsent', async () => {
    const p = file('notes.txt', 'x');
    const s = mailbox({ attachError: new Error('boom') });
    const h = await writeHarness(s.client);
    const r = await confirmed(h, 'outlook_reply', { messageId: 'm-1', mode: 'reply', comment: 'c', attachments: [{ path: p }] });
    expect(r.out).toMatchObject({ sent: false, drafted: true });
    expect(String(r.out.draftId)).toMatch(/^r-/);
    expect(s.writes().some((c) => c.path.endsWith('/send'))).toBe(false);
    await h.close();
  });

  it('update_draft: edits text and attaches in one call', async () => {
    const p = file('notes.txt', 'x');
    const s = mailbox();
    const h = await draftHarness(s.client);
    const r = await confirmed(h, 'outlook_update_draft', { id: 'd1', subject: 'New plan', attachments: [{ path: p }] });
    expect(r.out).toMatchObject({ updated: true, Subject: 'New plan', attachmentsAdded: [{ name: 'notes.txt' }] });
    expect(s.writes().map((c) => c.method)).toEqual(['PATCH', 'POST']);
    await h.close();
  });

  it('update_draft: a failed remove adds nothing, and a failed add is reported', async () => {
    const p = file('notes.txt', 'x');
    const s = mailbox({ draftAtts: [{ Id: 'a1', Name: 'old.pdf', Size: 1 }], deleteError: new Error('nope') });
    const h = await draftHarness(s.client);
    const r = await confirmed(h, 'outlook_update_draft', { id: 'd1', removeAttachments: ['old.pdf'], attachments: [{ path: p }] });
    expect(r.out).toMatchObject({ updated: false });
    expect(String(r.out.warning)).toMatch(/Removing old\.pdf failed/);
    expect(s.writes().some((c) => c.method === 'POST')).toBe(false);

    const t = mailbox({ attachError: new Error('boom') });
    const h2 = await draftHarness(t.client);
    const r2 = await confirmed(h2, 'outlook_update_draft', { id: 'd1', attachments: [{ path: p }] });
    expect(r2.out).toMatchObject({ updated: false });
    expect(String(r2.out.warning)).toMatch(/boom/);
    await h.close();
    await h2.close();
  });
});

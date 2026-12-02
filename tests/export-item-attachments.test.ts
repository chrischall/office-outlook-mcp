import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { McpToolError } from '@chrischall/mcp-utils';
import type { McpServer } from '@modelcontextprotocol/server';
import { registerExportTools } from '../src/tools/export.js';
import type { OutlookClient } from '../src/client.js';

/**
 * `outlook_export_messages` with `attachments: true` and an attached Outlook
 * item — a forwarded email, event or contact. The item has no ContentBytes;
 * its `/$value` is MIME (email), iCalendar (event) or vCard (contact), saved
 * as .eml / .ics / .vcf. Where `/$value` cannot be had, the item's JSON
 * (`$expand=…/Item`) is saved instead. Fictional fixtures only.
 */

const FILE = '#Microsoft.OutlookServices.FileAttachment';
const ITEM = '#Microsoft.OutlookServices.ItemAttachment';
const MB = 1024 * 1024;

// Exact bytes, CRLFs and a non-UTF-8 byte included, so any re-encoding shows.
const MIME = Buffer.concat([
  Buffer.from(
    'From: Sample Sender <sender@example.test>\r\nTo: reader@example.test\r\nSubject: Quarterly plan draft\r\n' +
      'MIME-Version: 1.0\r\nContent-Type: text/plain; charset=iso-8859-1\r\n\r\nPlan body caf',
  ),
  Buffer.from([0xe9]),
  Buffer.from('\r\n'),
]);
const ICS = 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nSUMMARY:Team offsite\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n';
const VCF = 'BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Sample Person\r\nEND:VCARD\r\n';
const XLSX = Buffer.from('PK\u0003\u0004fake-workbook-bytes');

type Att = Record<string, unknown>;
type Raw = { bytes: Uint8Array; contentType: string | null; api: 'v2.0' };

function setup(atts: Att[], raw: (attId: string) => Raw | Error, expanded: (attId: string) => Att | Error = () => new Error('no')) {
  const getRaw = vi.fn(async (path: string, _o?: { maxBytes: number }) => {
    const m = /^\/me\/messages\/id-1\/attachments\/([^/]+)\/\$value$/.exec(path);
    if (!m) throw new Error(`unexpected raw path ${path}`);
    const r = raw(decodeURIComponent(m[1]));
    if (r instanceof Error) throw r;
    return r;
  });
  const get = vi.fn(async (path: string, opts?: { query?: Record<string, unknown> }) => {
    if (path === '/me') return { EmailAddress: 'me@example.test' };
    if (path === '/me/MailboxSettings') return { TimeZone: 'UTC' };
    const one = /^\/me\/messages\/id-1\/attachments\/([^/]+)$/.exec(path);
    if (one) {
      const id = decodeURIComponent(one[1]);
      if (opts?.query?.$expand !== undefined) {
        const e = expanded(id);
        if (e instanceof Error) throw e;
        return e;
      }
      const att = atts.find((a) => a.Id === id);
      if (!att) throw Object.assign(new Error('Outlook 404'), { status: 404 });
      return att;
    }
    if (path === '/me/messages/id-1/attachments') {
      return { value: atts.map(({ ContentBytes: _b, ...meta }) => meta) };
    }
    return {
      value: [
        {
          Id: 'id-1',
          Subject: 'Re: Quarterly plan',
          ReceivedDateTime: '2026-01-01T00:01:00Z',
          HasAttachments: true,
          Body: { ContentType: 'Text', Content: 'see attached' },
        },
      ],
    };
  });
  const client = { get, getRaw, getAbsolute: vi.fn(), write: vi.fn() } as unknown as OutlookClient;
  return { client, get, getRaw };
}

const raw = (body: string | Buffer, contentType: string | null): Raw => ({
  bytes: new Uint8Array(Buffer.from(body)),
  contentType,
  api: 'v2.0',
});

type Entry = { id?: string; name?: string; kind?: string; path?: string; skipped?: string; item_type?: string; format?: string };
type Result = { location: string; files: { path?: string; name?: string }[]; counts: Record<string, number>; errors?: string[]; has_more?: boolean };

let root: string;
beforeEach(() => {
  root = mkdtempSync(join(tmpdir(), 'outlook-export-item-'));
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
});

async function exportInbox(client: OutlookClient) {
  const h = await createTestHarness((s: McpServer) =>
    registerExportTools(s, client, { env: { OUTLOOK_OUTPUT_DIR: root }, sleep: async () => {} }),
  );
  const res = await h.callTool('outlook_export_messages', { folder: 'inbox', attachments: true });
  await h.close();
  const out = parseToolResult<Result>(res);
  const part = out.files.find((f) => f.path?.endsWith('part-0001.jsonl'));
  const recs = part
    ? readFileSync(part.path!, 'utf8')
        .split('\n')
        .filter(Boolean)
        .map((l) => JSON.parse(l) as Record<string, unknown>)
        .slice(1)
    : [];
  const entries = (recs[0]?.attachments as Entry[] | undefined) ?? [];
  return { out, entries };
}

describe('export: attached Outlook items', () => {
  it('saves an attached email as .eml with the exact MIME bytes, named from its subject', async () => {
    const s = setup(
      [{ '@odata.type': ITEM, Id: 'i1', Name: 'Quarterly plan draft', ContentType: null, Size: 2048 }],
      () => raw(MIME, 'message/rfc822'),
    );
    const { out, entries } = await exportInbox(s.client);
    expect(out.counts).toEqual({ messages: 1, attachments: 1, attachments_skipped: 0 });
    expect(entries).toHaveLength(1);
    const [e] = entries;
    expect(e.skipped).toBeUndefined();
    expect(e).toMatchObject({ kind: 'item', item_type: 'message', format: 'eml' });
    expect(e.path).toMatch(/^attachments\/[0-9a-f]{8,}\/Quarterly plan draft\.eml$/);
    expect(readFileSync(join(out.location, e.path!)).equals(MIME)).toBe(true);
    // The attached email's own attachments stay inside the .eml: nothing is recursed into.
    expect(s.getRaw).toHaveBeenCalledTimes(1);
    expect(s.get.mock.calls.some(([p]) => String(p).includes('/attachments/i1/'))).toBe(false);
    // The cap travels with the request, so a huge body is never buffered.
    expect(s.getRaw.mock.calls[0][1]).toEqual({ maxBytes: 50 * MB });
  });

  it('saves an attached event as .ics', async () => {
    const s = setup([{ '@odata.type': ITEM, Id: 'i2', Name: 'Team offsite', Size: 300 }], () => raw(ICS, 'text/calendar'));
    const { out, entries } = await exportInbox(s.client);
    expect(out.counts).toMatchObject({ attachments: 1, attachments_skipped: 0 });
    expect(entries[0]).toMatchObject({ item_type: 'event', format: 'ics' });
    expect(entries[0].path).toMatch(/\/Team offsite\.ics$/);
    expect(readFileSync(join(out.location, entries[0].path!), 'utf8')).toBe(ICS);
  });

  it('saves an attached contact as .vcf, recognised by its content when the type is generic', async () => {
    const s = setup([{ '@odata.type': ITEM, Id: 'i3', Name: 'Sample Person', Size: 120 }], () => raw(VCF, 'application/octet-stream'));
    const { out, entries } = await exportInbox(s.client);
    expect(out.counts).toMatchObject({ attachments: 1, attachments_skipped: 0 });
    expect(entries[0]).toMatchObject({ item_type: 'contact', format: 'vcf' });
    expect(entries[0].path).toMatch(/\/Sample Person\.vcf$/);
    expect(readFileSync(join(out.location, entries[0].path!), 'utf8')).toBe(VCF);
  });

  it('falls back to the item as JSON when its raw content cannot be had', async () => {
    const item = { '@odata.type': '#Microsoft.OutlookServices.Contact', GivenName: 'Sample', Surname: 'Person' };
    const s = setup(
      [{ '@odata.type': ITEM, Id: 'i4', Name: 'Sample Person', Size: 120 }],
      () => Object.assign(new Error('Outlook 500'), { status: 500 }),
      () => ({ '@odata.type': ITEM, Id: 'i4', Name: 'Sample Person', Item: item }),
    );
    const { out, entries } = await exportInbox(s.client);
    expect(out.counts).toMatchObject({ attachments: 1, attachments_skipped: 0 });
    expect(entries[0]).toMatchObject({ item_type: 'contact', format: 'json' });
    expect(entries[0].path).toMatch(/\/Sample Person\.json$/);
    expect(JSON.parse(readFileSync(join(out.location, entries[0].path!), 'utf8'))).toEqual(item);
    const expand = s.get.mock.calls.find(([, o]) => (o as { query?: Record<string, unknown> })?.query?.$expand);
    expect((expand![1] as { query: Record<string, unknown> }).query.$expand).toBe('Microsoft.OutlookServices.ItemAttachment/Item');
  });

  it('saves a normal .xlsx file attachment exactly as before, without touching /$value', async () => {
    const s = setup(
      [{ '@odata.type': FILE, Id: 'f1', Name: 'budget.xlsx', ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', Size: XLSX.length, ContentBytes: XLSX.toString('base64') }],
      () => new Error('not called'),
    );
    const { out, entries } = await exportInbox(s.client);
    expect(out.counts).toEqual({ messages: 1, attachments: 1, attachments_skipped: 0 });
    expect(entries[0]).toMatchObject({ kind: 'file', name: 'budget.xlsx' });
    expect(entries[0]).not.toHaveProperty('item_type');
    expect(entries[0].path).toMatch(/^attachments\/[0-9a-f]{8,}\/budget\.xlsx$/);
    expect(readFileSync(join(out.location, entries[0].path!)).equals(XLSX)).toBe(true);
    expect(s.getRaw).not.toHaveBeenCalled();
  });

  it('still counts a real failure as skipped, with its reason', async () => {
    const s = setup(
      [{ '@odata.type': ITEM, Id: 'i5', Name: 'Broken item', Size: 100 }],
      () => Object.assign(new Error('Outlook 500 on $value'), { status: 500 }),
      () => Object.assign(new Error('Outlook 503 on expand'), { status: 503 }),
    );
    const { out, entries } = await exportInbox(s.client);
    expect(out.counts).toEqual({ messages: 1, attachments: 0, attachments_skipped: 1 });
    expect(out.errors).toBeUndefined();
    expect(entries[0].path).toBeUndefined();
    expect(entries[0].skipped).toMatch(/download failed/i);
    expect(entries[0].skipped).toMatch(/503/);
  });

  it('respects the 50 MB cap: an oversize item is never downloaded, and a body over the cap is refused', async () => {
    const big = setup([{ '@odata.type': ITEM, Id: 'i6', Name: 'Huge thread', Size: 60 * MB }], () => new Error('not called'));
    const first = await exportInbox(big.client);
    expect(first.out.counts).toMatchObject({ attachments: 0, attachments_skipped: 1 });
    expect(first.entries[0].skipped).toMatch(/too large.*50 MB/i);
    expect(big.getRaw).not.toHaveBeenCalled();

    // Outlook's Size understated it: the capped download refuses the body, and no JSON fallback is tried.
    const under = setup(
      [{ '@odata.type': ITEM, Id: 'i7', Name: 'Understated', Size: 10 }],
      () => new McpToolError('Outlook response too large', { kind: 'too_large' }),
    );
    const second = await exportInbox(under.client);
    expect(second.out.counts).toMatchObject({ attachments: 0, attachments_skipped: 1 });
    expect(second.entries[0].skipped).toMatch(/too large.*50 MB/i);
    expect(under.get.mock.calls.some(([, o]) => (o as { query?: Record<string, unknown> })?.query?.$expand)).toBe(false);
  });

  it('stops on a credential failure instead of falling back or marking the item skipped', async () => {
    const s = setup(
      [{ '@odata.type': ITEM, Id: 'i8', Name: 'Thread', Size: 100 }],
      () => new McpToolError('Outlook rejected the access token (401).', { status: 401, kind: 'credential_rejected' }),
    );
    const h = await createTestHarness((srv: McpServer) =>
      registerExportTools(srv, s.client, { env: { OUTLOOK_OUTPUT_DIR: root }, sleep: async () => {} }),
    );
    const res = await h.callTool('outlook_export_messages', { folder: 'inbox', attachments: true });
    await h.close();
    // Nothing was exported yet, so the refused credential is the answer itself.
    expect(res.isError).toBe(true);
    expect(JSON.stringify(res.content)).toMatch(/rejected the access token/);
    expect(s.getRaw).toHaveBeenCalledTimes(1);
    expect(s.get.mock.calls.some(([, o]) => (o as { query?: Record<string, unknown> })?.query?.$expand)).toBe(false);
  });

  it('gives an unnamed item a name, and does not double an extension already there', async () => {
    const s = setup(
      [
        { '@odata.type': ITEM, Id: 'i9', Size: 100 },
        { '@odata.type': ITEM, Id: 'i10', Name: 'saved.eml', Size: 100 },
      ],
      () => raw(MIME, 'message/rfc822'),
    );
    const { entries } = await exportInbox(s.client);
    expect(entries[0].path).toMatch(/\/attached-item\.eml$/);
    expect(entries[1].path).toMatch(/\/saved\.eml$/);
  });
});

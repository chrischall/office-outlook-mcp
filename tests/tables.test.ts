import { describe, expect, it, vi } from 'vitest';
import { callConfirmed, createTestHarness } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { renderTable, type TableSpec } from '../src/tools/_table.js';
import { registerWriteTools } from '../src/tools/writes.js';
import { registerDraftTools } from '../src/tools/drafts.js';
import type { OutlookClient } from '../src/client.js';

const spec: TableSpec = {
  headers: ['Rank', 'Epic', 'Owner'],
  rows: [
    ['1', { text: 'DATA-12', href: 'https://jira.example.test/DATA-12' }, 'ana'],
    ['2', { text: 'Backfill <b>', color: '#c00000' }, 'bo'],
    ['3', 'Short row'],
  ],
  colspanRows: [
    { afterRow: 0, text: 'Committed', color: 'green' },
    { afterRow: 2, text: '--- cut line ---', color: 'red' },
  ],
};

describe('renderTable', () => {
  const html = renderTable(spec);

  it('is a real table with a th header row', () => {
    expect(html).toMatch(/^<table[^>]*><thead><tr>(<th[^>]*>[^<]*<\/th>){3}<\/tr><\/thead><tbody>/);
    expect(html).toContain('>Rank</th>');
    expect(html.match(/<th /g)).toHaveLength(3);
  });

  it('puts colspan rows where afterRow says and spans every column', () => {
    const rows = html.match(/<tr>.*?<\/tr>/g) as string[];
    // header, divider(0), row1, row2, divider(2), row3
    expect(rows).toHaveLength(6);
    expect(rows[1]).toMatch(/colspan="3".*Committed/);
    expect(rows[4]).toMatch(/colspan="3".*cut line/);
    expect(rows[2]).toContain('DATA-12');
    expect(rows[5]).toContain('Short row');
  });

  it('renders links and colours, escapes text, and pads a short row', () => {
    expect(html).toContain('<a href="https://jira.example.test/DATA-12">DATA-12</a>');
    expect(html).toContain('color:#c00000');
    expect(html).toContain('Backfill &lt;b&gt;');
    expect(html).not.toContain('<b>');
    const last = (html.match(/<tr>.*?<\/tr>/g) as string[])[5] as string;
    expect(last.match(/<td/g)).toHaveLength(3);
  });

  it('emits only the allow-listed tags, attributes and style properties', () => {
    const tags = new Set([...html.matchAll(/<\/?([a-z0-9]+)/g)].map((m) => m[1]));
    expect([...tags].sort()).toEqual(['a', 'table', 'tbody', 'td', 'th', 'thead', 'tr']);
    const attrs = new Set([...html.matchAll(/ ([a-z-]+)="/g)].map((m) => m[1]));
    expect([...attrs].sort()).toEqual(['colspan', 'href', 'style']);
    const props = new Set([...html.matchAll(/style="([^"]*)"/g)].flatMap((m) => (m[1] as string).split(';').filter(Boolean).map((d) => d.split(':')[0])));
    for (const p of props) expect(['border-collapse', 'border', 'padding', 'text-align', 'color', 'background-color']).toContain(p);
  });

  it('refuses a colour that could carry other CSS, a non-http link, a too-long row and a stray divider', () => {
    const base = { headers: ['A'], rows: [['x']] };
    expect(() => renderTable({ ...base, rows: [[{ text: 'x', color: 'red;position:fixed' }]] })).toThrow(/not a colour/);
    expect(() => renderTable({ ...base, rows: [[{ text: 'x', color: 'url(javascript:1)' }]] })).toThrow(/not a colour/);
    expect(() => renderTable({ ...base, rows: [[{ text: 'x', href: 'javascript:alert(1)' }]] })).toThrow(/http/);
    expect(() => renderTable({ ...base, rows: [['x', 'y']] })).toThrow(/2 cells but there are 1 headers/);
    expect(() => renderTable({ ...base, colspanRows: [{ afterRow: 5, text: 't' }] })).toThrow(/afterRow 5/);
  });
});

type Rec = Record<string, unknown>;
const HTML_IN =
  '<table style="border-collapse:collapse"><tr><th style="background-color:#eee">H</th></tr>' +
  '<tr><td colspan="2" style="color:red"><strong>x</strong></td></tr></table>';

function stub() {
  const calls: { method: string; path: string; body?: unknown }[] = [];
  const get = vi.fn(async (path: string) => {
    if (path.includes('/me/messages/')) return { Id: 'd-1', IsDraft: true, Subject: 's', Body: { ContentType: 'HTML', Content: '<p>old</p>' }, ToRecipients: [], CcRecipients: [], BccRecipients: [] };
    return { Id: 'm-1', Subject: 's', ToRecipients: [], CcRecipients: [], ReplyTo: [] };
  });
  const write = vi.fn(async (method: string, path: string, body?: unknown) => {
    calls.push({ method, path, body });
    if (/\/create(reply|replyall|forward)$/.test(path)) return { Id: 'd-1', Body: { ContentType: 'HTML', Content: '<html><body><div>quoted</div></body></html>' } };
    if (method === 'PATCH') return { Id: 'd-1', ...(body as Rec) };
    if (path === '/me/messages') return { Id: 'new-1' };
    return undefined;
  });
  return { client: { get, write } as unknown as OutlookClient, calls };
}
const tools = (client: OutlookClient) =>
  createTestHarness((s: McpServer) => {
    registerWriteTools(s, client);
    registerDraftTools(s, client);
  });
const bodyOf = (b: unknown) => ((b as { Message?: { Body: Rec }; Body?: Rec }).Message?.Body ?? (b as { Body: Rec }).Body) as { ContentType: string; Content: string };

describe('format "html" keeps tables, inline colours and colspan, verbatim', () => {
  it('on send, draft, update_draft and reply', async () => {
    const { client, calls } = stub();
    const h = await tools(client);
    await callConfirmed(h, 'outlook_send_message', { to: ['a@example.test'], subject: 's', body: HTML_IN, format: 'html' });
    await h.callTool('outlook_create_draft', { to: ['a@example.test'], subject: 's', body: HTML_IN, format: 'html' });
    await callConfirmed(h, 'outlook_update_draft', { id: 'd-1', body: HTML_IN, format: 'html' });
    await callConfirmed(h, 'outlook_reply', { messageId: 'm-1', mode: 'reply', comment: HTML_IN, format: 'html' });
    const withTable = calls.filter((c) => JSON.stringify(c.body ?? '').includes('colspan'));
    expect(withTable.length).toBeGreaterThanOrEqual(4);
    for (const c of withTable) {
      expect(bodyOf(c.body).ContentType).toBe('HTML');
      expect(bodyOf(c.body).Content).toContain(HTML_IN);
    }
    await h.close();
  });
});

describe('the table parameter', () => {
  const table = { headers: ['A', 'B'], rows: [['1', { text: 'two', color: 'red' }]], colspanRows: [{ afterRow: 1, text: 'end' }] };

  it('outlook_send_message appends it after the body, as HTML', async () => {
    const { client, calls } = stub();
    const h = await tools(client);
    await callConfirmed(h, 'outlook_send_message', { to: ['a@example.test'], subject: 's', body: 'Ranked list <b>', table });
    const b = bodyOf(calls[0]?.body);
    expect(b.ContentType).toBe('HTML');
    expect(b.Content.startsWith('<p>Ranked list &lt;b&gt;</p><table')).toBe(true);
    expect(b.Content).toContain('<th ');
    expect(b.Content).toContain('colspan="2"');
    await h.close();
  });

  it('puts markdown above it, and works on create_draft', async () => {
    const { client, calls } = stub();
    const h = await tools(client);
    await h.callTool('outlook_create_draft', { subject: 's', body: '**Hi**', format: 'markdown', table });
    const b = bodyOf(calls[0]?.body);
    expect(b.Content).toMatch(/^<p><strong>Hi<\/strong><\/p><table/);
    await h.close();
  });

  it('update_draft takes a table with or without a body', async () => {
    const { client, calls } = stub();
    const h = await tools(client);
    await callConfirmed(h, 'outlook_update_draft', { id: 'd-1', table });
    const b = bodyOf(calls.find((c) => c.method === 'PATCH')?.body);
    expect(b.ContentType).toBe('HTML');
    expect(b.Content.startsWith('<table')).toBe(true);
    await h.close();
  });

  it('outlook_reply writes the comment then the table above the quoted original', async () => {
    const { client, calls } = stub();
    const h = await tools(client);
    await h.callTool('outlook_reply', { messageId: 'm-1', mode: 'reply', comment: 'See below', table, draftOnly: true });
    const patch = calls.find((c) => c.method === 'PATCH');
    const b = bodyOf(patch?.body);
    expect(b.Content).toMatch(/See below.*<table.*<\/table>.*quoted/s);
    await h.close();
  });

  it('is rejected, naming the problem, when a cell has a bad colour', async () => {
    const { client } = stub();
    const h = await tools(client);
    const r = await h.callTool('outlook_send_message', {
      to: ['a@example.test'],
      subject: 's',
      body: 'x',
      table: { headers: ['A'], rows: [[{ text: 'x', color: 'red;x:y' }]] },
    });
    expect(JSON.stringify(r)).toMatch(/not a colour/);
    await h.close();
  });
});

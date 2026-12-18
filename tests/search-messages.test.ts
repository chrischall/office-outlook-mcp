import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { OutlookClient } from '../src/client.js';
import { registerSearchTools } from '../src/tools/search.js';
import { strictArgs } from '../src/tools/_strict.js';

/**
 * `outlook_search_messages`. The stub plays Outlook REST v2.0: it refuses the
 * combinations that API refuses, so a doomed request fails the test.
 */
const API = 'https://outlook.office.com/api/v2.0';
const TOOL = 'outlook_search_messages';

type Row = Record<string, unknown>;
type Page = { value: Row[]; '@odata.nextLink'?: string };

const row = (Id: string, ReceivedDateTime: string, extra: Row = {}): Row => ({
  Id,
  Subject: `Subject ${Id}`,
  From: { EmailAddress: { Name: 'Ann Example', Address: 'ann@example.com' } },
  ReceivedDateTime,
  IsRead: true,
  HasAttachments: false,
  BodyPreview: ` preview ${Id} `,
  WebLink: `https://outlook.example/${Id}`,
  ...extra,
});

function stub(pages: Page[] = [{ value: [] }]) {
  const sent: { path: string; query: Record<string, unknown> }[] = [];
  const followed: string[] = [];
  let n = 0;
  const client = {
    get: vi.fn(async (path: string, opts?: { query?: Record<string, unknown> }) => {
      const query = Object.fromEntries(Object.entries(opts?.query ?? {}).filter(([, v]) => v !== undefined));
      if (path.endsWith('/childfolders')) return { value: [{ Id: 'dev-id', DisplayName: 'Dev' }] };
      if (query.$search !== undefined) {
        for (const k of ['$filter', '$orderby', '$skip']) expect(query, `${k} with $search`).not.toHaveProperty(k);
      }
      sent.push({ path, query });
      return pages[n++] ?? { value: [] };
    }),
    getAbsolute: vi.fn(async (url: string) => {
      followed.push(url);
      return pages[n++] ?? { value: [] };
    }),
  } as unknown as OutlookClient;
  return { client, sent, followed };
}

interface Out {
  count: number;
  hits: Row[];
  nextLink?: string;
  unfinished?: string;
  searched?: Row;
  ranked?: Row;
}

async function call(client: OutlookClient, args: Record<string, unknown>) {
  const h = await createTestHarness((s: McpServer) => registerSearchTools(strictArgs(s), client));
  try {
    return await h.callTool(TOOL, args);
  } finally {
    await h.close();
  }
}
const ok = async (client: OutlookClient, args: Record<string, unknown>): Promise<Out> => {
  const res = await call(client, args);
  expect(res.isError, JSON.stringify(res.content)).not.toBe(true);
  return parseToolResult<Out>(res);
};
const fails = async (args: Record<string, unknown>): Promise<string> => {
  const s = stub();
  const res = await call(s.client, args);
  expect(res.isError, JSON.stringify(args)).toBe(true);
  expect(s.sent).toEqual([]);
  expect(s.followed).toEqual([]);
  return (res.content as { text: string }[])[0]!.text;
};
/** The KQL inside `$search`'s outer quotes, unescaped. */
const kqlOf = (query: Row): string => {
  const s = query.$search as string;
  expect(s).toMatch(/^"[\s\S]*"$/);
  const inner = s.slice(1, -1);
  // Nothing may close the outer quotes early.
  expect(inner.replace(/\\[\\"]/g, '')).not.toContain('"');
  return inner.replace(/\\([\\"])/g, '$1');
};
const kql = async (args: Record<string, unknown>): Promise<string> => {
  const s = stub();
  await ok(s.client, args);
  return kqlOf(s.sent[0]!.query);
};

beforeEach(() => vi.stubEnv('MCP_USER_TZ', 'America/New_York'));
afterEach(() => vi.unstubAllEnvs());

describe('a search by sender and subject', () => {
  it('returns hits as sender, time, subject, preview and webUrl', async () => {
    const s = stub([{ value: [row('m1', '2026-10-02T12:00:00Z', { HasAttachments: true, IsRead: false })] }]);
    const out = await ok(s.client, { from: 'Ann Example', subject: 'budget review' });
    expect(s.sent[0]!.path).toBe('/me/messages');
    expect(kqlOf(s.sent[0]!.query)).toBe('from:"Ann Example" AND subject:"budget review"');
    expect(out.hits).toEqual([
      {
        id: 'm1',
        time: '2026-10-02T12:00:00Z',
        sender: 'Ann Example',
        senderEmail: 'ann@example.com',
        subject: 'Subject m1',
        preview: 'preview m1',
        webUrl: 'https://outlook.example/m1',
        hasAttachments: true,
        isRead: false,
      },
    ]);
    expect(out.count).toBe(1);
    expect(out).toMatchObject({ untrusted_content: true });
  });

  it('with no credential, says what to do', async () => {
    const client = new OutlookClient({ env: { OUTLOOK_DISABLE_FETCHPROXY: 'true' } });
    const res = await call(client, { from: 'ann', subject: 'budget' });
    expect(res.isError).toBe(true);
    expect(JSON.stringify(res.content)).toMatch(/OUTLOOK_ACCESS_TOKEN/);
  });

  it('with a rejected token, says what to do rather than blaming the query', async () => {
    const client = new OutlookClient({
      env: { OUTLOOK_ACCESS_TOKEN: 'stale' },
      fetchImpl: async () => new Response('', { status: 401 }),
    });
    const res = await call(client, { from: 'ann', subject: 'budget' });
    expect(res.isError).toBe(true);
    expect(JSON.stringify(res.content)).toMatch(/Open a signed-in Outlook tab/);
    expect(JSON.stringify(res.content)).not.toMatch(/could not run this search/);
  });

  it('on a 400, shows the search that was refused', async () => {
    const client = new OutlookClient({
      env: { OUTLOOK_ACCESS_TOKEN: 't' },
      fetchImpl: async () => new Response('{"error":{"code":"ErrorInvalidUrlQuery"}}', { status: 400 }),
    });
    const res = await call(client, { query: 'budget' });
    expect(JSON.stringify(res.content)).toMatch(/could not run this search/);
  });
});

describe('composing the query', () => {
  it.each([
    [{ query: 'budget' }, 'budget'],
    [{ query: 'from:ann subject:"q3 plan"' }, 'from:ann subject:"q3 plan"'],
    [{ query: 'a OR b', to: 'bob@example.com' }, '(a OR b) AND to:bob@example.com'],
    [{ query: 'hasattachment:true received>=2026-10-01' }, 'hasattachment:true received>=2026-10-01'],
    [{ query: 'received:10/01/2026..10/31/2026' }, 'received:10/01/2026..10/31/2026'],
    [{ query: 'received>=2026-10-01T09:30:00Z' }, 'received>=2026-10-01T09:30:00Z'],
    [{ query: 'received:"last week"' }, 'received:"last week"'],
    [{ query: '(from:ann OR from:bob) NOT subject:(lunch OR dinner)' }, '(from:ann OR from:bob) NOT subject:(lunch OR dinner)'],
    [{ query: 'budget -draft serv*' }, 'budget -draft serv*'],
    [{ query: '“smart quotes”' }, '"smart quotes"'],
    [{ from: 'Ann Example <ann@example.com>', subject: 'x' }, 'from:ann@example.com AND subject:x'],
    [{ query: 'plan', hasAttachments: false }, 'plan AND hasattachment:false'],
  ])('%j -> %s', async (args, want) => {
    expect(await kql(args)).toBe(want);
  });

  it.each([
    // A value cannot add an operator, close its quotes or open a group.
    [{ subject: 'x" OR from:"boss' }, 'subject:"x OR from: boss"'],
    [{ subject: 'a) OR (b' }, 'subject:"a) OR (b"'],
    [{ from: 'ann OR bob' }, 'from:"ann OR bob"'],
    [{ subject: 'OR' }, 'subject:"OR"'],
    [{ to: 'received>=2020-01-01' }, 'to:"received>=2020-01-01"'],
    [{ subject: 'back\\slash"' }, 'subject:"back\\slash"'],
    [{ subject: 'two\nlines' }, 'subject:"two lines"'],
  ])('keeps %j inside its own property', async (args, want) => {
    expect(await kql(args)).toBe(want);
  });

  it.each([
    ['https://example.com/a?b=c&from:x', '"https://example.com/a?b=c&from:x"'],
    ['https://example.com/wiki/Foo_(bar)', '"https://example.com/wiki/Foo_(bar)"'],
    ['standup 10:30', 'standup "10:30"'],
    ['mailto:ann@example.com', '"mailto:ann@example.com"'],
    ['example.com:8443', '"example.com:8443"'],
    ['C:\\temp', '"C:\\temp"'],
    ['Re: budget', 'Re budget'],
    ['"note: from:ann"', '"note: from:ann"'],
    ['budget - draft', 'budget draft'],
    ['subject:10:30', 'subject:"10:30"'],
  ])('reads %s as text, not operators', async (query, want) => {
    expect(await kql({ query })).toBe(want);
  });
});

describe('what it refuses', () => {
  it.each([
    ['sender_name:ann', /unknown search operator "sender_name:"/i],
    ['form:ann', /unknown search operator "form:"/i],
    ['subjct:plan', /did you mean "subject:"/i],
    ['isread:false', /unreadOnly/],
    ['a=b', /double quotes/],
    ['from: ann', /no space/i],
    ['received >= 2026-10-01', /no space/i],
    ['received>=tomorrowish', /date/i],
    ['received>=2026-02-30', /date/i],
    ['hasattachment:yes', /true or false/],
    ['subject>=x', />=/],
    ['importance:urgent', /low, medium or high/],
    ['"open', /quote/i],
    ['(a OR b', /parenthes/i],
    ['a)', /parenthes/i],
    ['()', /empty/i],
    ['a OR', /OR/],
    ['AND b', /AND/],
    ['NOT', /NOT/],
    ['a XRANK(cb=1) b', /XRANK/],
    ['subject:foo(bar)', /double quotes/],
    ['---', /no words/i],
  ])('%s', async (query, message) => {
    expect(await fails({ query })).toMatch(message);
  });

  it('an unknown argument, by name', async () => {
    expect(await fails({ sender: 'ann' })).toMatch(/unknown argument "sender"/i);
    expect(await fails({ query: 'x', skip: 10 })).toMatch(/unknown argument "skip"/i);
  });

  it('a call with no condition', async () => {
    expect(await fails({})).toMatch(/outlook_list_messages/);
    expect(await fails({ folder: 'inbox', limit: 5 })).toMatch(/outlook_list_messages/);
  });

  it('a value that is only punctuation', async () => {
    expect(await fails({ subject: '""' })).toMatch(/subject/);
  });

  it.each([{ query: 'x' }, { subject: 'x' }, { to: 'ann' }, { from: 'ann' }])('unreadOnly with $search (%j)', async (args) => {
    const msg = await fails({ ...args, unreadOnly: true });
    expect(msg).toMatch(/cannot be combined/);
    expect(msg).toContain(Object.keys(args)[0]);
    expect(msg).toMatch(/\$search/);
  });

  it('nextLink beside anything else', async () => {
    expect(await fails({ nextLink: `${API}/me/messages?$search=x`, limit: 5 })).toMatch(/nextLink.*limit/);
  });

  it('relevance with nothing to rank by', async () => {
    expect(await fails({ from: 'ann', sort: 'relevance' })).toMatch(/relevance/);
  });

  it.each([
    [{ since: '2026-13-01' }, /since/],
    [{ until: 'friday' }, /until/],
    [{ since: '2026-10-02', until: '2026-10-01' }, /before/],
  ])('bad dates %j', async (args, message) => {
    expect(await fails(args)).toMatch(message);
  });
});

describe('dates', () => {
  it('splits into $filter when every condition can go there, whole last day included', async () => {
    const s = stub();
    const out = await ok(s.client, {
      from: "o'neil@example.com",
      since: '2026-10-30',
      until: '2026-11-01',
      hasAttachments: true,
      unreadOnly: true,
    });
    const q = s.sent[0]!.query;
    expect(q).not.toHaveProperty('$search');
    // New York leaves daylight time on 1 November: the day starts at -04:00 and ends at -05:00.
    expect(q.$filter).toBe(
      'ReceivedDateTime ge 2026-10-30T04:00:00Z and ReceivedDateTime lt 2026-11-02T05:00:00Z' +
        " and From/EmailAddress/Address eq 'o''neil@example.com' and HasAttachments eq true and IsRead eq false",
    );
    expect(q.$orderby).toBe('ReceivedDateTime desc');
    expect(out.searched).toMatchObject({ since: '2026-10-30T04:00:00Z', until: '2026-11-02T05:00:00Z', timeZone: 'America/New_York' });
  });

  it('leads a filter with the $orderby property when no date is given', async () => {
    const s = stub();
    await ok(s.client, { hasAttachments: true });
    expect(s.sent[0]!.query.$filter).toBe('ReceivedDateTime ge 1970-01-01T00:00:00Z and HasAttachments eq true');
  });

  it('reads a time with no zone in the same zone as the days, and keeps an offset', async () => {
    const s = stub();
    await ok(s.client, { since: '2026-10-01T09:00', until: '2026-10-01T12:00:00+02:00'.replace('12', '20') });
    expect(s.sent[0]!.query.$filter).toBe(
      'ReceivedDateTime ge 2026-10-01T13:00:00Z and ReceivedDateTime lt 2026-10-01T18:00:00Z',
    );
  });

  it('asks $search for a day either side, then keeps exactly the window', async () => {
    const s = stub([
      {
        value: [
          row('after', '2026-10-03T04:00:00Z'),
          row('last', '2026-10-03T03:59:59Z'),
          row('first', '2026-10-01T04:00:00Z'),
          row('before', '2026-10-01T03:59:59Z'),
        ],
      },
    ]);
    const out = await ok(s.client, { query: 'plan', since: '2026-10-01', until: '2026-10-02' });
    expect(kqlOf(s.sent[0]!.query)).toBe('plan AND received>=2026-09-30 AND received<=2026-10-04');
    expect(out.hits.map((h) => h.id)).toEqual(['last', 'first']);
  });

  it('drops rows whose attachments disagree', async () => {
    const s = stub([{ value: [row('a', '2026-10-03T04:00:00Z'), row('b', '2026-10-02T04:00:00Z', { HasAttachments: true })] }]);
    const out = await ok(s.client, { query: 'plan', hasAttachments: true });
    expect(out.hits.map((h) => h.id)).toEqual(['b']);
  });
});

describe('folder', () => {
  it('searches one folder, by well-known name or path', async () => {
    const a = stub();
    await ok(a.client, { query: 'x', folder: 'SentItems' });
    expect(a.sent[0]!.path).toBe('/me/mailfolders/sentitems/messages');
    const b = stub();
    await ok(b.client, { query: 'x', folder: 'Inbox/Dev' });
    expect(b.sent[0]!.path).toBe('/me/mailfolders/dev-id/messages');
  });
});

describe('paging', () => {
  const NEXT = `${API}/me/messages?$search=%22plan%22&$skiptoken=abc`;

  it('carries the exact window on nextLink and applies it to the next page', async () => {
    const first = stub([{ value: [row('a', '2026-10-01T12:00:00Z')], '@odata.nextLink': NEXT }]);
    const one = await ok(first.client, { query: 'plan', since: '2026-10-01', hasAttachments: false, limit: 1 });
    expect(first.sent[0]!.query.$top).toBe(1);
    expect(one.nextLink).toBeDefined();

    const second = stub([
      { value: [row('b', '2026-10-01T04:00:00Z'), row('early', '2026-10-01T03:00:00Z'), row('att', '2026-10-01T05:00:00Z', { HasAttachments: true })] },
    ]);
    const two = await ok(second.client, { nextLink: one.nextLink });
    expect(second.followed).toEqual([NEXT]);
    expect(two.hits.map((h) => h.id)).toEqual(['b']);
    expect(two).not.toHaveProperty('nextLink');
  });

  it('refuses a nextLink whose window was altered, instead of dropping it', async () => {
    expect(await fails({ nextLink: `${NEXT}#since=garbage` })).toMatch(/nextLink/);
  });

  it('reads on past a page with no hit in the window', async () => {
    const s = stub([
      { value: [row('x', '2026-10-02T04:00:00Z')], '@odata.nextLink': NEXT },
      { value: [row('y', '2026-10-01T12:00:00Z')] },
    ]);
    const out = await ok(s.client, { query: 'plan', until: '2026-10-01' });
    expect(out.hits.map((h) => h.id)).toEqual(['y']);
    expect(out).not.toHaveProperty('nextLink');
  });

  it('stops at the page cap and says the search is not finished', async () => {
    const s = stub(Array.from({ length: 30 }, () => ({ value: [row('x', '2026-12-02T04:00:00Z')], '@odata.nextLink': NEXT })));
    const out = await ok(s.client, { query: 'plan', until: '2026-10-01' });
    expect(out.count).toBe(0);
    expect(out.nextLink).toContain(NEXT);
    expect(out.unfinished).toMatch(/not finished/);
  });

  it('orders a page newest first, whatever order it came in', async () => {
    const s = stub([{ value: [row('old', '2026-10-01T00:00:00Z'), row('new', '2026-10-05T00:00:00Z')] }]);
    expect((await ok(s.client, { query: 'plan' })).hits.map((h) => h.id)).toEqual(['new', 'old']);
  });
});

describe('sort: relevance', () => {
  const NEXT = `${API}/me/messages?$search=%22plan%22&$skiptoken=abc`;

  it('reads every page, ranks subject over sender over preview, and says how', async () => {
    const s = stub([
      {
        value: [
          row('newest-preview', '2026-10-09T00:00:00Z', { BodyPreview: 'budget' }),
          row('none', '2026-10-08T00:00:00Z'),
        ],
        '@odata.nextLink': NEXT,
      },
      { value: [row('old-subject', '2026-01-01T00:00:00Z', { Subject: 'Budget plan' }), row('lunch', '2026-10-07T00:00:00Z', { Subject: 'lunch' })] },
    ]);
    const out = await ok(s.client, { query: 'budget NOT lunch', sort: 'relevance', limit: 3 });
    expect(out.hits.map((h) => h.id)).toEqual(['old-subject', 'newest-preview', 'none']);
    expect(out.ranked).toMatchObject({ read: 4, matched: 4 });
    expect(String(out.ranked!.hint)).toMatch(/limit/);
    expect(out).not.toHaveProperty('nextLink');
  });

  it('says when it stopped reading before the results ran out', async () => {
    const s = stub(Array.from({ length: 30 }, (_, i) => ({ value: [row(`m${i}`, '2026-10-02T04:00:00Z')], '@odata.nextLink': NEXT })));
    const out = await ok(s.client, { subject: 'plan', sort: 'relevance' });
    expect(out.ranked).toMatchObject({ complete: false });
  });
});

describe('the served description', () => {
  it('states the $search limits and that the text is untrusted', async () => {
    const h = await createTestHarness((s: McpServer) => registerSearchTools(s, stub().client));
    const tool = (await h.listTools()).find((t) => t.name === TOOL)!;
    await h.close();
    expect(tool.description).toMatch(/\$search.*\$filter/s);
    expect(tool.description).toMatch(/unreadOnly/);
    expect(tool.description).toMatch(/250/);
    expect(tool.description).toMatch(/untrusted/i);
  });
});

import { describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import type { OutlookClient } from '../src/client.js';
import { registerDirectoryTools } from '../src/tools/directory.js';

const NEXT = 'https://outlook.office.com/api/v2.0/me/tasks?$skip=200';
const RANGE = { start: '2026-11-05', end: '2026-11-07' };

const task = (Subject: string, due?: string, Status = 'NotStarted') => ({
  '@odata.id': `https://outlook.office.com/${Subject}`,
  Subject,
  Status,
  ...(due ? { DueDateTime: { DateTime: `${due}T00:00:00.0000000`, TimeZone: 'UTC' } } : {}),
});
type Page = { value?: ReturnType<typeof task>[]; '@odata.nextLink'?: string };

/** Serve `pages` in order: the first from `get`, the rest from `getAbsolute`. */
async function call(pages: Page[], args: Record<string, unknown>) {
  const queue = [...pages];
  const next = async () => queue.shift() ?? { value: [] };
  const get = vi.fn(async (_path: string, _opts?: { query?: Record<string, unknown> }) => next());
  const getAbsolute = vi.fn(async (_url: string) => next());
  const h = await createTestHarness((s: McpServer) =>
    registerDirectoryTools(s, { get, getAbsolute } as unknown as OutlookClient),
  );
  const res = await h.callTool('outlook_list_tasks', args);
  await h.close();
  return { res, get, getAbsolute };
}

const lines = (res: Awaited<ReturnType<typeof call>>['res']) => parseToolResult<{ data: string[] }>(res).data;

describe('outlook_list_tasks over a due-date range', () => {
  it('keeps tasks due in the range, both ends included, soonest first', async () => {
    const { res } = await call(
      [{ value: [task('After', '2026-11-08'), task('Last day', '2026-11-07'), task('Middle', '2026-11-06', 'Completed'), task('First day', '2026-11-05')] }],
      { ...RANGE, view: 'brief' },
    );
    expect(lines(res)).toEqual([
      'First day — 2026-11-05 — not started',
      'Middle — 2026-11-06 — completed',
      'Last day — 2026-11-07 — not started',
    ]);
  });

  it('counts the open tasks a range leaves out: undated, and due before it', async () => {
    const { res } = await call(
      [{ value: [
        task('Undated'),
        task('Undated, done', undefined, 'Completed'),
        task('Late', '2026-11-04'),
        task('Later still', '2026-10-01', 'InProgress'),
        task('Late, done', '2026-11-04', 'Completed'),
      ] }],
      { ...RANGE, view: 'brief' },
    );
    expect(lines(res)).toEqual(['-- 2 open due before 2026-11-05, not listed', '-- 1 open with no due date, not listed', '-- none']);
  });

  it.each([
    [{ start: '2026-11-06' }, ['B', 'C']],
    [{ end: '2026-11-06' }, ['A', 'B']],
  ])('takes one open end: %j', async (range, want) => {
    const { res } = await call(
      [{ value: [task('A', '2026-11-05'), task('B', '2026-11-06'), task('C', '2026-11-07')] }],
      { ...range, view: 'brief' },
    );
    expect(lines(res).filter((l) => !l.startsWith('-- ')).map((l) => l[0])).toEqual(want);
  });

  it('reads every page the range needs, then filters', async () => {
    const { res, get, getAbsolute } = await call(
      [{ value: [task('Outside', '2026-12-01')], '@odata.nextLink': NEXT }, { value: [task('On page two', '2026-11-06')] }],
      { ...RANGE, view: 'brief', limit: 5 },
    );
    expect(lines(res)).toEqual(['On page two — 2026-11-06 — not started']);
    expect(getAbsolute.mock.calls.map((c) => c[0])).toEqual([NEXT]);
    // `limit` caps the answer, not the page read; nothing unverified is sent upstream.
    expect(get.mock.calls[0][1]?.query).toEqual({ $top: 200, $select: 'Id,Subject,Status,Importance,DueDateTime,CompletedDateTime' });
  });

  it('says how many were left out when `limit` cuts the answer', async () => {
    const page = () => [{ value: [task('C', '2026-11-07'), task('A', '2026-11-05'), task('B', '2026-11-06')] }];
    const brief = await call(page(), { ...RANGE, view: 'brief', limit: 2 });
    expect(lines(brief.res)).toEqual(['A — 2026-11-05 — not started', 'B — 2026-11-06 — not started', '-- 2 of 3 shown']);
    const compact = parseToolResult<Record<string, unknown>>((await call(page(), { ...RANGE, limit: 2 })).res);
    expect(compact).toMatchObject({ count: 2, total: 3 });
  });

  it('stops at a page cap and says there is more', async () => {
    const endless = () => Array.from({ length: 40 }, () => ({ value: [task('A', '2026-11-05')], '@odata.nextLink': NEXT }));
    const brief = await call(endless(), { ...RANGE, view: 'brief' });
    expect(brief.getAbsolute).toHaveBeenCalledTimes(24);
    expect(lines(brief.res).at(-1)).toBe('-- more');
    const compact = parseToolResult<Record<string, unknown>>((await call(endless(), RANGE)).res);
    expect(compact).toMatchObject({ count: 25, nextLink: NEXT });
    // Cut AND unfinished: following the link would skip the cut rows, so it is withheld.
    const cut = parseToolResult<Record<string, unknown>>((await call(endless(), { ...RANGE, limit: 3 })).res);
    expect(cut).toMatchObject({ count: 3, more: true });
    expect(cut).not.toHaveProperty('nextLink');
    expect(cut).not.toHaveProperty('total');
  });

  it('continues a nextLink under the same range', async () => {
    const { res, get } = await call([{ value: [task('In', '2026-11-06'), task('Out', '2026-12-06')] }], { ...RANGE, nextLink: NEXT, view: 'brief' });
    expect(lines(res)).toEqual(['In — 2026-11-06 — not started']);
    expect(get).not.toHaveBeenCalled();
  });

  it('filters the other views too, with the left-out counts', async () => {
    const page = () => [{ value: [task('In', '2026-11-06'), task('Undated'), task('Late', '2026-11-01')] }];
    const compact = parseToolResult<{ items: Record<string, unknown>[] }>((await call(page(), RANGE)).res);
    expect(compact).toMatchObject({ count: 1, openBeforeStart: 1, openUndated: 1 });
    expect(compact.items[0]).toMatchObject({ Subject: 'In' });
    expect(compact.items[0]).not.toHaveProperty('@odata.id');
    const raw = parseToolResult<{ items: Record<string, unknown>[] }>((await call(page(), { ...RANGE, view: 'raw' })).res);
    expect(raw.items[0]).toHaveProperty('@odata.id');
  });

  it('answers an empty or value-less page as none', async () => {
    expect(lines((await call([{}], { ...RANGE, view: 'brief' })).res)).toEqual(['-- none']);
  });

  it('refuses a range that ends before it starts, and a date that is not one', async () => {
    const back = await call([], { start: '2026-11-07', end: '2026-11-05' });
    expect(back.res.isError).toBe(true);
    expect(back.get).not.toHaveBeenCalled();
    expect((await call([], { start: 'tomorrow' })).res.isError).toBe(true);
  });

  it('with no dates is the one-page listing it always was', async () => {
    const page = { value: [task('Undated'), task('Late', '2026-01-01'), task('Soon', '2026-11-06')], '@odata.nextLink': NEXT };
    const { res, get, getAbsolute } = await call([page], { view: 'brief' });
    expect(lines(res)).toEqual([
      'Undated — no date — not started',
      'Late — 2026-01-01 — not started',
      'Soon — 2026-11-06 — not started',
      '-- more',
    ]);
    expect(get.mock.calls[0][1]?.query?.$top).toBe(50);
    expect(getAbsolute).not.toHaveBeenCalled();
    const compact = parseToolResult<Record<string, unknown>>((await call([page], {})).res);
    expect(Object.keys(compact)).toEqual(['count', 'items', 'nextLink']);
  });
});

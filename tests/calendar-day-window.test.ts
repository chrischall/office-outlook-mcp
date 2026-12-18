import { describe, expect, it } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { registerCalendarTools } from '../src/tools/calendar.js';
import { calendarOf, EASTERN, TOKYO, type Fake } from './_zoned-calendar.js';

type Listing = { count: number; items: { Id: string }[]; nextLink?: string; dayNote?: string };

async function list(c: Fake, args: Record<string, unknown>): Promise<Listing & { ids: string[] }> {
  const h = await createTestHarness((s: McpServer) => registerCalendarTools(s, c));
  const res = await h.callTool('outlook_list_events', args);
  await h.close();
  if (res.isError) throw new Error(JSON.stringify(res.content));
  const body = parseToolResult<Listing>(res);
  return { ...body, ids: body.items.map((i) => i.Id) };
}
const viewQuery = (c: Fake) =>
  (c.get.mock.calls.find(([p]) => String(p).includes('calendarview'))?.[1] as { query: Record<string, unknown> }).query;

describe('list_events: bare days are whole, inclusive, local days', () => {
  for (const zone of [EASTERN, TOKYO]) {
    const day = calendarOf(zone, [
      { id: 'before', start: '2026-10-11T21:00', end: '2026-10-11T22:00' },
      { id: 'ends-at-midnight', start: '2026-10-11T23:00', end: '2026-10-12T00:00' },
      { id: 'over-midnight', start: '2026-10-11T23:30', end: '2026-10-12T00:30' },
      { id: 'first-minute', start: '2026-10-12T00:00', end: '2026-10-12T00:15' },
      { id: 'noon', start: '2026-10-12T12:00', end: '2026-10-12T13:00' },
      { id: 'late', start: '2026-10-12T23:30', end: '2026-10-12T23:59' },
      { id: 'next-midnight', start: '2026-10-13T00:00', end: '2026-10-13T01:00' },
      { id: 'last-day-late', start: '2026-10-14T23:00', end: '2026-10-14T23:30' },
      { id: 'after', start: '2026-10-15T00:30', end: '2026-10-15T01:00' },
    ]);

    it(`a one-day range is that whole day (${zone.windows})`, async () => {
      const r = await list(day(), { start: '2026-10-12', end: '2026-10-12' });
      expect(r.ids).toEqual(['over-midnight', 'first-minute', 'noon', 'late']);
      expect(r.dayNote).toBeUndefined();
    });

    it(`a longer range includes the last day's late evening (${zone.windows})`, async () => {
      const r = await list(day(), { start: '2026-10-13', end: '2026-10-14' });
      expect(r.ids).toEqual(['next-midnight', 'last-day-late']);
    });
  }

  it('uses the timeZone argument over the mailbox zone', async () => {
    const c = calendarOf(EASTERN, [
      { id: 'tokyo-12th', start: '2026-10-11T12:00', end: '2026-10-11T13:00' }, // 01:00 on the 12th in Tokyo
      { id: 'tokyo-13th', start: '2026-10-12T12:00', end: '2026-10-12T13:00' },
    ])();
    const r = await list(c, { start: '2026-10-12', end: '2026-10-12', timeZone: TOKYO.windows });
    expect(r.ids).toEqual(['tokyo-12th']);
  });

  it('covers the 25-hour and the 23-hour day of a clock change', async () => {
    const c = calendarOf(EASTERN, [
      { id: 'nov1-early', start: '2026-11-01T00:15', end: '2026-11-01T00:45' },
      { id: 'nov1-late', start: '2026-11-01T23:30', end: '2026-11-01T23:45' },
      { id: 'nov2', start: '2026-11-02T00:00', end: '2026-11-02T00:30' },
      { id: 'mar14-eve', start: '2027-03-14T23:30', end: '2027-03-14T23:45' },
      { id: 'mar15', start: '2027-03-15T00:00', end: '2027-03-15T00:30' },
    ]);
    expect((await list(c(), { start: '2026-11-01', end: '2026-11-01' })).ids).toEqual(['nov1-early', 'nov1-late']);
    expect((await list(c(), { start: '2027-03-14', end: '2027-03-14' })).ids).toEqual(['mar14-eve']);
  });

  it('keeps an all-day event on the last day and drops the one after', async () => {
    const c = calendarOf(EASTERN, [
      { id: 'pto-11', start: '2026-10-11T00:00', end: '2026-10-12T00:00', allDay: true },
      { id: 'pto-13', start: '2026-10-13T00:00', end: '2026-10-14T00:00', allDay: true },
      { id: 'pto-14', start: '2026-10-14T00:00', end: '2026-10-15T00:00', allDay: true },
    ])();
    expect((await list(c, { start: '2026-10-12', end: '2026-10-13' })).ids).toEqual(['pto-13']);
  });

  it('asks for explicit UTC instants wide enough for any zone', async () => {
    const c = calendarOf(EASTERN, [])();
    await list(c, { start: '2026-10-12', end: '2026-10-12' });
    expect(viewQuery(c)).toMatchObject({ startDateTime: '2026-10-11T10:00:00Z', endDateTime: '2026-10-13T12:00:00Z' });
  });

  it('leaves date-time bounds exactly as given, with no filtering here', async () => {
    const stray = { Id: 'x', Start: { DateTime: '2020-01-01T00:00:00', TimeZone: EASTERN.windows } };
    const link = 'https://outlook.office.com/api/v2.0/me/calendarview?$skip=50';
    const c = calendarOf(EASTERN, [])();
    c.get.mockImplementation(async (p: string) =>
      p.includes('MailboxSettings') ? { TimeZone: EASTERN.windows } : { value: [stray], '@odata.nextLink': link },
    );
    const r = await list(c, { start: '2026-10-12T00:00:00', end: '2026-10-13T00:00:00Z' });
    expect(viewQuery(c)).toMatchObject({ startDateTime: '2026-10-12T00:00:00', endDateTime: '2026-10-13T00:00:00Z' });
    expect(r.ids).toEqual(['x']);
    expect(r.nextLink).toBe(link);
  });

  it('judges only the bare side of a mixed window', async () => {
    const c = calendarOf(EASTERN, [
      { id: 'late', start: '2026-10-12T23:00', end: '2026-10-12T23:30' },
      { id: 'next', start: '2026-10-13T01:00', end: '2026-10-13T02:00' },
    ])();
    const r = await list(c, { start: '2026-10-12T15:00:00Z', end: '2026-10-12' });
    expect(viewQuery(c).startDateTime).toBe('2026-10-12T15:00:00Z');
    expect(r.ids).toEqual(['late']);
  });

  it('keeps neighbouring events, and says so, when the zone is unknown', async () => {
    const c = calendarOf(EASTERN, [
      { id: 'late', start: '2026-10-12T23:00', end: '2026-10-12T23:30' }, // prints as 03:00 on the 13th, UTC
      { id: 'pto-13', start: '2026-10-13T00:00', end: '2026-10-14T00:00', allDay: true },
    ])();
    const impl = c.get.getMockImplementation()!;
    c.get.mockImplementation(async (p, o) => {
      if (p.includes('MailboxSettings')) throw new Error('down');
      return impl(p, o);
    });
    const r = await list(c, { start: '2026-10-12', end: '2026-10-12' });
    expect(r.ids).toEqual(['late']);
    expect(r.dayNote).toMatch(/outside the days/);
  });

  describe('rows whose local day cannot be told', () => {
    const only = (value: unknown[]) => {
      const c = calendarOf(EASTERN, [])();
      c.get.mockImplementation(async (p) => (p.includes('MailboxSettings') ? { TimeZone: EASTERN.windows } : { value }));
      return c;
    };
    const days = { start: '2026-10-12', end: '2026-10-12' };

    it('keeps an event labelled with another zone, and says so', async () => {
      const at = (DateTime: string) => ({ DateTime, TimeZone: 'UTC' });
      const r = await list(only([{ Id: 'utc', Start: at('2026-10-13T03:00:00'), End: at('2026-10-13T03:30:00') }]), days);
      expect(r.ids).toEqual(['utc']);
      expect(r.dayNote).toMatch(/outside the days/);
    });

    it('keeps an event that began earlier and has no end, and says so', async () => {
      const r = await list(only([{ Id: 'open', Start: { DateTime: '2026-10-11T23:00:00', TimeZone: EASTERN.windows } }]), days);
      expect(r.ids).toEqual(['open']);
      expect(r.dayNote).toMatch(/outside the days/);
    });

    it('keeps a series in another zone up to 26 hours past the last day, not beyond', async () => {
      const m = (Id: string, DateTime: string) => ({ Id, Type: 'SeriesMaster', Start: { DateTime, TimeZone: 'UTC' } });
      const r = await list(only([m('near', '2026-10-14T01:59:00'), m('far', '2026-10-14T02:00:00')]), { ...days, type: 'SeriesMaster' });
      expect(r.ids).toEqual(['near']);
      expect(r.dayNote).toMatch(/outside the days/);
    });
  });

  it('says so in the brief view too', async () => {
    const c = calendarOf(EASTERN, [{ id: 'late', start: '2026-10-12T23:00', end: '2026-10-12T23:30' }])();
    const impl = c.get.getMockImplementation()!;
    c.get.mockImplementation(async (p, o) => (p.includes('MailboxSettings') ? {} : impl(p, o)));
    const h = await createTestHarness((s: McpServer) => registerCalendarTools(s, c));
    const r = parseToolResult<{ data: string[] }>(
      await h.callTool('outlook_list_events', { start: '2026-10-12', end: '2026-10-12', view: 'brief' }),
    );
    await h.close();
    expect(r.data).toHaveLength(2);
    expect(r.data[0]).toMatch(/^-- time zone unknown/);
  });

  it('refuses an impossible or reversed day', async () => {
    const c = calendarOf(EASTERN, [])();
    await expect(list(c, { start: '2026-02-30', end: '2026-03-01' })).rejects.toThrow(/not a real date/);
    await expect(list(c, { start: '2026-03-02', end: '2026-03-01' })).rejects.toThrow(/before it starts/);
  });
});

describe('list_events: paging a window of days', () => {
  const hours = Array.from({ length: 72 }, (_, i) => {
    const at = (n: number) => new Date(Date.UTC(2026, 9, 11) + n * 1_800_000).toISOString().slice(0, 16);
    return { id: `h${i}`, start: at(i * 2), end: at(i * 2 + 1) };
  });

  it.each([1, 5, 7, 200])('neither loses nor repeats an event at %i a page, by nextLink alone', async (limit) => {
    const c = calendarOf(EASTERN, hours)();
    const seen: string[] = [];
    let page = await list(c, { start: '2026-10-12', end: '2026-10-12', limit });
    seen.push(...page.ids);
    for (let n = 0; page.nextLink && n < 100; n++) {
      page = await list(c, { nextLink: page.nextLink });
      seen.push(...page.ids);
    }
    expect(seen).toEqual(hours.slice(24, 48).map((h) => h.id));
    // What carries the days is ours; Outlook never sees it.
    for (const [url] of c.getAbsolute.mock.calls) expect(String(url)).not.toContain('#');
  });

  it('keeps the zone of the first page on the next', async () => {
    const c = calendarOf(EASTERN, hours)();
    const args = { start: '2026-10-12', end: '2026-10-12', timeZone: TOKYO.windows, limit: 4 };
    const seen: string[] = [];
    let page = await list(c, args);
    seen.push(...page.ids);
    for (let n = 0; page.nextLink && n < 100; n++) {
      page = await list(c, { nextLink: page.nextLink, limit: 500 });
      seen.push(...page.ids);
    }
    // The 12th in Tokyo begins at 11:00 on the 11th, Eastern.
    expect(seen).toEqual(hours.slice(11, 35).map((h) => h.id));
    expect(c.getAbsolute.mock.calls.at(-1)?.[1]).toMatchObject({ prefer: `outlook.timezone="${TOKYO.windows}"` });
  });

  /** `n` quarter-hour meetings on day `d`, one each half hour from `hour`. */
  const half = (d: string, n: number, id: string, hour = 0) =>
    Array.from({ length: n }, (_, i) => {
      const h = String(hour + Math.floor(i / 2)).padStart(2, '0');
      return { id: `${id}${i}`, start: `${d}T${h}:${i % 2 ? '30' : '00'}`, end: `${d}T${h}:${i % 2 ? '45' : '15'}` };
    });
  const brief = async (c: Fake, args: Record<string, unknown>) => {
    const h = await createTestHarness((s: McpServer) => registerCalendarTools(s, c));
    const r = parseToolResult<{ data: string[] }>(await h.callTool('outlook_list_events', { view: 'brief', ...args }));
    await h.close();
    return r.data;
  };
  const oneDay = { start: '2026-10-12', end: '2026-10-12' };

  it('does not spend the limit on the day before', async () => {
    const c = calendarOf(EASTERN, [...half('2026-10-11', 9, 'a', 12), ...half('2026-10-12', 8, 'b')])();
    const r = await list(c, { ...oneDay, limit: 10 });
    expect(r.ids).toEqual(half('2026-10-12', 8, 'b').map((e) => e.id));
    expect(r.nextLink).toBeUndefined();
  });

  it('fills a page of 1 past a busy day before, in a few requests', async () => {
    const c = calendarOf(EASTERN, [...half('2026-10-11', 22, 'a', 13), ...half('2026-10-12', 3, 'b')])();
    const r = await list(c, { ...oneDay, limit: 1 });
    expect(r.ids).toEqual(['b0']);
    expect(c.get.mock.calls.length + c.getAbsolute.mock.calls.length).toBeLessThanOrEqual(4);
    expect(r.nextLink).toMatch(/[?&]\$top=1(&|#)/);
    expect(await brief(c, { ...oneDay, limit: 1 })).toEqual([expect.stringMatching(/2026-10-12/), '-- more']);
  });

  it('fills a limit across several pages, never over it', async () => {
    const evs = [...half('2026-10-11', 48, 'a'), ...half('2026-10-12', 48, 'b'), ...half('2026-10-13', 48, 'c')];
    const c = calendarOf(EASTERN, evs)();
    const first = await list(c, { start: '2026-10-12', end: '2026-10-13', limit: 60 });
    const second = await list(c, { nextLink: first.nextLink });
    expect(first.ids).toHaveLength(60);
    expect([...first.ids, ...second.ids]).toEqual(evs.slice(48).map((e) => e.id));
    expect(second.nextLink).toBeUndefined();
  });

  it('offers no next page when only events after the last day remain', async () => {
    const c = calendarOf(EASTERN, [...half('2026-10-12', 48, 'b'), ...half('2026-10-13', 20, 'c')])();
    const r = await list(c, { ...oneDay, limit: 48 });
    expect(r.ids).toHaveLength(48);
    expect(r.nextLink).toBeUndefined();
  });

  it('a failed look ahead costs the answer nothing: the link is kept', async () => {
    const c = calendarOf(EASTERN, half('2026-10-12', 48, 'b').concat(half('2026-10-13', 20, 'c')))();
    c.getAbsolute.mockRejectedValue(new Error('throttled'));
    const r = await list(c, { ...oneDay, limit: 48 });
    expect([...new Set(r.ids)]).toHaveLength(48);
    expect(r.nextLink).toBeDefined();
  });

  // 48 events in the day and a limit of 10: the 50-row page is re-read, cut at the 10th.
  describe('when the shorter re-read cannot be used', () => {
    const day = half('2026-10-12', 48, 'b');
    const withReread = (reread: (page: Record<string, unknown>) => unknown) => {
      const c = calendarOf(EASTERN, day)();
      const impl = c.get.getMockImplementation()!;
      c.get.mockImplementation(async (p, o) => {
        const page = (await impl(p, o)) as Record<string, unknown>;
        return o?.query?.$top === 10 ? reread(page) : page;
      });
      return c;
    };

    it('returns the long page whole when the re-read has no link to resume from', async () => {
      const c = withReread(({ value }) => ({ value }));
      const r = await list(c, { ...oneDay, limit: 10 });
      expect(r.ids).toEqual(day.map((e) => e.id));
    });

    it('returns the long page whole when the re-read fails', async () => {
      const c = withReread(() => {
        throw new Error('throttled');
      });
      const r = await list(c, { ...oneDay, limit: 10 });
      expect(r.ids).toEqual(day.map((e) => e.id));
    });
  });

  it('a look ahead that finds more asks for nothing else, and the link resumes there', async () => {
    const evs = [...half('2026-10-11', 22, 'a', 13), ...half('2026-10-12', 48, 'b')];
    const c = calendarOf(EASTERN, evs)();
    // The first 50-row page holds the 22 and exactly 28 of the day's own.
    const first = await list(c, { ...oneDay, limit: 28 });
    expect(first.ids).toHaveLength(28);
    expect(c.getAbsolute).toHaveBeenCalledTimes(1);
    expect(String(c.getAbsolute.mock.calls[0][0])).toMatch(/[?&]\$top=50(&|$)/);
    const second = await list(c, { nextLink: first.nextLink });
    expect([...first.ids, ...second.ids]).toEqual(evs.slice(22).map((e) => e.id));
  });

  it('fails, rather than passing off part of a page as all of it, when a page fails before the limit', async () => {
    const c = calendarOf(EASTERN, [...half('2026-10-11', 22, 'a', 13), ...half('2026-10-12', 48, 'b')])();
    c.getAbsolute.mockRejectedValue(new Error('throttled'));
    // 28 of the 40 wanted are in hand when the second page fails.
    await expect(list(c, { ...oneDay, limit: 40 })).rejects.toThrow(/throttled/);
  });

  it('stops after 20 pages that hold nothing, and does not call the days empty', async () => {
    const next = 'https://outlook.office.com/api/v2.0/me/calendarview?$top=50&$skip=1';
    const early = { Id: 'e', Start: { DateTime: '2026-10-11T12:00:00' }, End: { DateTime: '2026-10-11T13:00:00' } };
    const c = calendarOf(EASTERN, [])();
    const page = async () => ({ value: [{ ...early }], '@odata.nextLink': next });
    c.get.mockImplementation(async (p) => (p.includes('MailboxSettings') ? { TimeZone: EASTERN.windows } : page()));
    c.getAbsolute.mockImplementation(page);
    const r = await list(c, oneDay);
    expect(c.getAbsolute).toHaveBeenCalledTimes(19);
    expect(r.ids).toEqual([]);
    expect(r.nextLink).toContain('#from=2026-10-12');
    expect(r.dayNote).toMatch(/not reached/);
    const lines = await brief(c, oneDay);
    expect(lines).not.toContain('-- none');
    expect(lines).toContain('-- more');
    expect(lines.join()).toMatch(/not reached/);
  });

  it('rewrites an encoded $top rather than adding a second one', async () => {
    const c = calendarOf(EASTERN, [])();
    await list(c, { nextLink: 'https://outlook.office.com/api/v2.0/me/calendarview?%24top=50&%24skip=50', limit: 7 });
    expect(c.getAbsolute.mock.calls[0][0]).toBe('https://outlook.office.com/api/v2.0/me/calendarview?$top=7&%24skip=50');
  });

  it('takes the days from start/end when the link lost its fragment, only if they are its days', async () => {
    const c = calendarOf(EASTERN, hours)();
    const first = await list(c, { ...oneDay, limit: 5 });
    const bare = first.nextLink!.split('#')[0];
    expect((await list(c, { nextLink: bare, ...oneDay, limit: 200 })).ids).toEqual(hours.slice(29, 48).map((h) => h.id));
    const other = await list(c, { nextLink: bare, start: '2026-10-11', end: '2026-10-11', limit: 200 });
    expect(other.ids).toContain('h30');
  });

  it.each([
    ['start', oneDay, { start: '2026-10-11', end: '2026-10-12' }],
    ['end', { start: '2026-10-12', end: '2026-10-13' }, oneDay],
  ])('ignores start/end beside a bare link when only %s differs from its days', async (_which, linkDays, other) => {
    const c = calendarOf(EASTERN, hours)();
    const bare = (await list(c, { ...linkDays, limit: 5 })).nextLink!.split('#')[0];
    const r = await list(c, { nextLink: bare, ...other, limit: 200 });
    // Unfiltered: the whole of what the link fetches, and no days put back on it.
    expect(r.ids).toEqual((await list(c, { nextLink: bare, limit: 200 })).ids);
    expect(r.ids).toContain('h48');
  });

  it('carries the days in the raw view too', async () => {
    const h = await createTestHarness((s: McpServer) => registerCalendarTools(s, calendarOf(EASTERN, hours)()));
    const raw = JSON.stringify(
      (await h.callTool('outlook_list_events', { start: '2026-10-12', end: '2026-10-12', limit: 3, view: 'raw' })).content,
    );
    expect(raw).toContain('#from=2026-10-12&through=2026-10-12');
    await h.close();
  });
});

describe('list_events: SeriesMaster over bare days', () => {
  const master = (Id: string, start: string, over: Record<string, unknown> = {}) => ({
    Id,
    Type: 'SeriesMaster',
    Start: { DateTime: `${start}:00.0000000`, TimeZone: EASTERN.windows },
    Recurrence: { Pattern: { Type: 'Daily', Interval: 1 }, Range: { Type: 'NoEnd', StartDate: start.slice(0, 10) } },
    ...over,
  });
  const ended = (Id: string, EndDate: string) =>
    master(Id, '2026-01-05T09:00', {
      Recurrence: { Pattern: { Type: 'Daily', Interval: 1 }, Range: { Type: 'EndDate', StartDate: '2026-01-05', EndDate } },
    });
  const withMasters = (value: unknown[]) => {
    const c = calendarOf(EASTERN, [])();
    c.get.mockImplementation(async (p: string) => (p.includes('MailboxSettings') ? { TimeZone: EASTERN.windows } : { value }));
    c.getAbsolute.mockImplementation(async () => ({ value }));
    return c;
  };
  const rows = [
    master('starts-last-evening', '2026-10-12T22:00'),
    master('starts-day-after', '2026-10-13T00:00'),
    ended('ends-first-day', '2026-10-12'),
    ended('ended-day-before', '2026-10-11'),
  ];

  it('includes a series that begins late on the last day, not one that begins the day after', async () => {
    const r = await list(withMasters(rows), { start: '2026-10-12', end: '2026-10-12', type: 'SeriesMaster' });
    expect(r.ids).toEqual(['starts-last-evening', 'ends-first-day']);
  });

  it('applies the same days to a later page', async () => {
    const nextLink = 'https://outlook.office.com/api/v2.0/me/events?$skip=50';
    const r = await list(withMasters(rows), { nextLink, start: '2026-10-12', end: '2026-10-12' });
    expect(r.ids).toEqual(['starts-last-evening', 'ends-first-day']);
  });

  it('date-time bounds still compare as before', async () => {
    const r = await list(withMasters(rows), { start: '2026-10-12T00:00:00Z', end: '2026-10-12T21:00:00Z', type: 'SeriesMaster' });
    expect(r.ids).toEqual(['ends-first-day']);
  });
});

import { describe, expect, it, vi } from 'vitest';
import { callConfirmed, createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { registerCalendarTools } from '../src/tools/calendar.js';
import { registerWriteTools } from '../src/tools/writes.js';
import type { OutlookClient } from '../src/client.js';

const ZONE = 'Eastern Standard Time';
type Ev = Record<string, unknown>;
const text = (r: { content?: unknown }) => JSON.stringify(r.content);

const weekly = {
  Pattern: { Type: 'Weekly', Interval: 4, DaysOfWeek: ['Tuesday'], FirstDayOfWeek: 'Sunday' },
  Range: { Type: 'NoEnd', StartDate: '2026-01-06' },
};

function calClient(over: Record<string, unknown> = {}) {
  return {
    get: vi.fn(async (path: string) => (path.includes('MailboxSettings') ? { TimeZone: ZONE } : { value: [] })),
    getAbsolute: vi.fn(async () => ({ value: [] })),
    post: vi.fn(async () => ({ value: [] })),
    ...over,
  } as unknown as OutlookClient & Record<'get' | 'getAbsolute' | 'post', ReturnType<typeof vi.fn>>;
}
const cal = (c: OutlookClient) => createTestHarness((s: McpServer) => registerCalendarTools(s, c));
const viewCall = (c: { get: ReturnType<typeof vi.fn> }) =>
  c.get.mock.calls.find(([p]) => /calendarview|\/me\/events$/.test(String(p)));

describe('list_events: series ids and filters (item 1)', () => {
  it('returns SeriesMasterId in the compact view of list and get', async () => {
    const occ = { Id: 'o1', Subject: '1:1', Type: 'Occurrence', SeriesMasterId: 'm1' };
    const c = calClient({
      get: vi.fn(async (p: string) => (p.includes('MailboxSettings') ? { TimeZone: ZONE } : p.includes('calendarview') ? { value: [occ] } : occ)),
    });
    const h = await cal(c);
    const l = parseToolResult<{ items: Ev[] }>(await h.callTool('outlook_list_events', { start: 'a', end: 'b' }));
    expect(l.items[0].SeriesMasterId).toBe('m1');
    const g = parseToolResult<Ev>(await h.callTool('outlook_get_event', { id: 'o1' }));
    expect(g.SeriesMasterId).toBe('m1');
    await h.close();
  });

  it('selects Recurrence so masters carry a readable pattern', async () => {
    const c = calClient();
    const h = await cal(c);
    await h.callTool('outlook_list_events', { start: 'a', end: 'b' });
    expect(String((viewCall(c)?.[1] as { query: { $select: string } }).query.$select).split(',')).toContain('Recurrence');
    await h.close();
  });

  it('applies subjectContains, organizerOnly, excludeAllDay and type as a $filter', async () => {
    const c = calClient();
    const h = await cal(c);
    await h.callTool('outlook_list_events', {
      start: 'a',
      end: 'b',
      subjectContains: "O'Neil",
      organizerOnly: true,
      excludeAllDay: true,
      type: 'Occurrence',
    });
    const f = (viewCall(c)?.[1] as { query: { $filter: string } }).query.$filter;
    expect(f).toContain("contains(Subject,'O''Neil')");
    expect(f).toContain('IsOrganizer eq true');
    expect(f).toContain('IsAllDay eq false');
    expect(f).toContain("Type eq 'Occurrence'");
    await h.close();
  });

  it('type SeriesMaster lists masters (with their ids and recurrence) still active in the window', async () => {
    const masters = [
      { Id: 'm1', Subject: '1:1 Ann', Type: 'SeriesMaster', Recurrence: weekly, Start: { DateTime: '2026-01-06T10:00:00' } },
      {
        Id: 'm2',
        Subject: '1:1 old',
        Type: 'SeriesMaster',
        Start: { DateTime: '2025-01-06T10:00:00' },
        Recurrence: { ...weekly, Range: { Type: 'EndDate', StartDate: '2025-01-06', EndDate: '2025-06-01' } },
      },
    ];
    const c = calClient({
      get: vi.fn(async (p: string) => (p.includes('MailboxSettings') ? { TimeZone: ZONE } : { value: masters })),
    });
    const h = await cal(c);
    const r = parseToolResult<{ items: Ev[] }>(
      await h.callTool('outlook_list_events', { start: '2026-12-01T00:00:00Z', end: '2027-03-01T00:00:00Z', type: 'SeriesMaster', subjectContains: '1:1' }),
    );
    const call = viewCall(c);
    expect(call?.[0]).toBe('/me/events');
    expect((call?.[1] as { query: { $filter: string } }).query.$filter).toContain("Type eq 'SeriesMaster'");
    expect(r.items.map((i) => i.Id)).toEqual(['m1']);
    expect(r.items[0].Recurrence).toMatch(/Every 4 weeks/);
    await h.close();
  });
});

describe('list_events: self-contained paging (item 2)', () => {
  it('a series-list page keeps its window: needs start/end with a /me/events nextLink, and filters by it', async () => {
    const link = 'https://outlook.office.com/api/v2.0/me/events?$skip=50';
    const old = {
      Id: 'm2', Type: 'SeriesMaster', Start: { DateTime: '2025-01-06T10:00:00' },
      Recurrence: { ...weekly, Range: { Type: 'EndDate', StartDate: '2025-01-06', EndDate: '2025-06-01' } },
    };
    const live = { Id: 'm1', Type: 'SeriesMaster', Recurrence: weekly, Start: { DateTime: '2026-01-06T10:00:00' } };
    const c = calClient({ getAbsolute: vi.fn(async () => ({ value: [live, old] })) });
    const h = await cal(c);
    const bare = await h.callTool('outlook_list_events', { nextLink: link });
    expect(bare.isError).toBe(true);
    const r = parseToolResult<{ items: Ev[] }>(
      await h.callTool('outlook_list_events', { nextLink: link, start: '2026-12-01T00:00:00Z', end: '2027-03-01T00:00:00Z' }),
    );
    expect(r.items.map((i) => i.Id)).toEqual(['m1']);
    await h.close();
  });
  it('accepts nextLink alone', async () => {
    const c = calClient({ getAbsolute: vi.fn(async () => ({ value: [{ Id: 'e9' }] })) });
    const h = await cal(c);
    const r = await h.callTool('outlook_list_events', { nextLink: 'https://outlook.office.com/api/v2.0/me/calendarview?startDateTime=a&endDateTime=b&$skip=50' });
    expect(r.isError).toBeFalsy();
    expect(c.getAbsolute).toHaveBeenCalledOnce();
    await h.close();
  });

  it('still needs start and end without a nextLink', async () => {
    const h = await cal(calClient());
    const r = await h.callTool('outlook_list_events', {});
    expect(r.isError).toBe(true);
    expect(text(r)).toMatch(/start/);
    await h.close();
  });

  it('allows a limit above 200 only when paging, rewriting $top in the link', async () => {
    const c = calClient();
    const h = await cal(c);
    const bad = await h.callTool('outlook_list_events', { start: 'a', end: 'b', limit: 500 });
    expect(bad.isError).toBe(true);
    await h.callTool('outlook_list_events', { limit: 500, nextLink: 'https://outlook.office.com/api/v2.0/me/calendarview?startDateTime=a&$top=50&$skip=50' });
    expect(String(c.getAbsolute.mock.calls[0][0])).toContain('$top=500');
    expect(String(c.getAbsolute.mock.calls[0][0])).not.toContain('$top=50&');
    await h.close();
  });
});

describe('find_meeting_times (item 3)', () => {
  const base = { attendees: ['a@x.test'], start: '2026-10-12T14:00:00', end: '2026-10-12T14:30:00', durationMinutes: 30 };

  it('rejects a window shorter than the meeting with a clear error and no Graph call', async () => {
    const c = calClient();
    const h = await cal(c);
    const r = await h.callTool('outlook_find_meeting_times', { ...base, end: '2026-10-12T14:20:00' });
    expect(r.isError).toBe(true);
    expect(text(r)).toMatch(/shorter than the 30-minute/);
    expect(c.post).not.toHaveBeenCalled();
    await h.close();
  });

  it('allows a window exactly as long as the meeting', async () => {
    const c = calClient({ post: vi.fn(async () => ({ MeetingTimeSuggestions: [] })) });
    const h = await cal(c);
    expect((await h.callTool('outlook_find_meeting_times', base)).isError).toBeFalsy();
    expect(c.post).toHaveBeenCalledOnce();
    await h.close();
  });

  it('accepts `people` as an alias of attendees', async () => {
    const c = calClient({ post: vi.fn(async () => ({ MeetingTimeSuggestions: [] })) });
    const h = await cal(c);
    const { attendees, ...rest } = base;
    void attendees;
    await h.callTool('outlook_find_meeting_times', { ...rest, people: ['p@x.test'] });
    const body = c.post.mock.calls[0][1] as { Attendees: { EmailAddress: { Address: string } }[] };
    expect(body.Attendees[0].EmailAddress.Address).toBe('p@x.test');
    const none = await h.callTool('outlook_find_meeting_times', rest);
    expect(none.isError).toBe(true);
    await h.close();
  });

  it('checkSlot answers whether exactly start-end is free for everyone', async () => {
    const sched = (view: string) => ({ value: [{ ScheduleId: 'a@x.test', AvailabilityView: view, ScheduleItems: [] }] });
    const c = calClient({ post: vi.fn(async () => sched('000')) });
    const h = await cal(c);
    const args = { attendees: ['a@x.test'], start: '2026-10-12T14:35:00', end: '2026-10-12T14:55:00', durationMinutes: 20, checkSlot: true };
    const free = parseToolResult<Ev>(await h.callTool('outlook_find_meeting_times', args));
    expect(free.slotFree).toBe(true);
    expect(c.post.mock.calls[0][0]).toBe('/me/calendar/getschedule');
    c.post.mockResolvedValueOnce(sched('020'));
    const busy = parseToolResult<{ slotFree: boolean; conflicts: Ev[] }>(await h.callTool('outlook_find_meeting_times', args));
    expect(busy.slotFree).toBe(false);
    expect(busy.conflicts[0]).toMatchObject({ Who: 'a@x.test', Availability: 'busy' });
    await h.close();
  });

  it('granularityMinutes returns slots on that grid where everyone is free', async () => {
    // 5-minute intervals over 14:00-14:30 (6 cells): busy 14:10-14:15 (cell 2).
    const c = calClient({ post: vi.fn(async () => ({ value: [{ ScheduleId: 'a@x.test', AvailabilityView: '002000', ScheduleItems: [] }] })) });
    const h = await cal(c);
    const r = parseToolResult<{ suggestions: { Start: string; End: string; createEventArgs: Ev }[] }>(
      await h.callTool('outlook_find_meeting_times', {
        attendees: ['a@x.test'],
        start: '2026-10-12T14:00:00',
        end: '2026-10-12T14:30:00',
        durationMinutes: 10,
        granularityMinutes: 5,
      }),
    );
    expect((c.post.mock.calls[0][1] as { AvailabilityViewInterval: number }).AvailabilityViewInterval).toBe(5);
    expect(r.suggestions.map((s) => s.Start)).toEqual(['2026-10-12T14:00:00', '2026-10-12T14:15:00', '2026-10-12T14:20:00']);
    expect(r.suggestions[1].End).toBe('2026-10-12T14:25:00');
    expect(r.suggestions[1].createEventArgs).toMatchObject({ start: '2026-10-12T14:15:00', end: '2026-10-12T14:25:00' });
    await h.close();
  });
});

describe('get_schedule (item 4)', () => {
  const item = (Status: string, Subject: string) => ({
    Status,
    Subject,
    Start: { DateTime: '2026-10-12T00:00:00.0000000' },
    End: { DateTime: '2026-10-13T00:00:00.0000000' },
  });
  it('keeps only busy/tentative/oof under Busy and lists the rest separately', async () => {
    const c = calClient({
      post: vi.fn(async () => ({
        value: [{ ScheduleId: 'a@x.test', ScheduleItems: [item('Free', 'PTO'), item('Busy', 'Standup'), item('Oof', 'Away'), item('Tentative', 'Maybe'), item('WorkingElsewhere', 'WFH')] }],
      })),
    });
    const h = await cal(c);
    const r = parseToolResult<{ schedules: { Busy: { Subject: string }[]; NotBusy: { Subject: string; Status: string }[]; CalendarVisible: boolean }[] }>(
      await h.callTool('outlook_get_schedule', { people: ['a@x.test'], start: '2026-10-12T09:00:00', end: '2026-10-12T17:00:00' }),
    );
    expect(r.schedules[0].Busy.map((b) => b.Subject)).toEqual(['Standup', 'Away', 'Maybe']);
    expect(r.schedules[0].NotBusy.map((b) => b.Subject)).toEqual(['PTO', 'WFH']);
    expect(r.schedules[0].CalendarVisible).toBe(true);
    await h.close();
  });

  it('says a calendar is not visible, distinct from an empty one', async () => {
    const c = calClient({
      post: vi.fn(async () => ({
        value: [
          { ScheduleId: 'hidden@x.test', Error: { ResponseCode: 'ErrorFreeBusyDLLimitReached', Message: 'no access' } },
          { ScheduleId: 'empty@x.test', ScheduleItems: [], AvailabilityView: '00' },
        ],
      })),
    });
    const h = await cal(c);
    const r = parseToolResult<{ schedules: Ev[] }>(
      await h.callTool('outlook_get_schedule', { attendees: ['hidden@x.test', 'empty@x.test'], start: '2026-10-12T09:00:00', end: '2026-10-12T17:00:00' }),
    );
    expect(r.schedules[0]).toMatchObject({ Who: 'hidden@x.test', CalendarVisible: false });
    expect(r.schedules[0].Busy).toBeUndefined();
    expect(String(r.schedules[0].Note)).toMatch(/not visible/i);
    expect(r.schedules[1]).toMatchObject({ Who: 'empty@x.test', CalendarVisible: true, Busy: [] });
    await h.close();
  });
});

// ── update_event scope (item 5) ────────────────────────────────────────────

const master: Ev = {
  Id: 'm1',
  Subject: '1:1 Hootan',
  IsOrganizer: true,
  Type: 'SeriesMaster',
  Recurrence: weekly,
  Attendees: [{ Type: 'Required', EmailAddress: { Address: 'h@x.test' } }],
  Start: { DateTime: '2026-12-08T10:00:00', TimeZone: ZONE },
  End: { DateTime: '2026-12-08T10:30:00', TimeZone: ZONE },
};
const occ: Ev = { ...master, Id: 'o1', Type: 'Occurrence', SeriesMasterId: 'm1', Recurrence: undefined };

function writeClient(events: Record<string, Ev>) {
  const calls: { method: string; path: string; body?: unknown }[] = [];
  const client = {
    get: vi.fn(async (path: string) => {
      if (path.includes('MailboxSettings')) return { TimeZone: ZONE };
      const id = decodeURIComponent(path.split('/me/events/')[1].split('?')[0]);
      return events[id];
    }),
    write: vi.fn(async (method: string, path: string, body?: unknown) => {
      calls.push({ method, path, body });
      return {};
    }),
  } as unknown as OutlookClient;
  return { client, calls };
}
const wr = (c: OutlookClient) => createTestHarness((s: McpServer) => registerWriteTools(s, c));

describe('update_event scope (item 5)', () => {
  it('preview shows scope, recurrence text and the re-notify warning', async () => {
    const { client, calls } = writeClient({ m1: master });
    const h = await wr(client);
    const t = text(await h.callTool('outlook_update_event', { id: 'm1', scope: 'series', start: '2026-12-08T11:00:00' }));
    expect(t).toMatch(/series/);
    expect(t).toMatch(/Every 4 weeks on Tuesday/);
    expect(t).toMatch(/re-notified/);
    expect(t).toMatch(/not responded|reset/i);
    expect(calls).toHaveLength(0);
    await h.close();
  });

  it('series scope on an occurrence id writes to the series master', async () => {
    const { client, calls } = writeClient({ m1: master, o1: occ });
    const h = await wr(client);
    await callConfirmed(h, 'outlook_update_event', { id: 'o1', scope: 'series', subject: 'New' });
    expect(calls[0]).toMatchObject({ method: 'PATCH', path: '/me/events/m1' });
    await h.close();
  });

  it('occurrence scope on a master id is refused, pointing at an occurrence id', async () => {
    const { client, calls } = writeClient({ m1: master });
    const h = await wr(client);
    const r = await h.callTool('outlook_update_event', { id: 'm1', scope: 'occurrence', subject: 'x' });
    expect(r.isError).toBe(true);
    expect(text(r)).toMatch(/occurrence/i);
    expect(calls).toHaveLength(0);
    await h.close();
  });

  it('series scope on a one-off event is refused', async () => {
    const { client } = writeClient({ s1: { ...master, Id: 's1', Type: 'SingleInstance', Recurrence: undefined } });
    const h = await wr(client);
    const r = await h.callTool('outlook_update_event', { id: 's1', scope: 'series', subject: 'x' });
    expect(r.isError).toBe(true);
    await h.close();
  });

  it('occurrence scope on an occurrence id changes only that occurrence', async () => {
    const { client, calls } = writeClient({ o1: occ });
    const h = await wr(client);
    const t = text(await h.callTool('outlook_update_event', { id: 'o1', scope: 'occurrence', subject: 'x' }));
    expect(t).toMatch(/this occurrence only/);
    await callConfirmed(h, 'outlook_update_event', { id: 'o1', scope: 'occurrence', subject: 'x' });
    expect(calls[0].path).toBe('/me/events/o1');
    await h.close();
  });

  it('counts occurrences affected when computable, else says no end date', async () => {
    const ended = { ...master, Recurrence: { ...weekly, Range: { Type: 'Numbered', StartDate: '2026-01-06', NumberOfOccurrences: 12 } } };
    const a = writeClient({ m1: ended });
    const h = await wr(a.client);
    expect(text(await h.callTool('outlook_update_event', { id: 'm1', subject: 'x' }))).toMatch(/12 occurrences/);
    await h.close();
    const b = writeClient({ m1: master });
    const h2 = await wr(b.client);
    expect(text(await h2.callTool('outlook_update_event', { id: 'm1', subject: 'x' }))).toMatch(/no end date/i);
    await h2.close();
  });
});

describe('event body html (tables prompt)', () => {
  const html = '<table><tr><th>A</th></tr><tr><td colspan="2" style="color:red">cut</td></tr></table>';
  it('create_event sends an html body verbatim with format html', async () => {
    const { client, calls } = writeClient({});
    const h = await wr(client);
    await callConfirmed(h, 'outlook_create_event', { subject: 's', start: '2026-12-10T09:00:00', end: '2026-12-10T10:00:00', teamsMeeting: false, body: html, format: 'html' });
    expect((calls[0].body as { Body: Ev }).Body).toEqual({ ContentType: 'HTML', Content: html });
    await h.close();
  });
  it('update_event sends html with html:true, and plain text stays text', async () => {
    const { client, calls } = writeClient({ s1: { ...master, Id: 's1', Type: 'SingleInstance', Recurrence: undefined } });
    const h = await wr(client);
    await callConfirmed(h, 'outlook_update_event', { id: 's1', body: html, html: true });
    expect((calls[0].body as { Body: Ev }).Body).toEqual({ ContentType: 'HTML', Content: html });
    await callConfirmed(h, 'outlook_update_event', { id: 's1', body: 'hi' });
    expect((calls[1].body as { Body: Ev }).Body).toEqual({ ContentType: 'Text', Content: 'hi' });
    await h.close();
  });
});

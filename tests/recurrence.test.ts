import { describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult, type TestHarness } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { registerWriteTools } from '../src/tools/writes.js';
import { registerCalendarTools } from '../src/tools/calendar.js';
import { buildRecurrence, describeRecurrence, recurrenceInput } from '../src/tools/_recurrence.js';
import { compactEvent, detailedEvent, fullEvent } from '../src/view.js';
import type { OutlookClient } from '../src/client.js';

/**
 * Recurring events. The wire shape is the Outlook REST v2.0 `PatternedRecurrence`
 * (PascalCase keys AND enum values): `{ Pattern: { Type: "Weekly", Interval,
 * DaysOfWeek: ["Thursday"], FirstDayOfWeek }, Range: { Type: "NoEnd" |
 * "EndDate" | "Numbered", StartDate, EndDate, NumberOfOccurrences,
 * RecurrenceTimeZone } }`. Mock-verified only — no live series was created.
 */

type Ev = Record<string, unknown>;
const ZONE = 'Eastern Standard Time';

// ── schema ──────────────────────────────────────────────────────────────────

describe('recurrenceInput', () => {
  const ok = (v: unknown) => recurrenceInput.safeParse(v).success;
  const err = (v: unknown) => {
    const r = recurrenceInput.safeParse(v);
    return r.success ? '' : r.error.issues.map((i) => i.message).join(' | ');
  };

  it('accepts the every-other-Thursday shape', () => {
    expect(ok({ pattern: 'weekly', interval: 2, daysOfWeek: ['thursday'] })).toBe(true);
  });

  it('defaults interval to 1', () => {
    expect(recurrenceInput.parse({ pattern: 'daily' }).interval).toBe(1);
  });

  it('refuses interval < 1', () => {
    expect(err({ pattern: 'daily', interval: 0 })).not.toBe('');
  });

  it('needs daysOfWeek for weekly', () => {
    expect(err({ pattern: 'weekly', interval: 1 })).toMatch(/daysOfWeek/);
  });

  it('refuses endDate together with occurrences', () => {
    expect(
      err({ pattern: 'daily', endDate: '2027-01-01', occurrences: 5 }),
    ).toMatch(/endDate.*occurrences|occurrences.*endDate/);
  });

  it('needs dayOfMonth for absoluteMonthly, dayOfMonth+month for absoluteYearly', () => {
    expect(err({ pattern: 'absoluteMonthly' })).toMatch(/dayOfMonth/);
    expect(err({ pattern: 'absoluteYearly', dayOfMonth: 10 })).toMatch(/month/);
    expect(ok({ pattern: 'absoluteYearly', dayOfMonth: 10, month: 12 })).toBe(true);
  });

  it('needs daysOfWeek for relative patterns and month for relativeYearly', () => {
    expect(err({ pattern: 'relativeMonthly', index: 'first' })).toMatch(/daysOfWeek/);
    expect(err({ pattern: 'relativeYearly', daysOfWeek: ['friday'], index: 'last' })).toMatch(/month/);
  });

  it('refuses fields that do not apply to the pattern', () => {
    expect(err({ pattern: 'daily', daysOfWeek: ['monday'] })).toMatch(/daysOfWeek/);
    expect(err({ pattern: 'weekly', daysOfWeek: ['monday'], dayOfMonth: 3 })).toMatch(/dayOfMonth/);
    expect(err({ pattern: 'absoluteMonthly', dayOfMonth: 3, index: 'first' })).toMatch(/index/);
  });

  it('refuses a malformed date and an endDate before startDate', () => {
    expect(err({ pattern: 'daily', startDate: '12/10/2026' })).toMatch(/YYYY-MM-DD/);
    expect(err({ pattern: 'daily', startDate: '2026-12-10', endDate: '2026-12-01' })).toMatch(/endDate/);
  });
});

// ── mapping ─────────────────────────────────────────────────────────────────

describe('buildRecurrence', () => {
  it('maps every other Thursday with no end to the Outlook REST shape', () => {
    const rec = buildRecurrence(
      recurrenceInput.parse({ pattern: 'weekly', interval: 2, daysOfWeek: ['thursday'] }),
      '2026-12-10T09:00:00',
      ZONE,
    );
    expect(rec).toEqual({
      Pattern: { Type: 'Weekly', Interval: 2, DaysOfWeek: ['Thursday'], FirstDayOfWeek: 'Sunday' },
      Range: { Type: 'NoEnd', StartDate: '2026-12-10', RecurrenceTimeZone: ZONE },
    });
  });

  it('maps an end date and a count', () => {
    const byDate = buildRecurrence(
      recurrenceInput.parse({ pattern: 'daily', endDate: '2027-01-31' }),
      '2026-12-10T09:00:00',
      ZONE,
    );
    expect(byDate.Range).toEqual({
      Type: 'EndDate',
      StartDate: '2026-12-10',
      EndDate: '2027-01-31',
      RecurrenceTimeZone: ZONE,
    });
    const byCount = buildRecurrence(
      recurrenceInput.parse({ pattern: 'daily', occurrences: 6 }),
      '2026-12-10T09:00:00',
      ZONE,
    );
    expect(byCount.Range).toEqual({
      Type: 'Numbered',
      StartDate: '2026-12-10',
      NumberOfOccurrences: 6,
      RecurrenceTimeZone: ZONE,
    });
  });

  it('maps monthly and yearly patterns', () => {
    const start = '2026-12-10T09:00:00';
    expect(
      buildRecurrence(recurrenceInput.parse({ pattern: 'absoluteMonthly', dayOfMonth: 10 }), start, ZONE).Pattern,
    ).toEqual({ Type: 'AbsoluteMonthly', Interval: 1, DayOfMonth: 10 });
    expect(
      buildRecurrence(
        recurrenceInput.parse({ pattern: 'relativeMonthly', daysOfWeek: ['thursday'], index: 'second' }),
        start,
        ZONE,
      ).Pattern,
    ).toEqual({ Type: 'RelativeMonthly', Interval: 1, DaysOfWeek: ['Thursday'], Index: 'Second' });
    expect(
      buildRecurrence(
        recurrenceInput.parse({ pattern: 'absoluteYearly', dayOfMonth: 10, month: 12 }),
        start,
        ZONE,
      ).Pattern,
    ).toEqual({ Type: 'AbsoluteYearly', Interval: 1, DayOfMonth: 10, Month: 12 });
    expect(
      buildRecurrence(
        recurrenceInput.parse({ pattern: 'relativeYearly', daysOfWeek: ['thursday'], month: 12 }),
        start,
        ZONE,
      ).Pattern,
    ).toEqual({ Type: 'RelativeYearly', Interval: 1, DaysOfWeek: ['Thursday'], Month: 12, Index: 'First' });
  });

  it('honours firstDayOfWeek and recurrenceTimeZone', () => {
    const rec = buildRecurrence(
      recurrenceInput.parse({
        pattern: 'weekly',
        daysOfWeek: ['thursday'],
        firstDayOfWeek: 'monday',
        recurrenceTimeZone: 'Pacific Standard Time',
      }),
      '2026-12-10T09:00:00',
      ZONE,
    );
    expect(rec.Pattern.FirstDayOfWeek).toBe('Monday');
    expect(rec.Range.RecurrenceTimeZone).toBe('Pacific Standard Time');
  });

  it('accepts a startDate equal to the event start date', () => {
    const rec = buildRecurrence(
      recurrenceInput.parse({ pattern: 'weekly', daysOfWeek: ['thursday'], startDate: '2026-12-10' }),
      '2026-12-10T09:00:00',
      ZONE,
    );
    expect(rec.Range.StartDate).toBe('2026-12-10');
  });

  it('refuses a startDate that is not the event start date', () => {
    expect(() =>
      buildRecurrence(
        recurrenceInput.parse({ pattern: 'weekly', daysOfWeek: ['thursday'], startDate: '2026-12-17' }),
        '2026-12-10T09:00:00',
        ZONE,
      ),
    ).toThrow(/startDate.*2026-12-17.*2026-12-10/);
  });

  it('refuses an endDate before the series starts', () => {
    expect(() =>
      buildRecurrence(
        recurrenceInput.parse({ pattern: 'daily', endDate: '2026-12-01' }),
        '2026-12-10T09:00:00',
        ZONE,
      ),
    ).toThrow(/endDate/);
  });

  it('refuses a weekly series whose first event is not on one of its days', () => {
    // 2026-12-10 is a Thursday. Outlook would otherwise silently move the
    // first meeting to the next matching day.
    expect(() =>
      buildRecurrence(
        recurrenceInput.parse({ pattern: 'weekly', daysOfWeek: ['friday'] }),
        '2026-12-10T09:00:00',
        ZONE,
      ),
    ).toThrow(/Thursday/);
  });

  it('refuses an absolute monthly series whose first event is on another day of the month', () => {
    expect(() =>
      buildRecurrence(
        recurrenceInput.parse({ pattern: 'absoluteMonthly', dayOfMonth: 11 }),
        '2026-12-10T09:00:00',
        ZONE,
      ),
    ).toThrow(/dayOfMonth/);
  });
});

describe('describeRecurrence', () => {
  const build = (r: Record<string, unknown>) =>
    buildRecurrence(recurrenceInput.parse(r), '2026-12-10T09:00:00', ZONE);

  it('reads every other Thursday in plain words', () => {
    expect(describeRecurrence(build({ pattern: 'weekly', interval: 2, daysOfWeek: ['thursday'] }))).toBe(
      'Every 2 weeks on Thursday, from 2026-12-10, no end date',
    );
  });

  it('reads the other patterns and ranges', () => {
    expect(describeRecurrence(build({ pattern: 'daily', occurrences: 5 }))).toBe(
      'Every day, from 2026-12-10, 5 times',
    );
    expect(describeRecurrence(build({ pattern: 'daily', interval: 3, endDate: '2027-01-31' }))).toBe(
      'Every 3 days, from 2026-12-10 until 2027-01-31',
    );
    expect(
      describeRecurrence(build({ pattern: 'weekly', daysOfWeek: ['tuesday', 'thursday'], occurrences: 1 })),
    ).toBe('Every week on Tuesday and Thursday, from 2026-12-10, once');
    expect(describeRecurrence(build({ pattern: 'absoluteMonthly', dayOfMonth: 10 }))).toBe(
      'Every month on day 10, from 2026-12-10, no end date',
    );
    expect(
      describeRecurrence(build({ pattern: 'relativeMonthly', interval: 2, daysOfWeek: ['thursday'], index: 'second' })),
    ).toBe('Every 2 months on the second Thursday, from 2026-12-10, no end date');
    expect(describeRecurrence(build({ pattern: 'absoluteYearly', dayOfMonth: 10, month: 12 }))).toBe(
      'Every year on December 10, from 2026-12-10, no end date',
    );
    expect(
      describeRecurrence(build({ pattern: 'relativeYearly', daysOfWeek: ['thursday'], index: 'second', month: 12 })),
    ).toBe('Every year on the second Thursday of December, from 2026-12-10, no end date');
  });

  it('reads a series master as Outlook returns it (NoEnd carries a 0001-01-01 EndDate)', () => {
    expect(
      describeRecurrence({
        Pattern: { Type: 'Weekly', Interval: 2, Month: 0, DayOfMonth: 0, DaysOfWeek: ['Thursday'], FirstDayOfWeek: 'Sunday', Index: 'First' },
        Range: { Type: 'NoEnd', StartDate: '2026-12-10', EndDate: '0001-01-01', RecurrenceTimeZone: ZONE, NumberOfOccurrences: 0 },
      }),
    ).toBe('Every 2 weeks on Thursday, from 2026-12-10, no end date');
  });

  it('is undefined for a non-recurring event', () => {
    expect(describeRecurrence(null)).toBeUndefined();
    expect(describeRecurrence(undefined)).toBeUndefined();
  });
});

// ── tools ───────────────────────────────────────────────────────────────────

function stub(event: Ev = {}) {
  const calls: { method: string; path: string; body?: unknown }[] = [];
  let stored: Ev = { ...event };
  const client = {
    get: vi.fn(async (path: string) => {
      calls.push({ method: 'GET', path });
      if (path.includes('MailboxSettings')) return { TimeZone: ZONE };
      if (path.startsWith('/me/events/')) return stored;
      return {};
    }),
    write: vi.fn(async (method: string, path: string, body?: unknown) => {
      calls.push({ method, path, body });
      if (method === 'PATCH') stored = { ...stored, ...(body as Ev) };
      if (method === 'POST' && path === '/me/events') {
        stored = { Id: 'new-1', Type: 'SeriesMaster', OnlineMeeting: {}, ...(body as Ev) };
      }
      return stored;
    }),
  } as unknown as OutlookClient;
  return { client, calls, writes: () => calls.filter((c) => c.method !== 'GET') };
}

async function confirmed(h: TestHarness, name: string, args: Record<string, unknown>) {
  const first = parseToolResult<{ confirmToken?: string }>(await h.callTool(name, args));
  return h.callTool(name, { ...args, confirmToken: first.confirmToken });
}

const eTime = {
  subject: 'ADP eTime',
  start: '2026-12-10T09:00:00',
  end: '2026-12-10T09:30:00',
  teamsMeeting: false,
  recurrence: { pattern: 'weekly', interval: 2, daysOfWeek: ['thursday'] },
};

describe('outlook_create_event recurrence', () => {
  it('previews a readable recurrence summary and writes nothing', async () => {
    const { client, writes } = stub();
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const first = await h.callTool('outlook_create_event', eTime);
    const res = parseToolResult<{ status?: string; preview?: { willSend?: Ev } }>(first);
    expect(res.status).toBe('confirmation-required');
    expect(JSON.stringify(first.content)).toContain('Every 2 weeks on Thursday, from 2026-12-10, no end date');
    expect(res.preview?.willSend).toMatchObject({
      Recurrence: { Pattern: { Type: 'Weekly', Interval: 2, DaysOfWeek: ['Thursday'] }, Range: { Type: 'NoEnd' } },
    });
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('POSTs the Recurrence with the event once confirmed', async () => {
    const { client, writes } = stub();
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const res = parseToolResult<Ev>(await confirmed(h, 'outlook_create_event', eTime));
    expect(writes()).toHaveLength(1);
    expect(writes()[0].body).toMatchObject({
      Subject: 'ADP eTime',
      Start: { DateTime: '2026-12-10T09:00:00', TimeZone: ZONE },
      Recurrence: {
        Pattern: { Type: 'Weekly', Interval: 2, DaysOfWeek: ['Thursday'], FirstDayOfWeek: 'Sunday' },
        Range: { Type: 'NoEnd', StartDate: '2026-12-10', RecurrenceTimeZone: ZONE },
      },
    });
    expect(res).toMatchObject({
      created: true,
      Type: 'SeriesMaster',
      Recurrence: 'Every 2 weeks on Thursday, from 2026-12-10, no end date',
    });
    await h.close();
  });

  it('binds the token to the recurrence: a changed recurrence is refused', async () => {
    const { client, writes } = stub();
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const first = parseToolResult<{ confirmToken?: string }>(await h.callTool('outlook_create_event', eTime));
    const changed = await h.callTool('outlook_create_event', {
      ...eTime,
      recurrence: { ...eTime.recurrence, interval: 1 },
      confirmToken: first.confirmToken,
    });
    expect(changed.isError).toBe(true);
    expect(parseToolResult<{ error?: string }>(changed).error).toBe('DRAFT_CHANGED');
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('binds the token to the recurrence: adding one after the preview is refused', async () => {
    const { client, writes } = stub();
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const { recurrence: _r, ...single } = eTime;
    const first = parseToolResult<{ confirmToken?: string }>(await h.callTool('outlook_create_event', single));
    const changed = await h.callTool('outlook_create_event', { ...eTime, confirmToken: first.confirmToken });
    expect(changed.isError).toBe(true);
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('refuses a startDate that disagrees with the event start before asking', async () => {
    const { client, writes } = stub();
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const res = await h.callTool('outlook_create_event', {
      ...eTime,
      recurrence: { ...eTime.recurrence, startDate: '2026-12-17' },
    });
    expect(res.isError).toBe(true);
    expect(JSON.stringify(res.content)).toMatch(/startDate/);
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('refuses a schema-invalid recurrence', async () => {
    const { client, writes } = stub();
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const res = await h.callTool('outlook_create_event', {
      ...eTime,
      recurrence: { pattern: 'weekly', interval: 2 },
    });
    expect(res.isError).toBe(true);
    expect(JSON.stringify(res.content)).toMatch(/daysOfWeek/);
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('sends no Recurrence for a single event', async () => {
    const { client, writes } = stub();
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const { recurrence: _r, ...single } = eTime;
    await confirmed(h, 'outlook_create_event', single);
    expect(writes()[0].body).not.toHaveProperty('Recurrence');
    await h.close();
  });

  it('documents recurrence in the tool description', async () => {
    const { client } = stub();
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const { tools } = await h.client.listTools();
    const create = tools.find((t) => t.name === 'outlook_create_event');
    expect(create?.description).toMatch(/recurrence/i);
    expect(create?.inputSchema.properties).toHaveProperty('recurrence');
    const update = tools.find((t) => t.name === 'outlook_update_event');
    expect(update?.inputSchema.properties).toHaveProperty('recurrence');
    await h.close();
  });
});

describe('outlook_update_event recurrence', () => {
  const master = {
    Id: 'm1',
    Subject: 'ADP eTime',
    IsOrganizer: true,
    Type: 'SeriesMaster',
    Start: { DateTime: '2026-12-10T09:00:00.0000000', TimeZone: ZONE },
    End: { DateTime: '2026-12-10T09:30:00.0000000', TimeZone: ZONE },
    Attendees: [],
    OnlineMeeting: {},
    Recurrence: {
      Pattern: { Type: 'Weekly', Interval: 2, DaysOfWeek: ['Thursday'], FirstDayOfWeek: 'Sunday' },
      Range: { Type: 'NoEnd', StartDate: '2026-12-10', EndDate: '0001-01-01', RecurrenceTimeZone: ZONE },
    },
  };

  it("changes a series master's pattern, previewing the new recurrence in words", async () => {
    const { client, writes } = stub(master);
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const args = { id: 'm1', recurrence: { pattern: 'weekly', interval: 2, daysOfWeek: ['thursday'], occurrences: 10 } };
    const first = await h.callTool('outlook_update_event', args);
    expect(JSON.stringify(first.content)).toContain('Every 2 weeks on Thursday, from 2026-12-10, 10 times');
    const res = parseToolResult<Ev>(await confirmed(h, 'outlook_update_event', args));
    expect(writes()[0]).toMatchObject({
      method: 'PATCH',
      path: '/me/events/m1',
      body: {
        Recurrence: {
          Pattern: { Type: 'Weekly', Interval: 2, DaysOfWeek: ['Thursday'] },
          Range: { Type: 'Numbered', StartDate: '2026-12-10', NumberOfOccurrences: 10 },
        },
      },
    });
    expect(res).toMatchObject({ updated: true, changed: ['Recurrence'] });
    expect(res).not.toHaveProperty('warning');
    await h.close();
  });

  it('starts the series on a moved start date', async () => {
    const { client, writes } = stub(master);
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    await confirmed(h, 'outlook_update_event', {
      id: 'm1',
      start: '2026-12-17T09:00:00',
      recurrence: { pattern: 'weekly', interval: 2, daysOfWeek: ['thursday'] },
    });
    expect((writes()[0].body as { Recurrence: { Range: Ev } }).Recurrence.Range.StartDate).toBe('2026-12-17');
    await h.close();
  });

  it('refuses to put a recurrence on one occurrence of a series', async () => {
    const { client, writes } = stub({ ...master, Id: 'o1', Type: 'Occurrence', SeriesMasterId: 'm1' });
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const res = await h.callTool('outlook_update_event', {
      id: 'o1',
      recurrence: { pattern: 'weekly', daysOfWeek: ['thursday'] },
    });
    expect(res.isError).toBe(true);
    expect(JSON.stringify(res.content)).toMatch(/series master|m1/i);
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('warns when the re-read shows a different recurrence', async () => {
    const { client } = stub(master);
    // A write that 2xx's but does not stick.
    (client.write as ReturnType<typeof vi.fn>).mockImplementation(async () => ({}));
    const h = await createTestHarness((s: McpServer) => registerWriteTools(s, client));
    const res = parseToolResult<Ev>(
      await confirmed(h, 'outlook_update_event', {
        id: 'm1',
        recurrence: { pattern: 'weekly', interval: 1, daysOfWeek: ['thursday'] },
      }),
    );
    expect(res.updated).toBe(false);
    expect(String(res.warning)).toMatch(/Recurrence/);
    await h.close();
  });
});

describe('outlook_get_event recurrence', () => {
  const masterRecord = {
    Id: 'm1',
    Subject: 'ADP eTime',
    Type: 'SeriesMaster',
    Recurrence: {
      Pattern: { Type: 'Weekly', Interval: 2, DaysOfWeek: ['Thursday'], FirstDayOfWeek: 'Sunday', Index: 'First', Month: 0, DayOfMonth: 0 },
      Range: { Type: 'NoEnd', StartDate: '2026-12-10', EndDate: '0001-01-01', RecurrenceTimeZone: ZONE, NumberOfOccurrences: 0 },
    },
  };

  it('projects Type and a readable Recurrence in every view', () => {
    for (const view of [compactEvent, detailedEvent, fullEvent]) {
      expect(view(masterRecord)).toMatchObject({
        Type: 'SeriesMaster',
        Recurrence: 'Every 2 weeks on Thursday, from 2026-12-10, no end date',
      });
    }
  });

  it('carries no Recurrence key on a single event', () => {
    expect(compactEvent({ Id: 'x', Type: 'SingleInstance', Recurrence: null })).not.toHaveProperty('Recurrence');
  });

  it('returns them through the tool', async () => {
    const client = {
      get: vi.fn(async (path: string) => (path.includes('MailboxSettings') ? { TimeZone: ZONE } : masterRecord)),
    } as unknown as OutlookClient;
    const h = await createTestHarness((s: McpServer) => registerCalendarTools(s, client));
    const res = parseToolResult<Ev>(await h.callTool('outlook_get_event', { id: 'm1' }));
    expect(res).toMatchObject({ Type: 'SeriesMaster', Recurrence: 'Every 2 weeks on Thursday, from 2026-12-10, no end date' });
    await h.close();
  });
});

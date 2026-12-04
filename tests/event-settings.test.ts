import { describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult, type TestHarness } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { registerWriteTools } from '../src/tools/writes.js';
import { registerCalendarTools } from '../src/tools/calendar.js';
import { compactEvent, detailedEvent, fullEvent } from '../src/view.js';
import type { OutlookClient } from '../src/client.js';

/**
 * Event settings on outlook_create_event / outlook_update_event: show-as,
 * reminder, all-day, sensitivity, categories and response-requested. Wire
 * names are Outlook REST v2.0's (PascalCase keys and enum values): ShowAs
 * (Free, WorkingElsewhere, Tentative, Busy, Oof), IsReminderOn,
 * ReminderMinutesBeforeStart, IsAllDay, Sensitivity (Normal, Personal,
 * Private, Confidential), Categories, ResponseRequested. Mock-verified only.
 */

type Ev = Record<string, unknown>;
const ZONE = 'Eastern Standard Time';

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
        stored = { Id: 'new-1', Type: 'SingleInstance', OnlineMeeting: {}, ...(body as Ev) };
      }
      return stored;
    }),
  } as unknown as OutlookClient;
  return { client, calls, writes: () => calls.filter((c) => c.method !== 'GET') };
}

async function harness(client: OutlookClient) {
  return createTestHarness((s: McpServer) => registerWriteTools(s, client));
}

async function confirmed(h: TestHarness, name: string, args: Record<string, unknown>) {
  const first = parseToolResult<{ confirmToken?: string }>(await h.callTool(name, args));
  expect(first.confirmToken, JSON.stringify(first)).toBeTruthy();
  return h.callTool(name, { ...args, confirmToken: first.confirmToken });
}

const text = (r: { content?: unknown }) => JSON.stringify(r.content);

const eTime = {
  subject: 'ADP eTime',
  start: '2026-12-10T09:00:00',
  end: '2026-12-10T09:30:00',
  teamsMeeting: false,
  recurrence: { pattern: 'weekly', interval: 2, daysOfWeek: ['thursday'] },
};

// ── create ──────────────────────────────────────────────────────────────────

describe('outlook_create_event settings', () => {
  it('previews show-as and reminder in words and writes nothing', async () => {
    const { client, writes } = stub();
    const h = await harness(client);
    const first = await h.callTool('outlook_create_event', { ...eTime, showAs: 'free', reminderMinutesBeforeStart: 15 });
    expect(parseToolResult<{ status?: string }>(first).status).toBe('confirmation-required');
    expect(text(first)).toContain('Show as: Free');
    expect(text(first)).toContain('Reminder: 15 minutes before');
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('POSTs ShowAs and the reminder with the series (they apply to every occurrence)', async () => {
    const { client, writes } = stub();
    const h = await harness(client);
    const res = parseToolResult<Ev>(
      await confirmed(h, 'outlook_create_event', { ...eTime, showAs: 'free', reminderMinutesBeforeStart: 15 }),
    );
    expect(writes()).toHaveLength(1);
    expect(writes()[0].body).toMatchObject({
      ShowAs: 'Free',
      IsReminderOn: true,
      ReminderMinutesBeforeStart: 15,
      Recurrence: { Pattern: { Type: 'Weekly', Interval: 2 } },
    });
    expect(res).toMatchObject({ created: true, ShowAs: 'Free', IsReminderOn: true, ReminderMinutesBeforeStart: 15 });
    expect(res).not.toHaveProperty('warning');
    await h.close();
  });

  it('maps every show-as value to Outlook REST enum names', async () => {
    const want = { free: 'Free', workingElsewhere: 'WorkingElsewhere', tentative: 'Tentative', busy: 'Busy', oof: 'Oof' };
    for (const [showAs, ShowAs] of Object.entries(want)) {
      const { client, writes } = stub();
      const h = await harness(client);
      await confirmed(h, 'outlook_create_event', { ...eTime, showAs });
      expect((writes()[0].body as Ev).ShowAs).toBe(ShowAs);
      await h.close();
    }
  });

  it('binds the token to show-as: a changed value is refused', async () => {
    const { client, writes } = stub();
    const h = await harness(client);
    const first = parseToolResult<{ confirmToken?: string }>(
      await h.callTool('outlook_create_event', { ...eTime, showAs: 'free' }),
    );
    const changed = await h.callTool('outlook_create_event', { ...eTime, showAs: 'busy', confirmToken: first.confirmToken });
    expect(changed.isError).toBe(true);
    expect(parseToolResult<{ error?: string }>(changed).error).toBe('DRAFT_CHANGED');
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('binds the token to the reminder: a changed time is refused', async () => {
    const { client, writes } = stub();
    const h = await harness(client);
    const first = parseToolResult<{ confirmToken?: string }>(
      await h.callTool('outlook_create_event', { ...eTime, reminderMinutesBeforeStart: 15 }),
    );
    const changed = await h.callTool('outlook_create_event', {
      ...eTime,
      reminderMinutesBeforeStart: 30,
      confirmToken: first.confirmToken,
    });
    expect(changed.isError).toBe(true);
    expect(parseToolResult<{ error?: string }>(changed).error).toBe('DRAFT_CHANGED');
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('refuses isReminderOn:false with a reminder time', async () => {
    const { client, writes } = stub();
    const h = await harness(client);
    const res = await h.callTool('outlook_create_event', { ...eTime, isReminderOn: false, reminderMinutesBeforeStart: 15 });
    expect(res.isError).toBe(true);
    expect(text(res)).toMatch(/isReminderOn/);
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('turns the reminder off, or on at Outlook\'s default time', async () => {
    for (const [isReminderOn, line] of [
      [false, 'Reminder: off'],
      [true, 'Reminder: on'],
    ] as const) {
      const { client, writes } = stub();
      const h = await harness(client);
      const first = await h.callTool('outlook_create_event', { ...eTime, isReminderOn });
      expect(text(first)).toContain(line);
      await confirmed(h, 'outlook_create_event', { ...eTime, isReminderOn });
      expect(writes()[0].body).toMatchObject({ IsReminderOn: isReminderOn });
      expect(writes()[0].body).not.toHaveProperty('ReminderMinutesBeforeStart');
      await h.close();
    }
  });

  it('reads reminder times in words', async () => {
    const cases: [number, string][] = [
      [0, 'Reminder: at the start time'],
      [5, 'Reminder: 5 minutes before'],
      [60, 'Reminder: 1 hour before'],
      [720, 'Reminder: 12 hours before'],
      [1440, 'Reminder: 1 day before'],
      [10080, 'Reminder: 1 week before'],
    ];
    for (const [minutes, line] of cases) {
      const { client } = stub();
      const h = await harness(client);
      expect(text(await h.callTool('outlook_create_event', { ...eTime, reminderMinutesBeforeStart: minutes }))).toContain(line);
      await h.close();
    }
  });

  it('refuses a reminder time out of range or fractional', async () => {
    for (const reminderMinutesBeforeStart of [-1, 40321, 1.5]) {
      const { client, writes } = stub();
      const h = await harness(client);
      const res = await h.callTool('outlook_create_event', { ...eTime, reminderMinutesBeforeStart });
      expect(res.isError, String(reminderMinutesBeforeStart)).toBe(true);
      expect(writes()).toHaveLength(0);
      await h.close();
    }
  });

  it('sets sensitivity, categories and response-requested, previewed in words', async () => {
    const { client, writes } = stub();
    const h = await harness(client);
    const args = { ...eTime, sensitivity: 'private', categories: ['Admin', 'Payroll'], responseRequested: false };
    const first = await h.callTool('outlook_create_event', args);
    expect(text(first)).toContain('Private');
    expect(text(first)).toContain('Categories: Admin, Payroll');
    expect(text(first)).toMatch(/No responses requested/);
    await confirmed(h, 'outlook_create_event', args);
    expect(writes()[0].body).toMatchObject({
      Sensitivity: 'Private',
      Categories: ['Admin', 'Payroll'],
      ResponseRequested: false,
    });
    await h.close();
  });

  it('maps every sensitivity to Outlook REST enum names', async () => {
    const want = { normal: 'Normal', personal: 'Personal', private: 'Private', confidential: 'Confidential' };
    for (const [sensitivity, Sensitivity] of Object.entries(want)) {
      const { client, writes } = stub();
      const h = await harness(client);
      await confirmed(h, 'outlook_create_event', { ...eTime, sensitivity });
      expect((writes()[0].body as Ev).Sensitivity).toBe(Sensitivity);
      await h.close();
    }
  });

  it('sends none of the settings when none are given', async () => {
    const { client, writes } = stub();
    const h = await harness(client);
    await confirmed(h, 'outlook_create_event', eTime);
    for (const key of ['ShowAs', 'IsReminderOn', 'ReminderMinutesBeforeStart', 'IsAllDay', 'Sensitivity', 'Categories', 'ResponseRequested']) {
      expect(writes()[0].body).not.toHaveProperty(key);
    }
    await h.close();
  });

  it('warns when the created event does not show a setting as sent', async () => {
    const { client } = stub();
    (client.write as ReturnType<typeof vi.fn>).mockImplementation(async (_m: string, _p: string, body: Ev) => ({
      Id: 'new-1',
      OnlineMeeting: {},
      ...body,
      ShowAs: 'Busy',
    }));
    const h = await harness(client);
    const res = parseToolResult<Ev>(await confirmed(h, 'outlook_create_event', { ...eTime, showAs: 'free' }));
    expect(res.created).toBe(true);
    expect(String(res.warning)).toMatch(/ShowAs/);
    await h.close();
  });

  it('re-reads the settings when the create response leaves them out', async () => {
    const { client, calls } = stub();
    (client.write as ReturnType<typeof vi.fn>).mockImplementation(async () => ({ Id: 'new-1' }));
    (client.get as ReturnType<typeof vi.fn>).mockImplementation(async (path: string) => {
      calls.push({ method: 'GET', path });
      if (path.includes('MailboxSettings')) return { TimeZone: ZONE };
      return { Id: 'new-1', ShowAs: 'Free', IsReminderOn: true, ReminderMinutesBeforeStart: 15 };
    });
    const h = await harness(client);
    const res = parseToolResult<Ev>(
      await confirmed(h, 'outlook_create_event', { ...eTime, showAs: 'free', reminderMinutesBeforeStart: 15 }),
    );
    expect(calls.some((c) => c.method === 'GET' && c.path.startsWith('/me/events/new-1'))).toBe(true);
    expect(res).not.toHaveProperty('warning');
    await h.close();
  });

  describe('all day', () => {
    const allDay = { subject: 'Offsite', teamsMeeting: false, isAllDay: true };

    it('takes a date-only start, defaults the end to the next day, and previews "All day"', async () => {
      const { client, writes } = stub();
      const h = await harness(client);
      const args = { ...allDay, start: '2026-12-10' };
      const first = await h.callTool('outlook_create_event', args);
      expect(text(first)).toContain('All day');
      await confirmed(h, 'outlook_create_event', args);
      expect(writes()[0].body).toMatchObject({
        IsAllDay: true,
        Start: { DateTime: '2026-12-10T00:00:00', TimeZone: ZONE },
        End: { DateTime: '2026-12-11T00:00:00', TimeZone: ZONE },
      });
      await h.close();
    });

    it('rolls the default end over a month and year boundary', async () => {
      const { client, writes } = stub();
      const h = await harness(client);
      await confirmed(h, 'outlook_create_event', { ...allDay, start: '2026-12-31' });
      expect((writes()[0].body as { End: Ev }).End.DateTime).toBe('2027-01-01T00:00:00');
      await h.close();
    });

    it('accepts midnight times and a multi-day end', async () => {
      const { client, writes } = stub();
      const h = await harness(client);
      await confirmed(h, 'outlook_create_event', { ...allDay, start: '2026-12-10T00:00:00', end: '2026-12-12' });
      expect(writes()[0].body).toMatchObject({
        Start: { DateTime: '2026-12-10T00:00:00' },
        End: { DateTime: '2026-12-12T00:00:00' },
      });
      await h.close();
    });

    it('refuses a time that is not midnight', async () => {
      const { client, writes } = stub();
      const h = await harness(client);
      const res = await h.callTool('outlook_create_event', { ...allDay, start: '2026-12-10T09:00:00' });
      expect(res.isError).toBe(true);
      expect(text(res)).toMatch(/midnight/i);
      expect(writes()).toHaveLength(0);
      await h.close();
    });

    it('refuses a time with an offset', async () => {
      const { client, writes } = stub();
      const h = await harness(client);
      const res = await h.callTool('outlook_create_event', { ...allDay, start: '2026-12-10T00:00:00Z' });
      expect(res.isError).toBe(true);
      expect(writes()).toHaveLength(0);
      await h.close();
    });

    it('refuses an end that is not after the start', async () => {
      const { client, writes } = stub();
      const h = await harness(client);
      const res = await h.callTool('outlook_create_event', { ...allDay, start: '2026-12-10', end: '2026-12-10' });
      expect(res.isError).toBe(true);
      expect(text(res)).toMatch(/end/i);
      expect(writes()).toHaveLength(0);
      await h.close();
    });

    it('still needs an end for a timed event', async () => {
      const { client, writes } = stub();
      const h = await harness(client);
      const res = await h.callTool('outlook_create_event', { subject: 'x', start: '2026-12-10T09:00:00', teamsMeeting: false });
      expect(res.isError).toBe(true);
      expect(text(res)).toMatch(/end/);
      expect(writes()).toHaveLength(0);
      await h.close();
    });

    it('works with a recurrence: the startDate check reads the normalised date', async () => {
      const { client, writes } = stub();
      const h = await harness(client);
      const recurring = { ...allDay, start: '2026-12-10', recurrence: { ...eTime.recurrence, startDate: '2026-12-10' } };
      await confirmed(h, 'outlook_create_event', recurring);
      expect(writes()[0].body).toMatchObject({
        IsAllDay: true,
        Recurrence: { Range: { StartDate: '2026-12-10' } },
      });
      const wrong = await h.callTool('outlook_create_event', {
        ...recurring,
        recurrence: { ...eTime.recurrence, startDate: '2026-12-17' },
      });
      expect(wrong.isError).toBe(true);
      expect(text(wrong)).toMatch(/startDate/);
      await h.close();
    });
  });

  it('describes the new parameters', async () => {
    const { client } = stub();
    const h = await harness(client);
    const { tools } = await h.client.listTools();
    for (const name of ['outlook_create_event', 'outlook_update_event']) {
      const t = tools.find((x) => x.name === name);
      for (const p of ['showAs', 'isReminderOn', 'reminderMinutesBeforeStart', 'isAllDay', 'sensitivity', 'categories', 'responseRequested']) {
        expect(t?.inputSchema.properties, `${name}.${p}`).toHaveProperty(p);
      }
      expect(t?.description).toMatch(/whole series/);
    }
    const update = tools.find((x) => x.name === 'outlook_update_event');
    expect(update?.inputSchema.properties).toHaveProperty('addCategories');
    expect(update?.inputSchema.properties).toHaveProperty('removeCategories');
    await h.close();
  });
});

// ── update ──────────────────────────────────────────────────────────────────

describe('outlook_update_event settings', () => {
  const master = {
    Id: 'm1',
    Subject: 'ADP eTime',
    IsOrganizer: true,
    Type: 'SeriesMaster',
    Start: { DateTime: '2026-12-10T09:00:00.0000000', TimeZone: ZONE },
    End: { DateTime: '2026-12-10T09:30:00.0000000', TimeZone: ZONE },
    Attendees: [],
    OnlineMeeting: {},
    ShowAs: 'Busy',
    IsReminderOn: false,
    ReminderMinutesBeforeStart: 15,
    IsAllDay: false,
    Sensitivity: 'Normal',
    Categories: ['Admin', 'Old'],
    ResponseRequested: true,
  };

  it("sets a series master's show-as and reminder, previewed and verified", async () => {
    const { client, writes } = stub(master);
    const h = await harness(client);
    const args = { id: 'm1', showAs: 'free', reminderMinutesBeforeStart: 15 };
    const first = await h.callTool('outlook_update_event', args);
    expect(text(first)).toContain('Show as: Free');
    expect(text(first)).toContain('Reminder: 15 minutes before');
    const res = parseToolResult<Ev>(await confirmed(h, 'outlook_update_event', args));
    expect(writes()).toEqual([
      {
        method: 'PATCH',
        path: '/me/events/m1',
        body: { ShowAs: 'Free', IsReminderOn: true, ReminderMinutesBeforeStart: 15 },
      },
    ]);
    expect(res).toMatchObject({ updated: true });
    expect(res).not.toHaveProperty('warning');
    await h.close();
  });

  it('binds the token to show-as and to the reminder', async () => {
    for (const [a, b] of [
      [{ showAs: 'free' }, { showAs: 'tentative' }],
      [{ reminderMinutesBeforeStart: 15 }, { reminderMinutesBeforeStart: 60 }],
    ]) {
      const { client, writes } = stub(master);
      const h = await harness(client);
      const first = parseToolResult<{ confirmToken?: string }>(await h.callTool('outlook_update_event', { id: 'm1', ...a }));
      const changed = await h.callTool('outlook_update_event', { id: 'm1', ...b, confirmToken: first.confirmToken });
      expect(changed.isError).toBe(true);
      expect(parseToolResult<{ error?: string }>(changed).error).toBe('DRAFT_CHANGED');
      expect(writes()).toHaveLength(0);
      await h.close();
    }
  });

  it('refuses isReminderOn:false with a reminder time', async () => {
    const { client, writes } = stub(master);
    const h = await harness(client);
    const res = await h.callTool('outlook_update_event', { id: 'm1', isReminderOn: false, reminderMinutesBeforeStart: 5 });
    expect(res.isError).toBe(true);
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('sets sensitivity, response-requested and replaces categories', async () => {
    const { client, writes } = stub(master);
    const h = await harness(client);
    const args = { id: 'm1', sensitivity: 'private', responseRequested: false, categories: ['Payroll'] };
    const first = await h.callTool('outlook_update_event', args);
    expect(text(first)).toContain('Private');
    expect(text(first)).toContain('Categories: Payroll');
    const res = parseToolResult<Ev>(await confirmed(h, 'outlook_update_event', args));
    expect(writes()[0].body).toEqual({ Sensitivity: 'Private', ResponseRequested: false, Categories: ['Payroll'] });
    expect(res.updated).toBe(true);
    await h.close();
  });

  it('edits the current categories with addCategories / removeCategories', async () => {
    const { client, writes } = stub(master);
    const h = await harness(client);
    const args = { id: 'm1', addCategories: ['Payroll', 'admin'], removeCategories: ['old'] };
    const first = await h.callTool('outlook_update_event', args);
    expect(text(first)).toContain('Categories: Admin, Payroll');
    await confirmed(h, 'outlook_update_event', args);
    expect(writes()[0].body).toEqual({ Categories: ['Admin', 'Payroll'] });
    await h.close();
  });

  it('refuses categories together with addCategories / removeCategories', async () => {
    const { client, writes } = stub(master);
    const h = await harness(client);
    const res = await h.callTool('outlook_update_event', { id: 'm1', categories: ['A'], addCategories: ['B'] });
    expect(res.isError).toBe(true);
    expect(text(res)).toMatch(/categories/);
    expect(writes()).toHaveLength(0);
    await h.close();
  });

  it('applies settings to one occurrence when given an occurrence id', async () => {
    const { client, writes } = stub({ ...master, Id: 'o1', Type: 'Occurrence', SeriesMasterId: 'm1' });
    const h = await harness(client);
    const first = await h.callTool('outlook_update_event', { id: 'o1', showAs: 'oof' });
    expect(text(first)).toMatch(/this occurrence only/i);
    await confirmed(h, 'outlook_update_event', { id: 'o1', showAs: 'oof' });
    expect(writes()[0]).toMatchObject({ method: 'PATCH', path: '/me/events/o1', body: { ShowAs: 'Oof' } });
    await h.close();
  });

  it('says a series master change applies to the whole series', async () => {
    const { client } = stub(master);
    const h = await harness(client);
    expect(text(await h.callTool('outlook_update_event', { id: 'm1', showAs: 'free' }))).toMatch(/whole series/i);
    await h.close();
  });

  it('warns about every setting the re-read does not show', async () => {
    const { client } = stub(master);
    (client.write as ReturnType<typeof vi.fn>).mockImplementation(async () => ({}));
    const h = await harness(client);
    const res = parseToolResult<Ev>(
      await confirmed(h, 'outlook_update_event', {
        id: 'm1',
        showAs: 'free',
        reminderMinutesBeforeStart: 30,
        sensitivity: 'private',
        categories: ['X'],
        responseRequested: false,
      }),
    );
    expect(res.updated).toBe(false);
    for (const key of ['ShowAs', 'IsReminderOn', 'ReminderMinutesBeforeStart', 'Sensitivity', 'Categories', 'ResponseRequested']) {
      expect(String(res.warning)).toContain(key);
    }
    await h.close();
  });

  describe('all day', () => {
    const single = { ...master, Id: 's1', Type: 'SingleInstance' };

    it('makes a timed event all day on its own date', async () => {
      const { client, writes } = stub(single);
      const h = await harness(client);
      const first = await h.callTool('outlook_update_event', { id: 's1', isAllDay: true });
      expect(text(first)).toContain('All day');
      const res = parseToolResult<Ev>(await confirmed(h, 'outlook_update_event', { id: 's1', isAllDay: true }));
      expect(writes()[0].body).toEqual({
        IsAllDay: true,
        Start: { DateTime: '2026-12-10T00:00:00', TimeZone: ZONE },
        End: { DateTime: '2026-12-11T00:00:00', TimeZone: ZONE },
      });
      expect(res).not.toHaveProperty('warning');
      await h.close();
    });

    it('takes date-only start/end with isAllDay', async () => {
      const { client, writes } = stub(single);
      const h = await harness(client);
      await confirmed(h, 'outlook_update_event', { id: 's1', isAllDay: true, start: '2026-12-14', end: '2026-12-16' });
      expect(writes()[0].body).toMatchObject({
        Start: { DateTime: '2026-12-14T00:00:00' },
        End: { DateTime: '2026-12-16T00:00:00' },
      });
      await h.close();
    });

    it('keeps an all-day event all day when only its start moves', async () => {
      const { client, writes } = stub({
        ...single,
        IsAllDay: true,
        Start: { DateTime: '2026-12-10T00:00:00.0000000', TimeZone: ZONE },
        End: { DateTime: '2026-12-12T00:00:00.0000000', TimeZone: ZONE },
      });
      const h = await harness(client);
      await confirmed(h, 'outlook_update_event', { id: 's1', start: '2026-12-20' });
      expect(writes()[0].body).toEqual({
        Start: { DateTime: '2026-12-20T00:00:00', TimeZone: ZONE },
        End: { DateTime: '2026-12-22T00:00:00', TimeZone: ZONE },
      });
      await h.close();
    });

    it('refuses a non-midnight time on an all-day event', async () => {
      const { client, writes } = stub(single);
      const h = await harness(client);
      const res = await h.callTool('outlook_update_event', { id: 's1', isAllDay: true, start: '2026-12-14T09:00:00' });
      expect(res.isError).toBe(true);
      expect(text(res)).toMatch(/midnight/i);
      expect(writes()).toHaveLength(0);
      await h.close();
    });

    it('needs start and end to turn all day off', async () => {
      const { client, writes } = stub({ ...single, IsAllDay: true });
      const h = await harness(client);
      const res = await h.callTool('outlook_update_event', { id: 's1', isAllDay: false });
      expect(res.isError).toBe(true);
      expect(text(res)).toMatch(/start.*end/);
      expect(writes()).toHaveLength(0);
      await h.close();
    });

    it('turns all day off with new times', async () => {
      const { client, writes } = stub({ ...single, IsAllDay: true });
      const h = await harness(client);
      await confirmed(h, 'outlook_update_event', {
        id: 's1',
        isAllDay: false,
        start: '2026-12-10T09:00:00',
        end: '2026-12-10T10:00:00',
      });
      expect(writes()[0].body).toMatchObject({
        IsAllDay: false,
        Start: { DateTime: '2026-12-10T09:00:00' },
        End: { DateTime: '2026-12-10T10:00:00' },
      });
      await h.close();
    });

    it('makes a recurring master all day with its series starting on the same date', async () => {
      const { client, writes } = stub(master);
      const h = await harness(client);
      await confirmed(h, 'outlook_update_event', {
        id: 'm1',
        isAllDay: true,
        recurrence: { pattern: 'weekly', interval: 2, daysOfWeek: ['thursday'], startDate: '2026-12-10' },
      });
      expect(writes()[0].body).toMatchObject({
        IsAllDay: true,
        Start: { DateTime: '2026-12-10T00:00:00' },
        Recurrence: { Range: { StartDate: '2026-12-10' } },
      });
      await h.close();
    });
  });
});

// ── read side ───────────────────────────────────────────────────────────────

describe('event views show the settings', () => {
  const record = {
    Id: 'e1',
    Subject: 'ADP eTime',
    ShowAs: 'Free',
    IsReminderOn: true,
    ReminderMinutesBeforeStart: 15,
    Sensitivity: 'Private',
    Categories: ['Payroll'],
    IsAllDay: false,
  };

  it('projects reminder, sensitivity and categories in every view', () => {
    for (const view of [compactEvent, detailedEvent, fullEvent]) {
      expect(view(record)).toMatchObject({
        ShowAs: 'Free',
        IsReminderOn: true,
        ReminderMinutesBeforeStart: 15,
        Sensitivity: 'Private',
        Categories: ['Payroll'],
      });
    }
  });

  it('keeps IsReminderOn:false but drops a reminder time that is off, and empty categories', () => {
    const v = compactEvent({ ...record, IsReminderOn: false, Categories: [] });
    expect(v.IsReminderOn).toBe(false);
    expect(v).not.toHaveProperty('ReminderMinutesBeforeStart');
    expect(v).not.toHaveProperty('Categories');
  });

  it('selects them when listing events', async () => {
    const client = {
      get: vi.fn(async (path: string) => (path.includes('MailboxSettings') ? { TimeZone: ZONE } : { value: [] })),
    } as unknown as OutlookClient;
    const h = await createTestHarness((s: McpServer) => registerCalendarTools(s, client));
    await h.callTool('outlook_list_events', { start: '2026-12-01', end: '2026-12-31' });
    const calls = (client.get as ReturnType<typeof vi.fn>).mock.calls;
    const viewCall = calls.find((c: unknown[]) => String(c[0]).includes('/me/calendarview'));
    const select = String((viewCall?.[1] as { query?: { $select?: string } })?.query?.$select).split(',');
    for (const field of ['IsReminderOn', 'ReminderMinutesBeforeStart', 'Sensitivity', 'Categories', 'ShowAs', 'IsAllDay']) {
      expect(select, field).toContain(field);
    }
    await h.close();
  });
});

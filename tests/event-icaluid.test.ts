import { describe, expect, it, vi } from 'vitest';
import { createTestHarness } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { registerCalendarTools } from '../src/tools/calendar.js';
import type { OutlookClient } from '../src/client.js';
import { compactEvent, detailedEvent, fullEvent } from '../src/view.js';

/**
 * The Teams MCP's teams_find_meeting_chat matches an event to its meeting chat
 * by iCalUId or join link, so the event tools must hand both over.
 */
const GOID = '040000008200E00074C5B7101A82E00800000000D0A2C1E4F1F0DA01000000000000000010000000ABCDEF';
const JOIN = 'https://teams.microsoft.com/l/meetup-join/19%3ameeting_abc%40thread.v2/0?context=%7b%7d';
const ev = { Id: 'e1', Subject: 'Sync', ICalUId: GOID, OnlineMeeting: { JoinUrl: JOIN }, OnlineMeetingUrl: '' };

describe('events carry the ids that find their Teams meeting chat', () => {
  it('outlook_get_event (detailed) and the full view show ICalUId and JoinUrl', () => {
    for (const view of [detailedEvent, fullEvent]) {
      expect(view(ev)).toMatchObject({ ICalUId: GOID, JoinUrl: JOIN });
    }
  });

  it('the list view stays lean: no JoinUrl, but ICalUId to match on', () => {
    const v = compactEvent(ev);
    expect(v).toMatchObject({ ICalUId: GOID });
    expect(v).not.toHaveProperty('JoinUrl');
  });

  it("outlook_list_events asks Outlook for iCalUId, in Outlook's own casing", async () => {
    const client = {
      get: vi.fn(async (path: string) =>
        path.includes('MailboxSettings') ? { TimeZone: 'Eastern Standard Time' } : { value: [] },
      ),
    } as unknown as OutlookClient;
    const h = await createTestHarness((s: McpServer) => registerCalendarTools(s, client));
    try {
      await h.callTool('outlook_list_events', { start: '2026-12-01', end: '2026-12-02' });
    } finally {
      await h.close();
    }
    const viewCall = (client.get as ReturnType<typeof vi.fn>).mock.calls.find((c: unknown[]) =>
      String(c[0]).includes('/me/calendarview'),
    );
    const select = String((viewCall?.[1] as { query?: { $select?: string } })?.query?.$select).split(',');
    expect(select).toContain('iCalUId');
  });
});

/**
 * Outlook REST sends this one property as `iCalUId` (lower-case i), unlike its
 * PascalCase neighbours: a live export (2026-12-04) selected `ICalUId` without
 * a 400 yet every record came back with no ical_uid. Read either casing.
 */
describe("Outlook's own iCalUId casing", () => {
  const live = { Id: 'e2', Subject: 'Sync', iCalUId: GOID };
  it('the views read iCalUId', () => {
    for (const view of [compactEvent, detailedEvent, fullEvent]) {
      expect(view(live as never)).toMatchObject({ ICalUId: GOID });
    }
  });
});

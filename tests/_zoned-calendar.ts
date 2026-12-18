import { type Mock, vi } from 'vitest';
import { toIsoWithOffset, zonedWallTimeToInstant } from '@chrischall/mcp-utils';
import type { OutlookClient } from '../src/client.js';

/** A Windows zone name beside the IANA zone the fake computes its clock with. */
export interface TestZone {
  windows: string;
  iana: string;
}
export const EASTERN: TestZone = { windows: 'Eastern Standard Time', iana: 'America/New_York' };
export const TOKYO: TestZone = { windows: 'Tokyo Standard Time', iana: 'Asia/Tokyo' };
const ZONES = [EASTERN, TOKYO, { windows: 'UTC', iana: 'UTC' }];

interface Ev {
  id: string;
  /** Wall-clock time in the mailbox zone. */
  start: string;
  end: string;
  allDay?: boolean;
}

type Get = (url: string, opts?: { prefer?: string; query?: Record<string, unknown> }) => Promise<unknown>;
export type Fake = OutlookClient & Record<'get' | 'getAbsolute', Mock<Get>>;
const BASE = 'https://outlook.office.com/api/v2.0/me/calendarview';

/**
 * A calendar that behaves as calendarview does: it keeps instants, returns
 * what overlaps [startDateTime, endDateTime), prints times in the `Prefer`
 * zone (UTC without one) and pages by `$top`/`$skip`. All-day events print as
 * midnights, whichever zone is asked for: an assumption, not verified against
 * Outlook.
 */
export function calendarOf(mailbox: TestZone, events: Ev[]): () => Fake {
  const stored = events
    .map((e) => ({ ...e, s: zonedWallTimeToInstant(e.start, mailbox.iana), t: zonedWallTimeToInstant(e.end, mailbox.iana) }))
    .sort((a, b) => a.s.getTime() - b.s.getTime());
  const serve = (p: URLSearchParams, prefer: string | undefined) => {
    const windows = /outlook\.timezone="([^"]+)"/.exec(prefer ?? '')?.[1] ?? 'UTC';
    const iana = ZONES.find((z) => z.windows === windows)!.iana;
    const from = Date.parse(p.get('startDateTime')!);
    const to = Date.parse(p.get('endDateTime')!);
    const top = Number(p.get('$top'));
    const skip = Number(p.get('$skip') ?? 0);
    const print = (at: Date, wall: string, allDay?: boolean) => ({
      DateTime: `${allDay ? `${wall}:00` : toIsoWithOffset(at, iana).slice(0, 19)}.0000000`,
      TimeZone: windows,
    });
    const hits = stored.filter((e) => e.s.getTime() < to && e.t.getTime() > from);
    const next = new URLSearchParams(p);
    next.set('$skip', String(skip + top));
    return {
      value: hits.slice(skip, skip + top).map((e) => ({
        Id: e.id,
        IsAllDay: e.allDay ?? false,
        Start: print(e.s, e.start, e.allDay),
        End: print(e.t, e.end, e.allDay),
      })),
      ...(hits.length > skip + top ? { '@odata.nextLink': `${BASE}?${next.toString().replace(/%24/g, '$')}` } : {}),
    };
  };
  return () =>
    ({
      get: vi.fn(async (path: string, o?: { prefer?: string; query?: Record<string, unknown> }) =>
        path.includes('MailboxSettings')
          ? { TimeZone: mailbox.windows }
          : serve(new URLSearchParams(Object.entries(o?.query ?? {}).map(([k, v]) => [k, String(v)])), o?.prefer),
      ),
      getAbsolute: vi.fn(async (url: string, o?: { prefer?: string }) => serve(new URL(url).searchParams, o?.prefer)),
    }) as unknown as Fake;
}

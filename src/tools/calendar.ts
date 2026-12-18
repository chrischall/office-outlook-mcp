import { z } from 'zod';
import type { McpServer } from '@modelcontextprotocol/server';
import { briefDate, briefLine, briefResult, briefViewParam, McpToolError, minifiedResult, resolveView, viewParam } from '@chrischall/mcp-utils';
import { MAILBOX_WRITERS, mailboxUntrusted, UNTRUSTED_DESCRIPTION_SUFFIX } from './_untrusted.js';
import type { OutlookClient } from '../client.js';
import { BRIEF_UNTITLED, spaced, workMeta } from './_hints.js';
import {
  compactEvent,
  detailedEvent,
  fullEvent,
  projectCollection,
  type OutlookEvent,
  VIEWS,
} from '../view.js';
import { fetchPage, nextLinkParam, plainCollection } from './_paging.js';
import { daysOfLink, dayWindow, fetchEnd, fetchStart, judgeEvent, judgeSeriesStart, readDays, type Verdict, withDays } from './_dayWindow.js';
import { mailboxTimeZone } from '../timezone.js';

const EVENT_SELECT =
  'Id,Subject,Start,End,Location,Organizer,IsAllDay,IsCancelled,ShowAs,OnlineMeetingUrl,OnlineMeeting,BodyPreview,' +
  // The decision fields (see compactEvent): your response, organizer or not, series or one-off.
  'IsOrganizer,ResponseStatus,ResponseRequested,Type,SeriesMasterId,Recurrence,' +
  // How it alerts and who may see it.
  'IsReminderOn,ReminderMinutesBeforeStart,Sensitivity,Categories,' +
  // The id a Teams meeting chat is matched on. Outlook answers it as `iCalUId`.
  'iCalUId';

/**
 * An Outlook `DateTimeTimeZone` for a caller-supplied time.
 *
 * A wall-clock time ("2026-10-12T09:00:00") is read in `zone`, matching
 * outlook_create_event. One carrying `Z` or an offset already names its
 * instant, so it is converted to UTC rather than having its offset silently
 * ignored and re-read in the mailbox zone.
 */
function dateTimeTimeZone(value: string, zone: string): { DateTime: string; TimeZone: string } {
  if (/(Z|[+-]\d{2}:?\d{2})$/i.test(value)) {
    const d = new Date(value);
    if (!Number.isNaN(d.getTime())) {
      return { DateTime: d.toISOString().replace(/\.\d{3}Z$/, ''), TimeZone: 'UTC' };
    }
  }
  return { DateTime: value, TimeZone: zone };
}

function assertWindow(start: string, end: string): void {
  const a = Date.parse(start);
  const b = Date.parse(end);
  if (!Number.isNaN(a) && !Number.isNaN(b) && b <= a) {
    throw new McpToolError(`The window ends (${end}) before it starts (${start}).`, {
      hint: '`end` must be later than `start`.',
    });
  }
}

/** An OData string literal: single quotes doubled. */
const odataString = (v: string): string => `'${v.replace(/'/g, "''")}'`;

/** Naive `YYYY-MM-DDTHH:mm:ss` (a wall-clock time in some zone) as ms, read as if UTC so no DST skew creeps in. */
const naiveMs = (dt: string): number => Date.parse(`${dt.slice(0, 19)}Z`);
const fromNaiveMs = (ms: number): string => new Date(ms).toISOString().slice(0, 19);

/** Reject a window shorter than the meeting before Outlook turns it into a 500. */
function assertFits(start: string, end: string, minutes: number): void {
  const a = Date.parse(start);
  const b = Date.parse(end);
  if (!Number.isNaN(a) && !Number.isNaN(b) && (b - a) / 60_000 < minutes) {
    throw new McpToolError(`The window (${start} to ${end}) is shorter than the ${minutes}-minute meeting.`, {
      hint: '`end` must be at least `durationMinutes` after `start`.',
    });
  }
}

/** Most pages one call reads to fill `limit` from a window of days. */
const MAX_DAY_PAGES = 20;
/**
 * Fewest rows asked for while filling a window of days. The fetch starts up to
 * a day early, so pages of a small `limit` would crawl through the day before.
 */
const MIN_DAY_PAGE = 50;

const NOT_REACHED = 'the days asked for were not reached yet, so this does not mean they are empty';

const UNSURE_DAY_NOTE =
  "Some event times did not come back in the calendar's own time zone, so events just outside the days asked for may be included. Check each event's TimeZone, or pass `timeZone`.";

const UNSURE_DAY_BRIEF = 'time zone unknown: events just outside the days asked for may be included';

/** `$top` in a link, which Outlook may write percent-encoded. */
const TOP = /([?&])(?:\$|%24)top=(\d+)/i;

/** The event list with a `$top` forced onto a nextLink, for paging in bigger bites. */
function withTop(link: string, top: number): string {
  return TOP.test(link) ? link.replace(TOP, `$1$$top=${top}`) : `${link}${link.includes('?') ? '&' : '?'}$top=${top}`;
}

interface EventPage {
  value?: OutlookEvent[];
  '@odata.nextLink'?: string;
}

/**
 * Fill `limit` events from a window of days, whose fetch also returns
 * the neighbouring days. `read(url, top)` gets a raw page (the first when
 * `url` is undefined); `keep` drops the rows outside the window.
 *
 * Pages are read larger than needed. One that holds more than is wanted is
 * asked for again, cut at the row that fills the limit, so the link returned
 * is Outlook's own and resumes exactly there. A full answer looks ahead, so a
 * link is returned only when another event in the days exists, or when that
 * could not be learned.
 *
 * `limit` can be exceeded, by the rest of one page, when that shorter re-read
 * fails or carries no link: going over is safer than losing events.
 */
async function fillDays(
  read: (url: string | undefined, top: number) => Promise<EventPage>,
  keep: (e: OutlookEvent) => boolean,
  url: string | undefined,
  limit: number,
): Promise<EventPage> {
  const rows: OutlookEvent[] = [];
  let envelope: EventPage | undefined;
  let next = url;
  for (let n = 0; n < MAX_DAY_PAGES; n++) {
    const want = limit - rows.length;
    let page: EventPage;
    try {
      page = await read(next, Math.max(want, MIN_DAY_PAGE));
    } catch (e) {
      // Only looking ahead: the answer is complete, so keep it and its link.
      if (want === 0) break;
      throw e;
    }
    if (!Array.isArray(page?.value)) {
      if (envelope === undefined) return page;
      break;
    }
    envelope ??= page;
    let kept = page.value.filter(keep);
    if (kept.length > want) {
      if (want === 0) break;
      const cut = page.value.indexOf(kept[want - 1]) + 1;
      // With no shorter page, or no link on it to resume from, the long page
      // already in hand is returned whole: over `limit`, but nothing is lost.
      const shorter = await read(next, cut).catch(() => undefined);
      if (shorter?.['@odata.nextLink'] && Array.isArray(shorter.value)) {
        page = shorter;
        kept = shorter.value.filter(keep);
      }
      rows.push(...kept);
      next = page['@odata.nextLink'];
      break;
    }
    rows.push(...kept);
    next = page['@odata.nextLink'];
    if (!next) break;
  }
  const { '@odata.nextLink': _link, ...rest } = envelope as EventPage;
  return { ...rest, value: rows, ...(next ? { '@odata.nextLink': withTop(next, limit) } : {}) };
}

/** Whether a series master's range still reaches into [start, end]. Unparseable dates keep the series. */
function seriesActiveIn(e: OutlookEvent, start: string | undefined, end: string | undefined): boolean {
  const ws = start ? Date.parse(start) : NaN;
  const we = end ? Date.parse(end) : NaN;
  const first = e.Start?.DateTime ? Date.parse(`${e.Start.DateTime.slice(0, 19)}Z`) : NaN;
  if (!Number.isNaN(we) && !Number.isNaN(first) && first > we) return false;
  const range = e.Recurrence?.Range as { Type?: string; EndDate?: string } | undefined;
  const last = range?.Type === 'EndDate' && range.EndDate ? Date.parse(`${range.EndDate}T23:59:59Z`) : NaN;
  return !(!Number.isNaN(ws) && !Number.isNaN(last) && last < ws);
}

/** Outlook pads times to 7 fractional digits; that is noise to a reader. */
function trimTime(dt: string | undefined): string | undefined {
  return dt?.replace(/\.0+$/, '');
}

interface EmailAddressed {
  EmailAddress?: { Address?: string; Name?: string };
}

interface MeetingTimeSuggestion {
  Confidence?: number;
  OrganizerAvailability?: string;
  SuggestionReason?: string;
  MeetingTimeSlot?: {
    Start?: { DateTime?: string };
    End?: { DateTime?: string };
  };
  AttendeeAvailability?: { Availability?: string; Attendee?: EmailAddressed }[];
}

interface ScheduleInformation {
  ScheduleId?: string;
  Error?: unknown;
  AvailabilityView?: string;
  ScheduleItems?: {
    Status?: string;
    Subject?: string;
    Location?: string;
    Start?: { DateTime?: string };
    End?: { DateTime?: string };
  }[];
}

/** One event as a brief line: subject — start — cancelled, or your response. */
function briefEvent(e: OutlookEvent): string {
  const response = e.ResponseStatus?.Response;
  const status = e.IsCancelled
    ? 'cancelled'
    : response && response !== 'None'
      ? spaced(response)
      : 'scheduled';
  return briefLine({ title: e.Subject, date: briefDate(e.Start?.DateTime), status }, { untitled: BRIEF_UNTITLED });
}

const attendeeList = (what: string) =>
  z.array(z.string().min(3)).describe(`Email addresses of ${what}`);

/** One list from the two names callers use for the same thing (`attendees`, `people`), deduplicated. */
function peopleOf(attendees: string[] | undefined, people: string[] | undefined): string[] {
  const all = [...new Set([...(attendees ?? []), ...(people ?? [])])];
  if (all.length === 0) {
    throw new McpToolError('No one to look up.', { hint: 'Pass `attendees` (or its alias `people`): email addresses.' });
  }
  return all;
}

/** AvailabilityView character -> status word. */
const VIEW_STATUS = ['free', 'tentative', 'busy', 'oof', 'workingElsewhere'];
const freeCell = (c: string): boolean => c === '0' || c === '4';
/** A schedule entry's own error means its calendar could not be read. */
const unreadable = (p: ScheduleInformation): boolean => p.Error !== undefined && p.Error !== null;

interface GridArgs {
  start: string;
  end: string;
  durationMinutes?: number;
  checkSlot?: boolean;
  granularityMinutes?: 5 | 10 | 15;
  maxCandidates?: number;
  subject?: string;
  optionalAttendees?: string[];
}

/**
 * checkSlot and granularityMinutes, answered from free/busy: Outlook's
 * suggestion engine only offers :00 and :30, so the grid is read from
 * getSchedule's AvailabilityView (one character per interval) instead.
 */
async function gridSearch(client: OutlookClient, args: GridArgs, who: string[], zone: string): Promise<Record<string, unknown>> {
  const from = dateTimeTimeZone(args.start, zone);
  const to = dateTimeTimeZone(args.end, zone);
  const step = args.checkSlot === true ? 5 : (args.granularityMinutes as number);
  const t0 = naiveMs(from.DateTime);
  const t1 = naiveMs(to.DateTime);
  const data = await client.post<{ value?: ScheduleInformation[] }>(
    '/me/calendar/getschedule',
    { Schedules: who, StartTime: from, EndTime: to, AvailabilityViewInterval: step },
    { prefer: `outlook.timezone="${from.TimeZone}"` },
  );
  const rows = data?.value ?? [];
  const notVisible = rows.filter(unreadable).map((p) => p.ScheduleId);
  const visible = rows.filter((p) => !unreadable(p));
  const cellsFree = (p: ScheduleInformation, i: number, n: number) =>
    Array.from({ length: n }, (_, k) => (p.AvailabilityView ?? '')[i + k] ?? '0').every(freeCell);
  const workingHours = 'Computed from free/busy; working hours are not considered.';
  if (args.checkSlot === true) {
    const cells = Math.max(1, Math.ceil((t1 - t0) / 60_000 / step));
    const conflicts = visible.flatMap((p) =>
      Array.from({ length: cells }, (_, k) => (p.AvailabilityView ?? '')[k] ?? '0')
        .filter((c) => !freeCell(c))
        .slice(0, 1)
        .map((c) => ({ Who: p.ScheduleId, Availability: VIEW_STATUS[Number(c)] ?? 'unknown' })),
    );
    return {
      timeZone: from.TimeZone,
      slot: { Start: fromNaiveMs(t0), End: fromNaiveMs(t1) },
      slotFree: conflicts.length === 0 && notVisible.length === 0,
      conflicts,
      ...(notVisible.length ? { notVisible, note: 'Some calendars could not be read, so the slot is not confirmed free.' } : {}),
      workingHours,
    };
  }
  const length = args.durationMinutes as number;
  const need = Math.ceil(length / step);
  const suggestions: Record<string, unknown>[] = [];
  for (let t = t0; t + length * 60_000 <= t1 && suggestions.length < (args.maxCandidates ?? 10); t += step * 60_000) {
    const i = (t - t0) / (step * 60_000);
    if (!visible.every((p) => cellsFree(p, i, need))) continue;
    const startS = fromNaiveMs(t);
    const endS = fromNaiveMs(t + length * 60_000);
    suggestions.push({
      Start: startS,
      End: endS,
      createEventArgs: {
        ...(args.subject !== undefined ? { subject: args.subject } : {}),
        start: startS,
        end: endS,
        timeZone: zone,
        attendees: who,
        ...(args.optionalAttendees?.length ? { optionalAttendees: args.optionalAttendees } : {}),
      },
    });
  }
  return {
    timeZone: from.TimeZone,
    count: suggestions.length,
    suggestions,
    ...(notVisible.length ? { notVisible, note: 'Calendars that could not be read were ignored.' } : {}),
    workingHours,
  };
}

export function registerCalendarTools(server: McpServer, client: OutlookClient): void {
  server.registerTool(
    'outlook_list_events',
    {
      description:
        'List calendar events in a date window. This uses the calendar VIEW, which expands recurring series into their individual occurrences — the right tool for "what is on my schedule". Times are returned in `timeZone` when given. Every event carries `Type`, `SeriesMasterId` (on an occurrence: its series\' id) and, on a series master, `Recurrence` in words. To find recurring meetings, filter server-side in ONE call: `subjectContains`, `organizerOnly`, `excludeAllDay` and `type` (SingleInstance, Occurrence, Exception or SeriesMaster). `type: "SeriesMaster"` lists the series themselves (their own ids and recurrence, one row per series) that are still running in the window; the window then only selects which series are active. `start` and `end` may be bare days (YYYY-MM-DD): both are then INCLUSIVE whole days in `timeZone` (default: the mailbox zone), so one day is the same date twice; an event that overlaps them is returned. Paging: pass a previous `nextLink` ALONE and unchanged (the link carries the window, and for bare days their time zone; a `type: "SeriesMaster"` page also needs the same `start`, `end` and `timeZone`); `limit` may then go up to 1000 (first page: max 200). view:"raw" returns Outlook\'s records as-is and uncapped; the list carries no Attendees in any view — outlook_get_event returns them.' +
        ' ' + UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('whats-on', { canonical: true, when: { start: 'start', end: 'end' }, aliases: ['calendar', 'meetings', 'schedule', 'agenda', 'appointments', 'work calendar'] }),
      inputSchema: z.object({
        view: briefViewParam(VIEWS, 'A brief status is "cancelled" or your response (accepted, organizer, not responded, …). A last line `-- more` means another page exists: re-ask without "brief" for its nextLink.'),
        start: z
          .string()
          .min(1)
          .optional()
          .describe('Window start: a day (2026-09-20, from its first minute) or an ISO 8601 time (2026-09-20T00:00:00Z). Required unless `nextLink` is given.'),
        end: z.string().min(1).optional().describe('Window end: a day (2026-09-20, INCLUSIVE, to its last minute) or an ISO 8601 time. Required unless `nextLink` is given.'),
        timeZone: z
          .string()
          .optional()
          .describe(
            'Windows time-zone name for the returned times and for bare-day `start`/`end`, e.g. "Eastern Standard Time" (default: the mailbox zone). NOT an IANA name like America/New_York.',
          ),
        subjectContains: z.string().min(1).optional().describe('Only events whose subject contains this text (case-insensitive)'),
        organizerOnly: z.boolean().optional().describe('Only events you organize'),
        excludeAllDay: z.boolean().optional().describe('Drop all-day events (PTO, holidays, birthdays)'),
        type: z
          .enum(['SingleInstance', 'Occurrence', 'Exception', 'SeriesMaster'])
          .optional()
          .describe('Only this kind of event. "SeriesMaster" lists whole series (with master ids and recurrence) instead of occurrences.'),
        limit: z
          .number()
          .int()
          .min(1)
          .max(1000)
          .optional()
          .describe('Max events (default 50; at most 200 on a first page, up to 1000 with `nextLink`)'),
        nextLink: nextLinkParam,
      }),
    },
    async ({ view, start, end, timeZone, subjectContains, organizerOnly, excludeAllDay, type, limit, nextLink }) => {
      if (nextLink === undefined) {
        if (!start || !end) {
          throw new McpToolError('`start` and `end` are required.', {
            hint: 'Give the window, or pass a previous result\'s `nextLink` alone to continue it.',
          });
        }
        if (limit !== undefined && limit > 200) {
          throw new McpToolError('`limit` is at most 200 on a first page.', {
            hint: 'Ask for up to 200, then pass the returned `nextLink` with a larger `limit` (up to 1000) to continue.',
          });
        }
      }
      // A series list pages /me/events, which has no window of its own: the
      // window only filters rows here, so a page of one needs it again.
      const pagingMasters = nextLink !== undefined && /\/events(?:[?/]|$)/i.test(nextLink.split('#')[0]);
      if (pagingMasters && (!start || !end)) {
        throw new McpToolError('A page of a series list needs its window.', {
          hint: 'Pass the same `start` and `end` with the `nextLink`.',
        });
      }
      const masters = type === 'SeriesMaster' || pagingMasters;
      const link = nextLink !== undefined ? readDays(nextLink) : undefined;
      // The days a link carries were judged in its zone, so its later pages are too.
      const zone = (masters ? undefined : link?.days?.zone) ?? timeZone ?? (await mailboxTimeZone(client));
      const days =
        link !== undefined && !masters
          ? link.days
            ? { ...link.days, zone }
            : daysOfLink(link.url, start, end, zone)
          : dayWindow(start, end, zone);
      const filter = [
        subjectContains !== undefined ? `contains(Subject,${odataString(subjectContains)})` : '',
        organizerOnly ? 'IsOrganizer eq true' : '',
        excludeAllDay ? 'IsAllDay eq false' : '',
        type !== undefined ? `Type eq ${odataString(type)}` : '',
      ].filter(Boolean);
      const select = { $select: EVENT_SELECT, $top: limit ?? 50 };
      const query = masters
        ? { ...select, ...(filter.length ? { $filter: filter.join(' and ') } : {}) }
        : {
            startDateTime: days?.from !== undefined ? fetchStart(days.from) : start,
            endDateTime: days?.through !== undefined ? fetchEnd(days.through) : end,
            ...select,
            $orderby: 'Start/DateTime',
            ...(filter.length ? { $filter: filter.join(' and ') } : {}),
          };
      const needle = subjectContains?.toLowerCase();
      const verdict = (e: OutlookEvent): Verdict =>
        days === undefined ? 'in' : masters ? judgeSeriesStart(e, days) : judgeEvent(e, days);
      // Belt and braces: whatever Outlook did not filter is filtered here, still before any projection.
      const keep = (e: OutlookEvent): boolean =>
        (needle === undefined || (e.Subject ?? '').toLowerCase().includes(needle)) &&
        (!organizerOnly || e.IsOrganizer !== false) &&
        (!excludeAllDay || e.IsAllDay !== true) &&
        (type === undefined || e.Type === undefined || e.Type === type) &&
        (!masters || seriesActiveIn(e, start, days?.through !== undefined ? undefined : end)) &&
        verdict(e) !== 'out';
      const read = (url: string | undefined, top?: number) =>
        fetchPage<EventPage>(
          client,
          url !== undefined && top !== undefined ? withTop(url, top) : url,
          masters ? '/me/events' : '/me/calendarview',
          {
            query: top !== undefined ? { ...query, $top: top } : query,
            ...(zone ? { prefer: `outlook.timezone="${zone}"` } : {}),
          },
        );
      let data: EventPage;
      if (days !== undefined && !masters) {
        const linkTop = TOP.exec(link?.url ?? '')?.[2];
        data = await fillDays(read, keep, link?.url, limit ?? (Number(linkTop) || 50));
        if (data?.['@odata.nextLink']) data['@odata.nextLink'] = withDays(data['@odata.nextLink'], days);
      } else {
        data = await read(link?.url, limit);
        if (Array.isArray(data?.value)) data.value = data.value.filter(keep);
      }
      const shown = Array.isArray(data?.value) ? data.value : [];
      const unsure = shown.some((e) => verdict(e) === 'unsure');
      const notReached = days !== undefined && !masters && shown.length === 0 && Boolean(data?.['@odata.nextLink']);
      if (view === 'brief') {
        return briefResult(shown.map(briefEvent), {
          ...(unsure ? { header: [UNSURE_DAY_BRIEF] } : {}),
          // An error note, because it is what keeps `-- none` from being printed.
          ...(notReached ? { errors: [NOT_REACHED] } : {}),
          more: Boolean(data?.['@odata.nextLink']),
          whoWrote: MAILBOX_WRITERS,
        });
      }
      const v = resolveView(view, VIEWS);
      if (v === 'raw') return mailboxUntrusted(data);
      const listing = projectCollection(data, v === 'full' ? fullEvent : compactEvent, 'event');
      const dayNote = notReached ? `Follow nextLink: ${NOT_REACHED}.` : unsure ? UNSURE_DAY_NOTE : undefined;
      return mailboxUntrusted(dayNote !== undefined ? { ...listing, dayNote } : listing);
    },
  );

  server.registerTool(
    'outlook_get_event',
    {
      description:
        'Get one calendar event with its attendees and their responses. Attendees come back in EVERY view, including the default compact one — all of them, uncapped (no 20-address cap as on a message\'s To/Cc). The event\'s time is labelled with its zone in the `TimeZone` field (the mailbox zone unless you pass `timeZone`); the same instant read in another zone shows a different clock time, so read `TimeZone`, not just the clock. view:"full" adds the Teams join link, body preview and web link; view:"raw" returns Outlook\'s untouched record.' +
        ' ' + UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('lookup'),
      inputSchema: z.object({
        view: viewParam(VIEWS),
        id: z.string().min(1).describe('Event Id from outlook_list_events'),
        timeZone: z.string().optional().describe('Windows time-zone name for returned times'),
      }),
    },
    async ({ view, id, timeZone }) => {
      const zone = timeZone ?? (await mailboxTimeZone(client));
      const data = await client.get<OutlookEvent>(
        `/me/events/${encodeURIComponent(id)}`,
        zone ? { prefer: `outlook.timezone="${zone}"` } : {},
      );
      const v = resolveView(view, VIEWS);
      if (v === 'raw') return mailboxUntrusted(data);
      return mailboxUntrusted(v === 'full' ? fullEvent(data) : detailedEvent(data));
    },
  );

  server.registerTool(
    'outlook_list_calendars',
    {
      description: 'List the calendars in the mailbox, for picking one to read or write against.',
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('lookup'),
      inputSchema: z.object({
        view: viewParam(VIEWS),
        nextLink: nextLinkParam,
      }),
    },
    async ({ view, nextLink }) => {
      const data = await fetchPage<{
        value?: Record<string, unknown>[];
        '@odata.nextLink'?: string;
      }>(client, nextLink, '/me/calendars', { query: { $select: 'Id,Name,Color,CanEdit,Owner' } });
      if (resolveView(view, VIEWS) === 'raw') return minifiedResult(data);
      return minifiedResult(plainCollection(data));
    },
  );

  server.registerTool(
    'outlook_find_meeting_times',
    {
      description:
        "Find times when people can meet — Outlook's Scheduling Assistant. Give the attendees, a search window and a duration; Outlook checks everyone's free/busy (and the signed-in user's, as organizer) and returns ranked candidate slots with each attendee's availability. By default only working hours are searched. Use this to answer \"when can X and Y meet?\"; then book with outlook_create_event — each suggestion carries `createEventArgs` (times, zone and attendees; `subject` too when given here) to pass to it as-is. `start`/`end` are local wall-clock times in `timeZone` (default: the mailbox zone), and returned slots are in that zone too. view: 'raw' returns Outlook's response as-is, without `createEventArgs`." +
        ' ' + UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('lookup', { aliases: ['free time', 'when can we meet'] }),
      inputSchema: z.object({
        view: viewParam(VIEWS),
        attendees: attendeeList('required attendees (same as `people`; give either)').min(1).optional(),
        people: attendeeList('required attendees — alias of `attendees`, the name outlook_get_schedule uses').min(1).optional(),
        optionalAttendees: attendeeList('optional attendees').optional(),
        subject: z
          .string()
          .optional()
          .describe("Meeting title, carried into each suggestion's createEventArgs; not sent to Outlook"),
        start: z.string().min(1).describe('Earliest the meeting may start, e.g. 2026-10-12T09:00:00'),
        end: z.string().min(1).describe('Latest the meeting may end, e.g. 2026-10-16T17:00:00'),
        durationMinutes: z
          .number()
          .int()
          .min(5)
          .max(1440)
          .optional()
          .describe('Meeting length in minutes. `end` - `start` must be at least this. Optional with checkSlot (the window IS the slot).'),
        checkSlot: z
          .boolean()
          .optional()
          .describe('Answer "is exactly start-end free for these people" (e.g. 14:35-14:55) instead of searching: returns slotFree and who conflicts. Uses free/busy, so working hours are not considered.'),
        granularityMinutes: z
          .union([z.literal(5), z.literal(10), z.literal(15)])
          .optional()
          .describe('Offer start times every 5, 10 or 15 minutes (Outlook alone only suggests :00 and :30). Computed from free/busy, so working hours are not considered; your own calendar is included only if you list your address.'),
        timeZone: z
          .string()
          .optional()
          .describe('Windows time-zone name, e.g. "Eastern Standard Time". Defaults to the MAILBOX time zone.'),
        maxCandidates: z.number().int().min(1).max(50).optional().describe('Max suggestions (default 10)'),
        workingHoursOnly: z
          .boolean()
          .optional()
          .describe("Only suggest times inside working hours (default true). false searches around the clock."),
        minimumAttendeePercentage: z
          .number()
          .min(0)
          .max(100)
          .optional()
          .describe('Lowest confidence (0-100) a slot needs to be suggested. Lower it to see slots where not everyone is free.'),
        isOrganizerOptional: z
          .boolean()
          .optional()
          .describe("true when the signed-in user need not attend, so their own calendar is ignored"),
      }),
    },
    async (args) => {
      assertWindow(args.start, args.end);
      const who = peopleOf(args.attendees, args.people);
      if (args.durationMinutes === undefined && args.checkSlot !== true) {
        throw new McpToolError('`durationMinutes` is required.', { hint: 'Give the meeting length, or pass checkSlot: true to test the exact start-end slot.' });
      }
      if (args.durationMinutes !== undefined && args.checkSlot !== true) assertFits(args.start, args.end, args.durationMinutes);
      const zone = args.timeZone ?? (await mailboxTimeZone(client)) ?? 'UTC';
      if (args.checkSlot === true || args.granularityMinutes !== undefined) {
        return mailboxUntrusted(await gridSearch(client, args, who, zone));
      }
      const durationMinutes = args.durationMinutes as number;
      const body = {
        Attendees: [
          ...who.map((Address) => ({ Type: 'Required', EmailAddress: { Address } })),
          ...(args.optionalAttendees ?? []).map((Address) => ({
            Type: 'Optional',
            EmailAddress: { Address },
          })),
        ],
        TimeConstraint: {
          ActivityDomain: args.workingHoursOnly === false ? 'Unrestricted' : 'Work',
          Timeslots: [
            { Start: dateTimeTimeZone(args.start, zone), End: dateTimeTimeZone(args.end, zone) },
          ],
        },
        MeetingDuration: `PT${durationMinutes}M`,
        MaxCandidates: args.maxCandidates ?? 10,
        ReturnSuggestionReasons: true,
        ...(args.minimumAttendeePercentage !== undefined
          ? { MinimumAttendeePercentage: args.minimumAttendeePercentage }
          : {}),
        ...(args.isOrganizerOptional !== undefined
          ? { IsOrganizerOptional: args.isOrganizerOptional }
          : {}),
      };
      const data = await client.post<{
        EmptySuggestionsReason?: string;
        MeetingTimeSuggestions?: MeetingTimeSuggestion[];
      }>('/me/findmeetingtimes', body, { prefer: `outlook.timezone="${zone}"` });
      if (resolveView(args.view, VIEWS) === 'raw') return mailboxUntrusted(data);
      const suggestions = (data?.MeetingTimeSuggestions ?? []).map((s) => {
        const start = trimTime(s.MeetingTimeSlot?.Start?.DateTime);
        const end = trimTime(s.MeetingTimeSlot?.End?.DateTime);
        return {
          Start: start,
          End: end,
          Confidence: s.Confidence,
          Organizer: s.OrganizerAvailability,
          Attendees: Object.fromEntries(
            (s.AttendeeAvailability ?? []).map((a) => [
              a.Attendee?.EmailAddress?.Address ?? a.Attendee?.EmailAddress?.Name ?? '?',
              a.Availability,
            ]),
          ),
          Reason: s.SuggestionReason,
          // outlook_create_event's input for this slot, so booking it is a
          // straight hand-off. The slot came back in `zone` (the Prefer header),
          // which is also the zone create reads wall-clock times in. A slot
          // without times cannot be booked, so it gets no args.
          ...(start && end
            ? {
                createEventArgs: {
                  ...(args.subject !== undefined ? { subject: args.subject } : {}),
                  start,
                  end,
                  timeZone: zone,
                  attendees: who,
                  ...(args.optionalAttendees?.length
                    ? { optionalAttendees: args.optionalAttendees }
                    : {}),
                },
              }
            : {}),
        };
      });
      return mailboxUntrusted({
        timeZone: zone,
        count: suggestions.length,
        suggestions,
        // Outlook explains an empty result ("AttendeesUnavailable", ...); an
        // empty list without it reads as "nobody is ever free".
        ...(data?.EmptySuggestionsReason
          ? { emptySuggestionsReason: data.EmptySuggestionsReason }
          : {}),
      });
    },
  );

  server.registerTool(
    'outlook_get_schedule',
    {
      description:
        "Get people's free/busy blocks for a time window — the grid view of Outlook's Scheduling Assistant. Returns each person's busy, tentative and out-of-office items under `Busy` (with subject and location where their calendar shares them); items that do not block time (marked free, working elsewhere) are listed apart under `NotBusy`. `CalendarVisible: false` means that person's calendar could not be read (no access) — different from `Busy: []`, which is a visible, empty calendar. `people` and `attendees` are the same argument. Use outlook_find_meeting_times to have Outlook pick slots instead. `start`/`end` are local wall-clock times in `timeZone` (default: the mailbox zone)." +
        ' ' + UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('lookup', { aliases: ['free busy', 'availability'] }),
      inputSchema: z.object({
        view: viewParam(VIEWS),
        people: attendeeList('people (or rooms) to look up (same as `attendees`; give either)').min(1).max(100).optional(),
        attendees: attendeeList('alias of `people`, the name outlook_find_meeting_times uses').min(1).max(100).optional(),
        start: z.string().min(1).describe('Window start, e.g. 2026-10-12T09:00:00'),
        end: z.string().min(1).describe('Window end, e.g. 2026-10-12T17:00:00'),
        timeZone: z
          .string()
          .optional()
          .describe('Windows time-zone name, e.g. "Eastern Standard Time". Defaults to the MAILBOX time zone.'),
        intervalMinutes: z
          .number()
          .int()
          .min(5)
          .max(1440)
          .optional()
          .describe('Slot size for the raw view\'s AvailabilityView string (default 30)'),
      }),
    },
    async ({ view, people: peopleArg, attendees, start, end, timeZone, intervalMinutes }) => {
      assertWindow(start, end);
      const people = peopleOf(attendees, peopleArg);
      const zone = timeZone ?? (await mailboxTimeZone(client)) ?? 'UTC';
      const data = await client.post<{ value?: ScheduleInformation[] }>(
        '/me/calendar/getschedule',
        {
          Schedules: people,
          StartTime: dateTimeTimeZone(start, zone),
          EndTime: dateTimeTimeZone(end, zone),
          AvailabilityViewInterval: intervalMinutes ?? 30,
        },
        { prefer: `outlook.timezone="${zone}"` },
      );
      if (resolveView(view, VIEWS) === 'raw') return mailboxUntrusted(data);
      const schedules = (data?.value ?? []).map((p) => {
        // An unresolvable or unshared calendar must not read as "free all day".
        if (unreadable(p)) {
          return {
            Who: p.ScheduleId,
            CalendarVisible: false,
            Note: "Calendar not visible to you (no access or unknown address), so nothing is known about this person's time. This is NOT the same as free.",
            Error: p.Error,
          };
        }
        const items = (p.ScheduleItems ?? []).map((i) => ({
          Start: trimTime(i.Start?.DateTime),
          End: trimTime(i.End?.DateTime),
          Status: i.Status,
          ...(i.Subject ? { Subject: i.Subject } : {}),
          ...(i.Location ? { Location: i.Location } : {}),
        }));
        const blocks = (i: { Status?: string }) => ['busy', 'tentative', 'oof'].includes((i.Status ?? '').toLowerCase());
        const notBusy = items.filter((i) => !blocks(i));
        return {
          Who: p.ScheduleId,
          CalendarVisible: true,
          Busy: items.filter(blocks),
          // Items that do not block time (free, working elsewhere): kept apart so they never read as busy.
          ...(notBusy.length ? { NotBusy: notBusy } : {}),
        };
      });
      return mailboxUntrusted({ timeZone: zone, schedules });
    },
  );
}

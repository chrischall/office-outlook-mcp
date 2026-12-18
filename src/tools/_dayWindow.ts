import { McpToolError, shiftIsoDate } from '@chrischall/mcp-utils';
import type { OutlookEvent } from '../view.js';

/**
 * A calendar window given as bare days (`YYYY-MM-DD`), both INCLUSIVE, in the
 * zone the event times are printed in.
 *
 * Turning such a day into an instant needs the zone's offset, and Outlook's
 * zones are Windows names, which neither `Intl` nor this repo can resolve.
 * Nor do this API's docs say how calendarview reads a bound without an offset.
 * So nothing is converted: the request asks for every instant that is that day
 * ANYWHERE on earth (explicit `Z`, see {@link fetchStart}/{@link fetchEnd}),
 * and the rows are then judged on their own printed wall clock, which Outlook
 * has already put in the right zone, DST included.
 */
export interface DayWindow {
  /** First day, when `start` was a bare day. */
  from?: string;
  /** Last day (inclusive), when `end` was a bare day. */
  through?: string;
  /** The Windows zone the days are in; undefined when it could not be learned. */
  zone?: string;
}

const BARE_DAY = /^\d{4}-\d{2}-\d{2}$/;
const HOUR = 3_600_000;

function bareDay(which: string, value: string | undefined): string | undefined {
  if (value === undefined || !BARE_DAY.test(value)) return undefined;
  // shiftIsoDate would roll 2026-02-30 into March.
  const ms = Date.parse(`${value}T00:00:00Z`);
  if (Number.isNaN(ms) || new Date(ms).toISOString().slice(0, 10) !== value) {
    throw new McpToolError(`\`${which}\` is not a real date: ${value}`, { hint: 'Give a calendar day as YYYY-MM-DD.' });
  }
  return value;
}

/** The bare days among `start`/`end`, or undefined when neither is one. */
export function dayWindow(start: string | undefined, end: string | undefined, zone: string | undefined): DayWindow | undefined {
  const from = bareDay('start', start);
  const through = bareDay('end', end);
  if (from === undefined && through === undefined) return undefined;
  if (from !== undefined && through !== undefined && through < from) {
    throw new McpToolError(`The window ends (${through}) before it starts (${from}).`, {
      hint: 'Both days are inclusive; for one day give the same date twice.',
    });
  }
  return { from, through, zone };
}

/** The earliest instant `day` begins anywhere (UTC+14). */
export const fetchStart = (day: string): string => `${shiftIsoDate(day, -1)}T10:00:00Z`;
/** The latest instant `day` ends anywhere (UTC-12). */
export const fetchEnd = (day: string): string => `${shiftIsoDate(day, 1)}T12:00:00Z`;

/** A printed wall-clock time as ms, read as if UTC: only ever compared with other wall-clock times. */
const wallMs = (dt: string | undefined): number => (dt ? Date.parse(`${dt.slice(0, 19)}Z`) : NaN);
const dayStartMs = (day: string): number => Date.parse(`${day}T00:00:00Z`);
const dayEndMs = (day: string): number => dayStartMs(shiftIsoDate(day, 1));

/**
 * Whether the event's printed clock can be read in the window's zone. An
 * all-day event printed at midnight is a calendar date, whatever its label.
 *
 * UNVERIFIED: that Outlook prints all-day events as midnights in whatever zone
 * is asked for. One it shifts instead is judged on its printed times like a
 * timed event, so it is kept on every day it then overlaps (at worst a
 * neighbouring day too), never lost.
 */
function readable(e: OutlookEvent, zone: string | undefined): boolean {
  if (e.IsAllDay === true && /T00:00/.test(e.Start?.DateTime ?? '')) return true;
  if (zone === undefined) return false;
  const label = e.Start?.TimeZone;
  return label === undefined || label.trim().toLowerCase() === zone.trim().toLowerCase();
}

/** `unsure`: the row may be outside the days, but its local day cannot be told, so it is kept. */
export type Verdict = 'in' | 'out' | 'unsure';

/** Whether an event overlaps the days. One ending exactly as the first day begins does not. */
export function judgeEvent(e: OutlookEvent, w: DayWindow): Verdict {
  const start = wallMs(e.Start?.DateTime);
  if (Number.isNaN(start) || !readable(e, w.zone)) return 'unsure';
  const end = wallMs(e.End?.DateTime);
  if (w.through !== undefined && start >= dayEndMs(w.through)) return 'out';
  if (w.from !== undefined && start < dayStartMs(w.from) && !(end > dayStartMs(w.from))) {
    return Number.isNaN(end) ? 'unsure' : 'out';
  }
  return 'in';
}

/** Whether a series has begun by the end of the last day. Its own end is judged by the caller. */
export function judgeSeriesStart(e: OutlookEvent, w: DayWindow): Verdict {
  const first = wallMs(e.Start?.DateTime);
  if (w.through === undefined || Number.isNaN(first) || first < dayEndMs(w.through)) return 'in';
  // Two zones' clocks differ by at most 26 hours (UTC+14 against UTC-12).
  return !readable(e, w.zone) && first < dayEndMs(w.through) + 26 * HOUR ? 'unsure' : 'out';
}

/**
 * The days travel with a `nextLink` as its URL fragment, since the link's own
 * query holds only the wider fetch. A fragment is never sent to Outlook.
 */
export function withDays(link: string, w: DayWindow): string {
  const p = new URLSearchParams();
  for (const k of ['from', 'through', 'zone'] as const) if (w[k] !== undefined) p.set(k, w[k]);
  return `${link.split('#')[0]}#${p.toString()}`;
}

/**
 * The days of a `nextLink` that lost its fragment, from `start`/`end` passed
 * beside it. Only when the link's own bounds are the fetch for those days:
 * any other link ignores `start` and `end`, as documented.
 */
export function daysOfLink(url: string, start: string | undefined, end: string | undefined, zone: string | undefined): DayWindow | undefined {
  const q = new URLSearchParams(url.split('?')[1] ?? '');
  const from = start !== undefined && BARE_DAY.test(start) ? start : undefined;
  const through = end !== undefined && BARE_DAY.test(end) ? end : undefined;
  if (from !== undefined && q.get('startDateTime') !== fetchStart(from)) return undefined;
  if (through !== undefined && q.get('endDateTime') !== fetchEnd(through)) return undefined;
  return dayWindow(from, through, zone);
}

/** Split a `nextLink` into the link Outlook gave and the days it carries, if any. */
export function readDays(link: string): { url: string; days?: DayWindow } {
  const [url, fragment] = link.split('#');
  if (!fragment) return { url };
  const p = new URLSearchParams(fragment);
  const days = dayWindow(p.get('from') ?? undefined, p.get('through') ?? undefined, p.get('zone') ?? undefined);
  return days ? { url, days } : { url };
}

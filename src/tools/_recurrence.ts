/**
 * Recurring events: the `recurrence` argument of outlook_create_event and
 * outlook_update_event, its mapping onto Outlook REST v2.0's
 * `PatternedRecurrence`, and a plain-words reading of one.
 *
 * The wire shape is Graph's recurrence object in Outlook REST's PascalCase —
 * keys AND enum values (`{ Pattern: { Type: "Weekly", Interval: 2, DaysOfWeek:
 * ["Thursday"], FirstDayOfWeek: "Sunday" }, Range: { Type: "NoEnd", StartDate:
 * "2026-12-10", RecurrenceTimeZone } }`). Mock-verified only: no live series
 * has been created through this server yet.
 */
import { z } from 'zod';
import { McpToolError } from '@chrischall/mcp-utils';

const DAYS = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'] as const;
const PATTERNS = [
  'daily',
  'weekly',
  'absoluteMonthly',
  'relativeMonthly',
  'absoluteYearly',
  'relativeYearly',
] as const;
const INDEXES = ['first', 'second', 'third', 'fourth', 'last'] as const;
const MONTHS = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
];

type Pattern = (typeof PATTERNS)[number];

const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;

function isRealDate(s: string): boolean {
  if (!DATE_RE.test(s)) return false;
  const [y, m, d] = s.split('-').map(Number);
  const t = new Date(Date.UTC(y, m - 1, d));
  return t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d;
}

const dateParam = (what: string) =>
  z
    .string()
    .refine(isRealDate, { message: `${what} must be a calendar date, YYYY-MM-DD` })
    .optional();

/** Which optional pattern fields each pattern type needs, and which it allows. */
const FIELDS: Record<Pattern, { needs: string[]; allows: string[] }> = {
  daily: { needs: [], allows: [] },
  weekly: { needs: ['daysOfWeek'], allows: ['daysOfWeek', 'firstDayOfWeek'] },
  absoluteMonthly: { needs: ['dayOfMonth'], allows: ['dayOfMonth'] },
  relativeMonthly: { needs: ['daysOfWeek'], allows: ['daysOfWeek', 'index'] },
  absoluteYearly: { needs: ['dayOfMonth', 'month'], allows: ['dayOfMonth', 'month'] },
  relativeYearly: { needs: ['daysOfWeek', 'month'], allows: ['daysOfWeek', 'index', 'month'] },
};
const PATTERN_FIELDS = ['daysOfWeek', 'firstDayOfWeek', 'dayOfMonth', 'month', 'index'] as const;

export const recurrenceInput = z
  .object({
    pattern: z
      .enum(PATTERNS)
      .describe(
        'daily; weekly (needs daysOfWeek); absoluteMonthly (dayOfMonth, e.g. the 15th); relativeMonthly (daysOfWeek + index, e.g. the second Thursday); absoluteYearly (month + dayOfMonth); relativeYearly (month + daysOfWeek + index).',
      ),
    interval: z
      .number()
      .int()
      .min(1)
      .default(1)
      .describe('Repeat every N days/weeks/months/years (default 1). Every other week = 2.'),
    daysOfWeek: z
      .array(z.enum(DAYS))
      .min(1)
      .optional()
      .describe('Lower-case day names, e.g. ["thursday"]. For weekly and the relative patterns.'),
    firstDayOfWeek: z
      .enum(DAYS)
      .optional()
      .describe('Weekly only: the day a week starts on, which decides which weeks count for interval > 1 (default sunday).'),
    dayOfMonth: z.number().int().min(1).max(31).optional().describe('1-31. For absoluteMonthly and absoluteYearly.'),
    month: z.number().int().min(1).max(12).optional().describe('1-12. For the yearly patterns.'),
    index: z
      .enum(INDEXES)
      .optional()
      .describe('Which of the month\'s matching weekdays, for the relative patterns (default first).'),
    startDate: dateParam('startDate').describe(
      "YYYY-MM-DD. Defaults to the event's start date and, if given, must equal it — move the event's `start` to start the series on another day.",
    ),
    endDate: dateParam('endDate').describe(
      'YYYY-MM-DD, the last day the series may fall on. Give this OR occurrences; neither means no end date.',
    ),
    occurrences: z
      .number()
      .int()
      .min(1)
      .optional()
      .describe('How many times the event happens in all. Give this OR endDate; neither means no end date.'),
    recurrenceTimeZone: z
      .string()
      .optional()
      .describe('Windows zone name for the series dates. Defaults to the event\'s time zone.'),
  })
  .superRefine((r, ctx) => {
    const spec = FIELDS[r.pattern];
    for (const f of spec.needs) {
      if (r[f as keyof typeof r] === undefined) {
        ctx.addIssue({ code: 'custom', path: [f], message: `A ${r.pattern} recurrence needs ${f}.` });
      }
    }
    for (const f of PATTERN_FIELDS) {
      if (r[f] !== undefined && !spec.allows.includes(f)) {
        ctx.addIssue({
          code: 'custom',
          path: [f],
          message: `${f} does not apply to a ${r.pattern} recurrence${spec.allows.length ? ` (it takes ${spec.allows.join(', ')})` : ''}.`,
        });
      }
    }
    if (r.endDate !== undefined && r.occurrences !== undefined) {
      ctx.addIssue({
        code: 'custom',
        path: ['occurrences'],
        message: 'Give endDate or occurrences, not both.',
      });
    }
    if (r.startDate && r.endDate && r.endDate < r.startDate) {
      ctx.addIssue({
        code: 'custom',
        path: ['endDate'],
        message: `endDate (${r.endDate}) is before startDate (${r.startDate}).`,
      });
    }
  })
  .describe(
    'Make this a recurring series, e.g. every other Thursday: { pattern: "weekly", interval: 2, daysOfWeek: ["thursday"] }. Ends on endDate, after `occurrences`, or never (neither given). The series starts on the event\'s start date.',
  );

export type RecurrenceInput = z.infer<typeof recurrenceInput>;

/** Outlook REST v2.0 `PatternedRecurrence`, as sent. */
export interface OutlookRecurrence {
  Pattern: {
    Type: string;
    Interval: number;
    DaysOfWeek?: string[];
    FirstDayOfWeek?: string;
    DayOfMonth?: number;
    Month?: number;
    Index?: string;
  };
  Range: {
    Type: 'NoEnd' | 'EndDate' | 'Numbered';
    StartDate: string;
    EndDate?: string;
    NumberOfOccurrences?: number;
    RecurrenceTimeZone?: string;
  };
}

/** A recurrence as Outlook may return it: any field may be missing or zeroed. */
export interface StoredRecurrence {
  Pattern?: Partial<Record<keyof OutlookRecurrence['Pattern'], unknown>>;
  Range?: Partial<Record<keyof OutlookRecurrence['Range'], unknown>>;
}

const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);

function weekdayOf(date: string): string {
  const [y, m, d] = date.split('-').map(Number);
  return DAYS[new Date(Date.UTC(y, m - 1, d)).getUTCDay()];
}

/**
 * The Outlook recurrence for `r` on an event starting at `eventStart` (the
 * wall-clock ISO time the event is written with) in `zone`.
 *
 * The series' StartDate is the event's start date. A different `startDate` is
 * refused rather than reconciled: Outlook would put the first meeting on
 * whichever date comes first, so the event's own start and the series would
 * disagree. For weekly and the absolute patterns the event's start must also
 * fall on the pattern (else Outlook silently moves the first meeting); the
 * relative patterns are not checked.
 */
export function buildRecurrence(r: RecurrenceInput, eventStart: string, zone: string): OutlookRecurrence {
  const eventDate = eventStart.slice(0, 10);
  if (!isRealDate(eventDate)) {
    throw new McpToolError(`Cannot read a start date from \`start\` (${eventStart}).`, {
      hint: 'Give `start` as an ISO 8601 time, e.g. 2026-12-10T09:00:00.',
    });
  }
  if (r.startDate !== undefined && r.startDate !== eventDate) {
    throw new McpToolError(
      `recurrence.startDate (${r.startDate}) is not the event's start date (${eventDate}).`,
      {
        hint: "A series starts with its first meeting. Omit startDate, or move the event's `start` to the day the series should begin.",
      },
    );
  }
  if (r.endDate !== undefined && r.endDate < eventDate) {
    throw new McpToolError(`recurrence.endDate (${r.endDate}) is before the series starts (${eventDate}).`, {
      hint: 'endDate is the last day the series may fall on.',
    });
  }
  const weekday = weekdayOf(eventDate);
  if (r.pattern === 'weekly' && !r.daysOfWeek!.includes(weekday as (typeof DAYS)[number])) {
    throw new McpToolError(
      `The event starts on a ${cap(weekday)} (${eventDate}), which is not one of the series' days (${r.daysOfWeek!.map(cap).join(', ')}).`,
      { hint: "Move `start` to one of those days, or add that day to daysOfWeek — Outlook would otherwise shift the first meeting." },
    );
  }
  const dom = Number(eventDate.slice(8, 10));
  const month = Number(eventDate.slice(5, 7));
  if ((r.pattern === 'absoluteMonthly' || r.pattern === 'absoluteYearly') && r.dayOfMonth !== dom) {
    throw new McpToolError(
      `The event starts on day ${dom} of the month, but recurrence.dayOfMonth is ${r.dayOfMonth}.`,
      { hint: 'Move `start` to that day, or set dayOfMonth to match it.' },
    );
  }
  if (r.pattern === 'absoluteYearly' && r.month !== month) {
    throw new McpToolError(`The event starts in month ${month}, but recurrence.month is ${r.month}.`, {
      hint: 'Move `start` into that month, or set month to match it.',
    });
  }

  const Pattern: OutlookRecurrence['Pattern'] = { Type: cap(r.pattern), Interval: r.interval };
  if (r.daysOfWeek) Pattern.DaysOfWeek = r.daysOfWeek.map(cap);
  if (r.pattern === 'weekly') Pattern.FirstDayOfWeek = cap(r.firstDayOfWeek ?? 'sunday');
  if (r.dayOfMonth !== undefined) Pattern.DayOfMonth = r.dayOfMonth;
  if (r.month !== undefined) Pattern.Month = r.month;
  if (r.pattern === 'relativeMonthly' || r.pattern === 'relativeYearly') Pattern.Index = cap(r.index ?? 'first');

  const RecurrenceTimeZone = r.recurrenceTimeZone ?? zone;
  const Range: OutlookRecurrence['Range'] =
    r.endDate !== undefined
      ? { Type: 'EndDate', StartDate: eventDate, EndDate: r.endDate, RecurrenceTimeZone }
      : r.occurrences !== undefined
        ? { Type: 'Numbered', StartDate: eventDate, NumberOfOccurrences: r.occurrences, RecurrenceTimeZone }
        : { Type: 'NoEnd', StartDate: eventDate, RecurrenceTimeZone };
  return { Pattern, Range };
}

const lc = (v: unknown) => (typeof v === 'string' ? v.toLowerCase() : '');
const num = (v: unknown) => (typeof v === 'number' && v > 0 ? v : undefined);

function joinDays(days: unknown, last: string): string {
  const list = Array.isArray(days) ? days.filter((d): d is string => typeof d === 'string').map((d) => cap(d.toLowerCase())) : [];
  if (list.length <= 1) return list[0] ?? '?';
  return `${list.slice(0, -1).join(', ')} ${last} ${list[list.length - 1]}`;
}

/**
 * A recurrence in plain words — "Every 2 weeks on Thursday, from 2026-12-10,
 * no end date". Reads what this server sends and what Outlook returns (which
 * zero-fills unused fields and carries EndDate 0001-01-01 on a NoEnd range).
 * Undefined when there is no recurrence.
 */
export function describeRecurrence(rec: StoredRecurrence | null | undefined): string | undefined {
  if (!rec || !rec.Pattern) return undefined;
  const p = rec.Pattern;
  const type = lc(p.Type);
  const n = num(p.Interval) ?? 1;
  const every = (unit: string) => (n === 1 ? `Every ${unit}` : `Every ${n} ${unit}s`);
  const index = lc(p.Index) || 'first';
  const monthName = MONTHS[(num(p.Month) ?? 0) - 1] ?? '?';
  let head: string;
  switch (type) {
    case 'daily':
      head = every('day');
      break;
    case 'weekly':
      head = `${every('week')} on ${joinDays(p.DaysOfWeek, 'and')}`;
      break;
    case 'absolutemonthly':
      head = `${every('month')} on day ${num(p.DayOfMonth) ?? '?'}`;
      break;
    case 'relativemonthly':
      head = `${every('month')} on the ${index} ${joinDays(p.DaysOfWeek, 'or')}`;
      break;
    case 'absoluteyearly':
      head = `${every('year')} on ${monthName} ${num(p.DayOfMonth) ?? '?'}`;
      break;
    case 'relativeyearly':
      head = `${every('year')} on the ${index} ${joinDays(p.DaysOfWeek, 'or')} of ${monthName}`;
      break;
    default:
      head = `Repeats (${String(p.Type ?? 'unknown pattern')}, every ${n})`;
  }
  const r = rec.Range ?? {};
  const from = typeof r.StartDate === 'string' ? r.StartDate : '?';
  switch (lc(r.Type)) {
    case 'enddate':
      return `${head}, from ${from} until ${typeof r.EndDate === 'string' ? r.EndDate : '?'}`;
    case 'numbered': {
      const times = num(r.NumberOfOccurrences);
      return `${head}, from ${from}, ${times === 1 ? 'once' : `${times ?? '?'} times`}`;
    }
    default:
      return `${head}, from ${from}, no end date`;
  }
}

/**
 * Whether Outlook's stored recurrence matches what was written: pattern type,
 * interval, days, range type and the range's end. Used to verify an update.
 */
export function sameRecurrence(want: OutlookRecurrence, got: StoredRecurrence | null | undefined): boolean {
  return describeRecurrence(want) === describeRecurrence(got);
}

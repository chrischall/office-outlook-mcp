import { z } from 'zod';
import { McpToolError } from '@chrischall/mcp-utils';

/**
 * Per-event settings shared by outlook_create_event and outlook_update_event:
 * how the event shows on the calendar, its reminder, all-day, sensitivity,
 * categories and whether responses are requested.
 *
 * Wire names are Outlook REST v2.0's Event properties, PascalCase keys AND
 * enum values (the archived v2.0 resource reference lists all of them,
 * WorkingElsewhere included). Mock-verified only — none was written live.
 * `HideAttendees` is Graph-only (absent from the v2.0 reference) and is not
 * offered.
 */

/** Tool input → Outlook REST `ShowAs` (FreeBusyStatus). */
export const SHOW_AS = {
  free: 'Free',
  workingElsewhere: 'WorkingElsewhere',
  tentative: 'Tentative',
  busy: 'Busy',
  oof: 'Oof',
} as const;

const SHOW_AS_WORDS: Record<string, string> = {
  Free: 'Free',
  WorkingElsewhere: 'Working elsewhere',
  Tentative: 'Tentative',
  Busy: 'Busy',
  Oof: 'Away (out of office)',
};

/** Tool input → Outlook REST `Sensitivity`. */
export const SENSITIVITY = {
  normal: 'Normal',
  personal: 'Personal',
  private: 'Private',
  confidential: 'Confidential',
} as const;

/** Outlook's largest reminder: four weeks. */
export const MAX_REMINDER_MINUTES = 40320;

/** The settings fields both event tools take. */
export const eventSettingsFields = {
  showAs: z
    .enum(['free', 'workingElsewhere', 'tentative', 'busy', 'oof'])
    .optional()
    .describe('How the time shows on your calendar (free/busy). "oof" is out of office.'),
  isReminderOn: z
    .boolean()
    .optional()
    .describe('Turn the reminder alert on or off. true alone uses Outlook\'s default time.'),
  reminderMinutesBeforeStart: z
    .number()
    .int()
    .min(0)
    .max(MAX_REMINDER_MINUTES)
    .optional()
    .describe('Minutes before the start to alert (0 to 40320; Outlook offers 0, 5, 15, 30, 60, 120, 720, 1440, 10080). Implies isReminderOn: true.'),
  isAllDay: z
    .boolean()
    .optional()
    .describe('All-day event. start/end may then be dates (YYYY-MM-DD) and must be midnight; end defaults to the next day.'),
  sensitivity: z
    .enum(['normal', 'personal', 'private', 'confidential'])
    .optional()
    .describe('Privacy. "private" is Outlook\'s lock icon: others who can see your calendar see only that you are busy.'),
  categories: z
    .array(z.string().min(1))
    .optional()
    .describe('Replace the categories with exactly these ([] clears them); names from outlook_list_categories'),
  responseRequested: z
    .boolean()
    .optional()
    .describe('Ask attendees to respond (Outlook default true). false sends the invite without requesting replies.'),
};

export interface EventSettingsInput {
  showAs?: keyof typeof SHOW_AS;
  isReminderOn?: boolean;
  reminderMinutesBeforeStart?: number;
  isAllDay?: boolean;
  sensitivity?: keyof typeof SENSITIVITY;
  categories?: string[];
  responseRequested?: boolean;
}

/** The settings part of an event payload, as sent and as read back. */
export interface EventSettings {
  ShowAs?: string;
  IsReminderOn?: boolean;
  ReminderMinutesBeforeStart?: number;
  IsAllDay?: boolean;
  Sensitivity?: string;
  Categories?: string[];
  ResponseRequested?: boolean;
}

export const SETTINGS_KEYS = [
  'ShowAs',
  'IsReminderOn',
  'ReminderMinutesBeforeStart',
  'IsAllDay',
  'Sensitivity',
  'Categories',
  'ResponseRequested',
] as const satisfies readonly (keyof EventSettings)[];

/** `$select` for reading the settings back. */
export const SETTINGS_SELECT = SETTINGS_KEYS.join(',');

/**
 * The payload fields for the given settings. A reminder time implies the
 * reminder is on; turning it off while giving a time is a contradiction and
 * refused. `categories` is passed through as-is (the update tool resolves
 * add/remove edits before calling this).
 */
export function buildEventSettings(s: EventSettingsInput): EventSettings {
  if (s.isReminderOn === false && s.reminderMinutesBeforeStart !== undefined) {
    throw new McpToolError('`isReminderOn: false` turns the reminder off, so it cannot also have `reminderMinutesBeforeStart`.', {
      hint: 'Drop reminderMinutesBeforeStart to turn the reminder off, or drop isReminderOn to set the reminder time.',
    });
  }
  const out: EventSettings = {};
  if (s.showAs !== undefined) out.ShowAs = SHOW_AS[s.showAs];
  if (s.reminderMinutesBeforeStart !== undefined) {
    out.IsReminderOn = true;
    out.ReminderMinutesBeforeStart = s.reminderMinutesBeforeStart;
  } else if (s.isReminderOn !== undefined) {
    out.IsReminderOn = s.isReminderOn;
  }
  if (s.isAllDay !== undefined) out.IsAllDay = s.isAllDay;
  if (s.sensitivity !== undefined) out.Sensitivity = SENSITIVITY[s.sensitivity];
  if (s.categories !== undefined) out.Categories = s.categories;
  if (s.responseRequested !== undefined) out.ResponseRequested = s.responseRequested;
  return out;
}

const plural = (n: number, unit: string) => `${n} ${unit}${n === 1 ? '' : 's'}`;

/** A reminder time in words: "15 minutes before", "1 day before". */
export function reminderWords(minutes: number): string {
  if (minutes === 0) return 'at the start time';
  if (minutes % 10080 === 0) return `${plural(minutes / 10080, 'week')} before`;
  if (minutes % 1440 === 0) return `${plural(minutes / 1440, 'day')} before`;
  if (minutes % 60 === 0) return `${plural(minutes / 60, 'hour')} before`;
  return `${plural(minutes, 'minute')} before`;
}

/** Each setting in `p` as a line a person can check ("Show as: Free"). */
export function describeEventSettings(p: EventSettings): string[] {
  const lines: string[] = [];
  if (p.IsAllDay !== undefined) lines.push(p.IsAllDay ? 'All day' : 'Not all day (timed)');
  if (p.ShowAs !== undefined) lines.push(`Show as: ${SHOW_AS_WORDS[p.ShowAs] ?? p.ShowAs}`);
  if (p.IsReminderOn === false) lines.push('Reminder: off');
  else if (p.ReminderMinutesBeforeStart !== undefined) lines.push(`Reminder: ${reminderWords(p.ReminderMinutesBeforeStart)}`);
  else if (p.IsReminderOn === true) lines.push("Reminder: on (Outlook's default time)");
  if (p.Sensitivity !== undefined) {
    lines.push(p.Sensitivity === 'Private' ? 'Private (others see only that you are busy)' : `Sensitivity: ${p.Sensitivity}`);
  }
  if (p.Categories !== undefined) lines.push(`Categories: ${p.Categories.length ? p.Categories.join(', ') : '(none)'}`);
  if (p.ResponseRequested !== undefined) {
    lines.push(p.ResponseRequested ? 'Responses requested' : 'No responses requested');
  }
  return lines;
}

const sameCategories = (a: string[] | undefined, b: string[] | undefined) =>
  [...(a ?? [])].map((c) => c.toLowerCase()).sort().join('\n') ===
  [...(b ?? [])].map((c) => c.toLowerCase()).sort().join('\n');

/** The settings `want` asked for that `got` does not show. */
export function unchangedSettings(want: EventSettings, got: EventSettings | undefined): string[] {
  const out: string[] = [];
  for (const key of SETTINGS_KEYS) {
    if (want[key] === undefined) continue;
    const same =
      key === 'Categories' ? sameCategories(want.Categories, got?.Categories) : want[key] === got?.[key];
    if (!same) out.push(key);
  }
  return out;
}

/** The settings keys present in `p`. */
export function settingsKeys(p: EventSettings): (keyof EventSettings)[] {
  return SETTINGS_KEYS.filter((k) => p[k] !== undefined);
}

// ── all day ─────────────────────────────────────────────────────────────────

const MIDNIGHT = /^(\d{4}-\d{2}-\d{2})(?:T00:00(?::00(?:\.0+)?)?)?$/;

/**
 * An all-day boundary: a date ("2026-12-10") or a midnight wall-clock time,
 * normalised to "2026-12-10T00:00:00". Outlook refuses an all-day event whose
 * start or end is not midnight in the event's zone; anything else — another
 * time, or a Z/offset — is refused here with the reason.
 */
export function allDayBoundary(value: string, which: 'start' | 'end'): string {
  const m = MIDNIGHT.exec(value.trim());
  if (!m || Number.isNaN(Date.parse(`${m[1]}T00:00:00Z`))) {
    throw new McpToolError(`An all-day event's \`${which}\` must be a date or midnight, not "${value}".`, {
      hint: 'Give a date (YYYY-MM-DD) or YYYY-MM-DDT00:00:00 in the event\'s time zone, with no Z or offset.',
    });
  }
  return `${m[1]}T00:00:00`;
}

/** `date` (YYYY-MM-DDT00:00:00) moved by `days`. */
export function addDays(dateTime: string, days: number): string {
  const ms = Date.parse(`${dateTime.slice(0, 10)}T00:00:00Z`) + days * 86_400_000;
  return `${new Date(ms).toISOString().slice(0, 10)}T00:00:00`;
}

/** Refuses an all-day range whose end is not after its start. */
export function assertAllDayRange(start: string, end: string): void {
  if (end <= start) {
    throw new McpToolError(`An all-day event must end after it starts (start ${start.slice(0, 10)}, end ${end.slice(0, 10)}).`, {
      hint: 'end is the day AFTER the last day: a single all-day event on 2026-12-10 ends 2026-12-11. Omit end for one day.',
    });
  }
}

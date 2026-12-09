/**
 * Response projections.
 *
 * Outlook's default projection is ~40 fields per message including the full
 * body, which is a great deal of context for an agent that is browsing. Every
 * read tool therefore takes `view` and defaults to `compact`.
 *
 * The projections below name only fields observed on live responses
 * (2026-09-20). Anything unrecognised falls through to the raw value rather
 * than being dropped — a record with holes in it is indistinguishable from
 * "there was nothing there".
 */
import { projectOrRaw } from '@chrischall/mcp-utils';
import { describeRecurrence, type StoredRecurrence } from './tools/_recurrence.js';

/** The `view` values every read tool accepts; `compact` is the default. */
export const VIEWS = ['compact', 'full', 'raw'] as const;

/** A `{Name, Address}` pair as Outlook nests it under `EmailAddress`. */
export interface Recipient {
  EmailAddress?: { Name?: string; Address?: string };
}

export function addr(r: Recipient | undefined): string | undefined {
  const e = r?.EmailAddress;
  if (!e) return undefined;
  if (e.Name && e.Address && e.Name !== e.Address) return `${e.Name} <${e.Address}>`;
  return e.Address ?? e.Name;
}

export function addrs(list: Recipient[] | undefined): string[] | undefined {
  if (!Array.isArray(list) || list.length === 0) return undefined;
  return list.map((r) => addr(r)).filter((s): s is string => s !== undefined);
}

/**
 * The most addresses a recipient list returns. One live invite went to 1,132
 * people (2026-10-10); listing them all costs a great deal of context and
 * tells an agent nothing the count does not.
 */
export const MAX_RECIPIENTS = 20;

/**
 * `{ [key]: the first MAX_RECIPIENTS }`, plus `[key]Count` (the full length)
 * and `[key]Truncated: true` when the list was longer. Absent keys stay
 * undefined so a projection's pruning drops them.
 */
export function cappedRecipients(key: string, list: string[] | undefined): Record<string, unknown> {
  if (list === undefined || list.length <= MAX_RECIPIENTS) return { [key]: list };
  return {
    [key]: list.slice(0, MAX_RECIPIENTS),
    [`${key}Count`]: list.length,
    [`${key}Truncated`]: true,
  };
}

export interface OutlookMessage {
  Id?: string;
  Subject?: string;
  BodyPreview?: string;
  Body?: { ContentType?: string; Content?: string };
  From?: Recipient;
  Sender?: Recipient;
  ToRecipients?: Recipient[];
  CcRecipients?: Recipient[];
  ReceivedDateTime?: string;
  SentDateTime?: string;
  IsRead?: boolean;
  IsDraft?: boolean;
  HasAttachments?: boolean;
  Importance?: string;
  ConversationId?: string;
  ParentFolderId?: string;
  WebLink?: string;
  Categories?: string[];
}

export function compactMessage(m: OutlookMessage): Record<string, unknown> {
  return pruned({
    Id: m.Id,
    Subject: m.Subject,
    From: addr(m.From ?? m.Sender),
    ...cappedRecipients('To', addrs(m.ToRecipients)),
    Received: m.ReceivedDateTime,
    IsRead: m.IsRead,
    HasAttachments: m.HasAttachments || undefined,
    Preview: m.BodyPreview?.trim() || undefined,
    // Present only when the caller asked for a single message; a listing
    // projection would otherwise carry every body.
    Body: m.Body?.Content,
  });
}

export function fullMessage(m: OutlookMessage): Record<string, unknown> {
  return pruned({
    ...compactMessage(m),
    ...cappedRecipients('Cc', addrs(m.CcRecipients)),
    Sent: m.SentDateTime,
    Importance: m.Importance,
    IsDraft: m.IsDraft,
    ConversationId: m.ConversationId,
    ParentFolderId: m.ParentFolderId,
    Categories: m.Categories?.length ? m.Categories : undefined,
    WebLink: m.WebLink,
  });
}

export interface OutlookEvent {
  Id?: string;
  Subject?: string;
  Start?: { DateTime?: string; TimeZone?: string };
  End?: { DateTime?: string; TimeZone?: string };
  Location?: { DisplayName?: string };
  Organizer?: Recipient;
  Attendees?: (Recipient & { Status?: { Response?: string } })[];
  IsAllDay?: boolean;
  IsCancelled?: boolean;
  ShowAs?: string;
  IsReminderOn?: boolean;
  ReminderMinutesBeforeStart?: number;
  /** Normal, Personal, Private or Confidential. */
  Sensitivity?: string;
  Categories?: string[];
  /** Legacy; live Teams meetings carry it as "" (2026-10-08). */
  OnlineMeetingUrl?: string;
  IsOnlineMeeting?: boolean;
  /** `{}` on an event with no online meeting. */
  OnlineMeeting?: { JoinUrl?: string } | null;
  BodyPreview?: string;
  WebLink?: string;
  /** True on an event the signed-in user organizes (their own appointments included). */
  IsOrganizer?: boolean;
  /** The signed-in user's answer: None, Organizer, TentativelyAccepted, Accepted, Declined, NotResponded. */
  ResponseStatus?: { Response?: string };
  ResponseRequested?: boolean;
  /** SingleInstance, Occurrence, Exception or SeriesMaster. */
  Type?: string;
  /** On an Occurrence or Exception: the Id of its series. */
  SeriesMasterId?: string;
  /**
   * The id shared by every copy of this meeting (organizer's and attendees'),
   * the Outlook GlobalObjectId in hex — what a Teams meeting chat records as
   * its meeting's `iCalUid`. Outlook REST sends it as `iCalUId` (lower-case i,
   * unlike its neighbours; live 2026-12-04); `ICalUId` is read too.
   */
  iCalUId?: string;
  ICalUId?: string;
  /** On a SeriesMaster: the pattern and range. Null on everything else. */
  Recurrence?: StoredRecurrence | null;
}

/**
 * Projection of an event. The decision fields — your response, whether you
 * organize it, whether it is one occurrence of a series, how it shows on your
 * calendar — are in BOTH views: live 2026-10-10, an agent clearing out-of-office
 * days could not tell its own appointment from an invite it had not answered
 * without them. Their booleans are kept when false, since "not the organizer"
 * is the answer the agent is looking for.
 */
export function compactEvent(e: OutlookEvent): Record<string, unknown> {
  return pruned({
    Id: e.Id,
    Subject: e.Subject,
    Start: e.Start?.DateTime,
    End: e.End?.DateTime,
    TimeZone: e.Start?.TimeZone,
    Location: e.Location?.DisplayName || undefined,
    Organizer: addr(e.Organizer),
    IsAllDay: e.IsAllDay,
    IsCancelled: e.IsCancelled,
    IsOrganizer: e.IsOrganizer,
    MyResponse: e.ResponseStatus?.Response,
    ResponseRequested: e.ResponseRequested,
    Type: e.Type,
    // On an occurrence or exception: the series master's id, so a recurring meeting can be changed
    // without a second lookup (outlook_update_event scope "series" takes it too).
    SeriesMasterId: e.SeriesMasterId,
    // A series master's pattern in plain words ("Every 2 weeks on Thursday, …").
    Recurrence: describeRecurrence(e.Recurrence),
    ShowAs: e.ShowAs,
    IsReminderOn: e.IsReminderOn,
    // The reminder time means nothing while the reminder is off.
    ReminderMinutesBeforeStart: e.IsReminderOn === false ? undefined : e.ReminderMinutesBeforeStart,
    Sensitivity: e.Sensitivity,
    Categories: e.Categories?.length ? e.Categories : undefined,
    // What a Teams meeting chat is matched on (teams_find_meeting_chat).
    ICalUId: icalUidOf(e),
  });
}

/** Attendees projected as `{ Who, Response }`, or undefined when there are none. */
export function eventAttendees(e: OutlookEvent): Record<string, unknown>[] | undefined {
  return e.Attendees?.map((a) => pruned({ Who: addr(a), Response: a.Status?.Response }));
}

/**
 * A single event's compact view WITH its attendees — what outlook_get_event
 * returns by default.
 *
 * A single event is not a list, so the per-item cap that keeps attendees off
 * list_events (one `calendarview` page can hold dozens of events) does not
 * apply, and the attendees are the point of looking one event up. list_events
 * still uses the attendee-free {@link compactEvent}; only get_event carries them
 * in its compact view, as its description promises.
 */
export function detailedEvent(e: OutlookEvent): Record<string, unknown> {
  return pruned({ ...compactEvent(e), Attendees: eventAttendees(e), JoinUrl: joinUrlOf(e) });
}

/** The event's iCalUId, in whichever casing Outlook sent it. */
export function icalUidOf(e: OutlookEvent): string | undefined {
  return e.iCalUId || e.ICalUId || undefined;
}

/** The Teams join link: under OnlineMeeting; OnlineMeetingUrl is empty on every live Teams meeting checked. */
export function joinUrlOf(e: OutlookEvent): string | undefined {
  return e.OnlineMeeting?.JoinUrl || e.OnlineMeetingUrl || undefined;
}

export function fullEvent(e: OutlookEvent): Record<string, unknown> {
  return pruned({
    ...compactEvent(e),
    Attendees: eventAttendees(e),
    JoinUrl: joinUrlOf(e),
    // Kept beside JoinUrl so a consumer of the old field still finds it.
    OnlineMeetingUrl: e.OnlineMeetingUrl || undefined,
    Preview: e.BodyPreview?.trim() || undefined,
    WebLink: e.WebLink,
  });
}

export interface OutlookFolder {
  Id?: string;
  DisplayName?: string;
  UnreadItemCount?: number;
  TotalItemCount?: number;
  ChildFolderCount?: number;
  ParentFolderId?: string;
}

export function compactFolder(f: OutlookFolder): Record<string, unknown> {
  return pruned({
    Id: f.Id,
    Name: f.DisplayName,
    Unread: f.UnreadItemCount,
    Total: f.TotalItemCount,
    // Listings are one level deep; a non-zero count says there is more below.
    Children: f.ChildFolderCount,
  });
}

/**
 * Drop OData's envelope keys (`@odata.id`, `@odata.etag`, `@odata.context`, …)
 * from a record.
 *
 * `$select` does not suppress them: a contact selected down to six fields still
 * arrives with a ~200-char `@odata.id` self-URL repeating the mailbox GUID and
 * the item Id, which on a 50-item listing is most of the payload. The typed
 * projections never had this problem because they name their fields; the tools
 * that pass records through untouched did.
 *
 * Everything that is not an annotation survives, so this stays a projection of
 * the envelope rather than of the record.
 */
export function stripOData<T extends Record<string, unknown>>(o: T): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(o)) {
    if (!k.startsWith('@odata.')) out[k] = v;
  }
  return out;
}

/** Drop `undefined` so a compact record does not carry empty keys. */
function pruned<T extends Record<string, unknown>>(o: T): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(o)) {
    if (v !== undefined) out[k] = v;
  }
  return out;
}

/**
 * Apply a projection to an OData collection envelope, preserving paging.
 *
 * `projectOrRaw` hands back the raw value when the projection throws or yields
 * nothing, so a shape we did not anticipate degrades to "everything" rather
 * than to "nothing".
 */
export function projectCollection<T>(
  payload: { value?: T[]; '@odata.nextLink'?: string },
  project: (item: T) => Record<string, unknown>,
  label: string,
): Record<string, unknown> {
  const items = Array.isArray(payload?.value) ? payload.value : [];
  return pruned({
    count: items.length,
    items: items.map((item) =>
      projectOrRaw(item, project, { label, context: 'office-outlook-mcp' }),
    ),
    nextLink: payload?.['@odata.nextLink'],
  });
}

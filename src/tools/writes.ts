import { z } from 'zod';
import { renderTable } from './_table.js';
import { resolveFolder } from './_folderpath.js';
import type { McpServer } from '@modelcontextprotocol/server';
import {
  CONFIRM_FLOW_SENTENCE,
  CONFIRM_INJECTION_RULE,
  confirmTokenParam,
  confirmWrite,
  defineWrite,
  errorKindOf,
  errorStatusOf,
  mapWithConcurrency,
  McpToolError,
  minifiedResult,
  registerWrite,
  unknownOutcomeReason,
  writeOrUnknown as runWriteOrUnknown,
  WriteOutcomeUnknownError,
  messageOf,
} from '@chrischall/mcp-utils';
import { isCredentialFailure, type OutlookClient } from '../client.js';
import { workMeta } from './_hints.js';
import { mailboxTimeZone } from '../timezone.js';
import { cappedRecipients, MAX_RECIPIENTS } from '../view.js';
import {
  EVENT_EXPAND,
  isMeetingMessage,
  MEETING_MESSAGE_TYPE,
  resolvedEvent,
  type InviteEvent,
} from './_invite.js';
import { mailboxUntrusted, UNTRUSTED_DESCRIPTION_SUFFIX } from './_untrusted.js';
import {
  buildRecurrence,
  describeRecurrence,
  recurrenceInput,
  sameRecurrence,
  type OutlookRecurrence,
  type StoredRecurrence,
} from './_recurrence.js';
import {
  addDays,
  allDayBoundary,
  assertAllDayRange,
  buildEventSettings,
  describeEventSettings,
  eventSettingsFields,
  settingsKeys,
  SETTINGS_SELECT,
  unchangedSettings,
  type EventSettings,
} from './_eventSettings.js';
import { tableParam, type TableSpec } from './_table.js';
import { bodyHtml, composeBody, htmlAliasParam, resolveFormat, textAsHtml, writeFormatParam, type BodyFormat } from './_body.js';
import {
  attachAndVerify,
  attachmentBinding,
  attachmentPreview,
  attachmentsParam,
  attachmentSummary,
  prepareAttachments,
  registerUploadSlotsTool,
  releaseAll,
  requireScopes,
  type AttachedFile,
  type AttachmentOptions,
  type PreparedAttachment,
} from './_attach.js';

export const recipientList = z
  .array(z.string().min(3))
  .optional()
  .describe('Email addresses');

export function toRecipients(list: string[] | undefined): { EmailAddress: { Address: string } }[] {
  return (list ?? []).map((Address) => ({ EmailAddress: { Address } }));
}

/**
 * Body shape for a message. Plain text by default — an agent composing prose
 * should not have to emit HTML — or Markdown sent as formatted HTML.
 */
function messageBody(subject: string, body: string, format: BodyFormat, table?: TableSpec) {
  return { Subject: subject, Body: composeBody(body, format, table) };
}

/**
 * What makes an event a Teams meeting. Field names verified on live events
 * 2026-10-08; the join link then appears at `OnlineMeeting.JoinUrl`.
 */
const TEAMS = { IsOnlineMeeting: true, OnlineMeetingProvider: 'TeamsForBusiness' } as const;

const teamsMeetingParam = z
  .boolean()
  .optional()
  .describe('Attach a Microsoft Teams meeting (default true). false leaves it off.');

/**
 * On update the Teams meeting is opt-in: an edit to an in-person meeting (or one
 * on another provider) must not change how people join it unless asked.
 */
const addTeamsMeetingParam = z
  .boolean()
  .optional()
  .describe(
    'true adds a Microsoft Teams meeting to an event that lacks one (default false: the way people join is left as it is).',
  );

interface Attendee {
  Type?: string;
  EmailAddress?: { Address?: string; Name?: string };
}

interface StoredEvent extends EventSettings {
  Id?: string;
  Subject?: string;
  IsOrganizer?: boolean;
  Start?: { DateTime?: string; TimeZone?: string };
  End?: { DateTime?: string; TimeZone?: string };
  Location?: { DisplayName?: string };
  Attendees?: (Attendee & { Status?: unknown })[];
  IsOnlineMeeting?: boolean;
  OnlineMeetingProvider?: string;
  OnlineMeeting?: { JoinUrl?: string } | null;
  /** SingleInstance, Occurrence, Exception or SeriesMaster. */
  Type?: string;
  SeriesMasterId?: string;
  Recurrence?: StoredRecurrence | null;
}

const EVENT_STATE_SELECT =
  'Id,Subject,IsOrganizer,Start,End,Location,Attendees,IsOnlineMeeting,OnlineMeetingProvider,OnlineMeeting,Type,SeriesMasterId,Recurrence,' +
  SETTINGS_SELECT;

/**
 * Tool-description sentence for the event settings, shared by create and
 * update so the two cannot drift.
 */
const SETTINGS_SENTENCE =
  'Event settings: `showAs` (free, workingElsewhere, tentative, busy, oof — default busy), a reminder (`reminderMinutesBeforeStart`, which turns it on; `isReminderOn: false` turns it off), `isAllDay` (start/end may then be dates, must be midnight, and end is the day after the last day — default the next day), `sensitivity` ("private" is the lock icon), `categories` and `responseRequested`. Each one the confirmation lists in words, and the token is bound to it.';

function attendee(Address: string, Type: 'Required' | 'Optional'): Attendee {
  return { Type, EmailAddress: { Address } };
}

const lower = (a: Attendee) => a.EmailAddress?.Address?.toLowerCase();

function joinUrlOf(e: StoredEvent | undefined): string | undefined {
  return e?.OnlineMeeting?.JoinUrl || undefined;
}

function isTeams(e: StoredEvent): boolean {
  return e.IsOnlineMeeting === true && e.OnlineMeetingProvider === 'TeamsForBusiness';
}

/**
 * A `DateTimeTimeZone` for a caller-supplied time: wall-clock is read in
 * `zone`; a value with `Z` or an offset already names its instant and goes to
 * UTC rather than having the offset ignored.
 */
export function dateTimeTimeZone(value: string, zone: string): { DateTime: string; TimeZone: string } {
  if (/(Z|[+-]\d{2}:?\d{2})$/i.test(value)) {
    const d = new Date(value);
    if (!Number.isNaN(d.getTime())) {
      return { DateTime: d.toISOString().replace(/\.\d{3}Z$/, ''), TimeZone: 'UTC' };
    }
  }
  return { DateTime: value, TimeZone: zone };
}

/**
 * Tool-description sentence for a write whose timeout leaves the outcome
 * unknown. Kept next to {@link unknownOutcome} so the two cannot drift.
 */
export const TIMEOUT_SENTENCE =
  'If Outlook does not answer in time, the connection drops, or a server error (5xx) comes back after the request was sent, the result has status "unknown": the write may well have gone through, so check before retrying — never resend blindly.';

/**
 * Run a non-idempotent write; a timeout or dropped connection after the
 * request was sent (mcp-utils' WriteOutcomeUnknownError) becomes a non-error
 * "unknown" result.
 *
 * By the time the write runs the confirm token is spent, and Outlook has
 * often already accepted the request (sendmail queues with a 202). A plain
 * error invites the model to start over — fresh preview, fresh token — and
 * send a second identical email. Any other failure is a real failure and
 * still throws.
 */
export function writeOrUnknown<T>(run: () => Promise<T>, checkWhere: string) {
  return runWriteOrUnknown(run, (e) => minifiedResult(unknownOutcome(e, checkWhere)));
}

/** The "unknown" outcome as data, for a write whose result is rendered later (a batchable write). */
export function unknownOutcome(e: WriteOutcomeUnknownError, checkWhere: string) {
  return {
    status: 'unknown' as const,
    warning: `Outlook did not confirm this write (${unknownOutcomeReason(e)}), so it may already have happened. Check ${checkWhere} before retrying; do not resend blindly.`,
  };
}

/** {@link writeOrUnknown}, with the "unknown" outcome left as data rather than a tool result. */
export function writeOrUnknownData<T>(run: () => Promise<T>, checkWhere: string) {
  return runWriteOrUnknown(run, (e) => unknownOutcome(e, checkWhere));
}

const INVITE_EVENT_SELECT = 'Id,Subject,IsOrganizer,IsCancelled,Start,End,Organizer,ResponseStatus';

/** What outlook_delete_event reads before deciding whether, and how loudly, to delete. */
type DeletableEvent = InviteEvent & { Attendees?: Attendee[] };

const DELETE_EVENT_SELECT =
  'Id,Subject,IsOrganizer,IsCancelled,ResponseStatus,Type,SeriesMasterId,Start,End,Organizer,Attendees';

/**
 * What happens to the invite MESSAGE once you respond. Live 2026-10-10:
 * Outlook moves it to Deleted Items under a new id, so the triage loop's
 * "respond, then outlook_mark_read the ids you handled" 404'd on every invite.
 */
const INVITE_FILED_NOTE =
  'Outlook moves the invite message out of your inbox (to Deleted Items, under a new id) once you respond, so it is already filed: do not call outlook_mark_read or outlook_move_message on its old id.';

/** Tool input → the action segment Outlook takes and the ResponseStatus it should leave. */
const INVITE_RESPONSES = {
  accept: { verb: 'accept', status: 'Accepted' },
  tentative: { verb: 'tentativelyaccept', status: 'TentativelyAccepted' },
  decline: { verb: 'decline', status: 'Declined' },
} as const;

/** Wall-clock arithmetic: both sides are naive times in one zone. */
const naiveMs = (dt: string) => Date.parse(`${dt.replace(/\.\d+$/, '')}Z`);
const fromNaiveMs = (ms: number) => new Date(ms).toISOString().replace(/\.\d{3}Z$/, '');
const trimTime = (dt: string | undefined) => dt?.replace(/\.\d+$/, '');

/** Tool input → the action segments Outlook takes for a send and for a draft. */
const REPLY_MODES = {
  reply: { send: 'reply', draft: 'createreply', prefix: 'RE: ' },
  replyAll: { send: 'replyall', draft: 'createreplyall', prefix: 'RE: ' },
  forward: { send: 'forward', draft: 'createforward', prefix: 'FW: ' },
} as const;

type Address = { EmailAddress?: { Address?: string; Name?: string } };

/** A reply/forward draft as createreply* / createforward returns it. */
interface DraftReply {
  Id?: string;
  WebLink?: string;
  Body?: { ContentType?: string; Content?: string };
  ToRecipients?: Address[];
  CcRecipients?: Address[];
  BccRecipients?: Address[];
}

interface ReplyOriginal {
  Subject?: string;
  From?: Address;
  ReplyTo?: Address[];
  ToRecipients?: Address[];
  CcRecipients?: Address[];
}

/** Addresses in order, case-insensitively de-duplicated. */
function addresses(...lists: (Address[] | undefined)[]): string[] {
  const seen = new Map<string, string>();
  for (const a of lists.flat()) {
    const v = a?.EmailAddress?.Address;
    if (v && !seen.has(v.toLowerCase())) seen.set(v.toLowerCase(), v);
  }
  return [...seen.values()];
}

/**
 * The draft's body with `comment` written above the quoted original that
 * createreply/createforward put there. PATCHing a bare comment would replace
 * the quote, so the existing content is kept and the comment goes first —
 * inside `<body>` for HTML, so the result is still one document. A formatted
 * comment on a plain-text draft turns the draft into HTML, its quote shown
 * exactly as it was.
 */
function bodyWithComment(
  body: { ContentType?: string; Content?: string } | undefined,
  comment: string,
  format: BodyFormat,
  table?: TableSpec,
): { ContentType: string; Content: string } {
  const existing = body?.Content ?? '';
  const isHtml = body?.ContentType?.toLowerCase() === 'html';
  if (!isHtml && format === 'text' && table === undefined) {
    return { ContentType: 'Text', Content: existing ? `${comment}\n\n${existing}` : comment };
  }
  const text = format === 'text' ? (comment === '' ? '' : `<div>${textAsHtml(comment)}</div>`) : bodyHtml(comment, format);
  const block = `${text}${table === undefined ? '' : renderTable(table)}<br>`;
  if (!isHtml) return { ContentType: 'HTML', Content: existing ? `${block}<div>${textAsHtml(existing)}</div>` : block };
  const open = /<body[^>]*>/i.exec(existing);
  const Content = open
    ? existing.slice(0, open.index + open[0].length) + block + existing.slice(open.index + open[0].length)
    : block + existing;
  return { ContentType: 'HTML', Content };
}

/** Tool input → the `Flag.FlagStatus` Outlook stores. */
const FLAG_STATUS = { flagged: 'Flagged', complete: 'Complete', none: 'NotFlagged' } as const;

/** A message's REST path. */
export const messagePath = (id: string) => `/me/messages/${encodeURIComponent(id)}`;

/** Messages updated in parallel, bounded so a 50-id batch cannot burst. */
const UPDATE_CONCURRENCY = 4;

interface MessageState {
  IsRead?: boolean;
  Flag?: { FlagStatus?: string };
  Categories?: string[];
}

const sameCategories = (a: string[] | undefined, b: string[] | undefined) =>
  [...(a ?? [])].map((c) => c.toLowerCase()).sort().join('\n') ===
  [...(b ?? [])].map((c) => c.toLowerCase()).sort().join('\n');

/**
 * `current` with `remove` taken out and `add` appended. Outlook matches
 * category names without regard to case, so both sides do too, and an add
 * already present (in any case) is not doubled.
 */
function editCategories(current: string[] | undefined, add: string[], remove: string[]): string[] {
  const gone = new Set(remove.map((c) => c.toLowerCase()));
  const next = (current ?? []).filter((c) => !gone.has(c.toLowerCase()));
  for (const c of add) {
    if (!next.some((n) => n.toLowerCase() === c.toLowerCase())) next.push(c);
  }
  return next;
}

/** Fields the PATCH asked for that `after` does not show. */
function unchangedFields(payload: MessageState, after: MessageState): string[] {
  const out: string[] = [];
  if (payload.IsRead !== undefined && after.IsRead !== payload.IsRead) out.push('IsRead');
  if (payload.Flag && after.Flag?.FlagStatus !== payload.Flag.FlagStatus) out.push('Flag');
  if (payload.Categories && !sameCategories(after.Categories, payload.Categories)) out.push('Categories');
  return out;
}

/**
 * outlook_create_event's input. Exported so outlook_find_meeting_times can be
 * tested to hand back `createEventArgs` this schema accepts unchanged.
 */
export const createEventInput = z.object({
  subject: z.string().describe('Event title'),
  start: z
    .string()
    .min(1)
    .describe('Start, ISO 8601 local time e.g. 2026-09-22T15:00:00 (a date YYYY-MM-DD with isAllDay)'),
  end: z
    .string()
    .min(1)
    .optional()
    .describe('End, ISO 8601 local time. Required unless isAllDay, where it defaults to the next day.'),
  timeZone: z
    .string()
    .optional()
    .describe('Windows time-zone name. Defaults to the MAILBOX time zone.'),
  location: z.string().optional().describe('Location display name'),
  body: z.string().optional().describe('Event description. Plain text by default; with format "html" (or html: true) it is sent as HTML, so <table>/<th>/<td colspan>, <a>, <strong>, <em>, <ul>/<ol>/<li>, <p>/<br> and inline style="color:…;background-color:…" are kept as written. "markdown" is rendered to HTML.'),
  format: writeFormatParam.describe('How `body` is written: "text" (default), "markdown" (rendered as formatted HTML) or "html" (sent as written; tables and inline colour survive). Only with `body`.'),
  html: htmlAliasParam,
  attendees: recipientList.describe('Required attendees\' email addresses'),
  optionalAttendees: recipientList.describe('Optional attendees\' email addresses'),
  teamsMeeting: teamsMeetingParam,
  recurrence: recurrenceInput.optional(),
  ...eventSettingsFields,
  confirmToken: confirmTokenParam,
});

/**
 * How a tool description explains `attachments`. Kept here so every tool that
 * takes them says the same thing.
 */
export const ATTACH_SENTENCE =
  'To attach files pass `attachments` (on the hosted connector call outlook_upload_slots first and pass each blobKey): the message is written as a draft, the files are added to it, and it goes out only once Outlook shows every file on the draft. If a file fails, nothing is sent and the draft id is returned instead.';

/**
 * PidTagDeleteAfterSubmit: a draft sent with this set leaves no copy in Sent
 * Items — how `saveToSentItems: false` is kept when the mail goes out as a
 * draft (attachments) rather than through sendmail. Mock-verified only.
 */
const DELETE_AFTER_SUBMIT = { PropertyId: 'Boolean 0x0E01', Value: 'true' };

/** What a write that attached files reports about them. */
async function filesResult(files: PreparedAttachment[], attached: AttachedFile[]) {
  const uploads = await releaseAll(files);
  return { attachments: attached, ...(uploads ? { uploadsDeleted: uploads } : {}) };
}

/** A draft kept because its files did not all make it: never sent. */
function keptDraft(base: Record<string, unknown>, draftId: string, webLink: string | undefined, attached: AttachedFile[], warning: string, sending: boolean) {
  return minifiedResult({
    ...base,
    ...(sending ? { sent: false } : {}),
    drafted: true,
    draftId,
    WebLink: webLink,
    attached,
    warning: `${sending ? 'Not sent. ' : ''}${warning} The draft is kept in Drafts (${draftId}): fix it with outlook_update_draft and send it with outlook_send_draft, or delete it.`,
  });
}

/**
 * How many meetings a series change touches, in words, when that is knowable:
 * a counted series says so, one with an end date is counted from its
 * instances, an open-ended one says it has no end.
 */
async function occurrencesAffected(
  client: OutlookClient,
  id: string,
  rec: { Range?: Partial<Record<string, unknown>> } | null | undefined,
  firstStart: string | undefined,
  zone: string,
): Promise<string | undefined> {
  const range = rec?.Range as { Type?: string; NumberOfOccurrences?: number; EndDate?: string } | undefined;
  if (!range) return undefined;
  if (range.Type === 'Numbered' && range.NumberOfOccurrences) return `${range.NumberOfOccurrences} occurrences`;
  if (range.Type === 'NoEnd') return 'every occurrence, with no end date (open-ended)';
  if (range.Type === 'EndDate' && range.EndDate && firstStart) {
    try {
      const found = await client.get<{ value?: unknown[]; '@odata.nextLink'?: string }>(
        `/me/events/${encodeURIComponent(id)}/instances?startDateTime=${firstStart.slice(0, 10)}T00:00:00&endDateTime=${range.EndDate}T23:59:59&$select=Id&$top=1000`,
        { prefer: `outlook.timezone="${zone}"` },
      );
      if (Array.isArray(found?.value) && !found['@odata.nextLink']) return `${found.value.length} occurrences (through ${range.EndDate})`;
    } catch {
      // The count is a courtesy; the change does not depend on it.
    }
    return `every occurrence through ${range.EndDate}`;
  }
  return undefined;
}

export function registerWriteTools(server: McpServer, client: OutlookClient, attachOpts: AttachmentOptions = {}): void {
  registerUploadSlotsTool(server, attachOpts);
  server.registerTool(
    'outlook_send_message',
    {
      description:
        'Send an email from the signed-in mailbox.' +
        ' ' +
        CONFIRM_FLOW_SENTENCE +
        ' The preview shows exactly what would be sent, including each attached file (name, size, type). ' +
        ATTACH_SENTENCE +
        ' ' +
        TIMEOUT_SENTENCE +
        ' ' +
        CONFIRM_INJECTION_RULE,
      annotations: { readOnlyHint: false, destructiveHint: true, openWorldHint: true },
      _meta: workMeta('send', { aliases: ['email', 'send an email', 'mail'] }),
      inputSchema: z.object({
        to: recipientList,
        cc: recipientList,
        bcc: recipientList,
        subject: z.string().describe('Subject line'),
        body: z.string().describe('Message body'),
        format: writeFormatParam,
        html: htmlAliasParam,
        table: tableParam,
        saveToSentItems: z.boolean().optional().describe('Keep a copy in Sent Items (default true)'),
        attachments: attachmentsParam,
        confirmToken: confirmTokenParam,
      }),
    },
    async ({ to, cc, bcc, subject, body, format, html, table, saveToSentItems, attachments, confirmToken }, ctx) => {
      const files = await prepareAttachments(attachments, attachOpts);
      if (files.length) {
        return sendWithAttachments({ to, cc, bcc, subject, body, format, html, table, saveToSentItems, confirmToken }, files, ctx);
      }
      const payload = {
        Message: {
          ...messageBody(subject, body, resolveFormat(format, html), table),
          ToRecipients: toRecipients(to),
          ...(cc?.length ? { CcRecipients: toRecipients(cc) } : {}),
          ...(bcc?.length ? { BccRecipients: toRecipients(bcc) } : {}),
        },
        SaveToSentItems: saveToSentItems !== false,
      };
      const recipients = [...(to ?? []), ...(cc ?? []), ...(bcc ?? [])].join(', ');
      const gate = await confirmWrite(ctx, {
        tool: 'outlook_send_message',
        action: 'mail.send',
        message: 'Review and confirm this email before it is sent:',
        summary: `Send mail "${subject}" to ${recipients || '(no recipients)'}`,
        // One signed-in mailbox per server process.
        account: undefined,
        request: { method: 'POST', path: '/me/sendmail', body: payload },
        confirmToken,
      });
      if (gate) return gate;
      const sent = await writeOrUnknown(() => client.write('POST', '/me/sendmail', payload), 'Sent Items');
      if (!sent.ok) return sent.result;
      // sendmail returns 202 with an empty body; there is no id to report and
      // no resource to re-read, so say exactly what is known.
      return minifiedResult({ sent: true, subject, recipients: recipients || null });
    },
  );

  /**
   * outlook_send_message with files: create the message as a draft, add the
   * files, check Outlook's copy has them all, then send that draft. The
   * sendmail route is left to plain mail, unchanged.
   */
  async function sendWithAttachments(
    a: {
      to?: string[]; cc?: string[]; bcc?: string[]; subject: string; body: string;
      format?: BodyFormat; html?: boolean; table?: TableSpec; saveToSentItems?: boolean; confirmToken?: string;
    },
    files: PreparedAttachment[],
    ctx: Parameters<typeof confirmWrite>[0],
  ) {
    await requireScopes(client, ['Mail.ReadWrite', 'Mail.Send'], 'attach files and send them');
    const message = {
      ...messageBody(a.subject, a.body, resolveFormat(a.format, a.html), a.table),
      ToRecipients: toRecipients(a.to),
      ...(a.cc?.length ? { CcRecipients: toRecipients(a.cc) } : {}),
      ...(a.bcc?.length ? { BccRecipients: toRecipients(a.bcc) } : {}),
      ...(a.saveToSentItems === false ? { SingleValueExtendedProperties: [DELETE_AFTER_SUBMIT] } : {}),
    };
    const recipients = [...(a.to ?? []), ...(a.cc ?? []), ...(a.bcc ?? [])].join(', ');
    const gate = await confirmWrite(ctx, {
      tool: 'outlook_send_message',
      action: 'mail.send',
      message: 'Review and confirm this email and its attachments before it is sent:',
      summary: `Send mail "${a.subject}" to ${recipients || '(no recipients)'}${attachmentSummary(files)}`,
      account: undefined,
      // Draft → attach → send; the token binds each file's SHA-256, so a file
      // that changes before the confirmed call no longer matches it.
      request: {
        method: 'POST',
        path: '/me/messages',
        body: { Message: message, SaveToSentItems: a.saveToSentItems !== false, Attachments: attachmentBinding(files) },
      },
      preview: { attachments: attachmentPreview(files, `email "${a.subject}" to ${recipients || '(no recipients)'}`) },
      confirmToken: a.confirmToken,
    });
    if (gate) return gate;

    const create = await writeOrUnknown(
      () => client.write<{ Id?: string; WebLink?: string }>('POST', '/me/messages', message),
      'Drafts',
    );
    if (!create.ok) return create.result;
    const draftId = create.value?.Id;
    if (!draftId) {
      throw new McpToolError('Outlook did not return the draft it created, so nothing was attached or sent.', {
        hint: 'Check the Drafts folder before trying again.',
      });
    }
    const att = await attachAndVerify(client, draftId, files);
    if (!att.ok) return keptDraft({ subject: a.subject }, draftId, create.value?.WebLink, att.attached, att.warning, true);
    const sent = await writeOrUnknown(() => client.write('POST', `${messagePath(draftId)}/send`), 'Sent Items');
    if (!sent.ok) return sent.result;
    return minifiedResult({
      sent: true,
      messageId: draftId,
      subject: a.subject,
      recipients: recipients || null,
      ...(await filesResult(files, att.attached)),
      note: 'Outlook files the sent copy in Sent Items under a new id.',
    });
  }

  server.registerTool(
    'outlook_create_draft',
    {
      description:
        'Create a draft message in the Drafts folder without sending it. Returns the created draft, which can be changed with outlook_update_draft and sent with outlook_send_draft. ' +
        'Without `attachments` it does not ask to confirm: a draft reaches nobody until it is sent. With `attachments` it asks first, because the files leave this machine: the preview lists each file (name, size, type) and nothing is uploaded until it is confirmed; the result lists each file attached. Calling it twice leaves two drafts. ' +
        TIMEOUT_SENTENCE,
      // Self-only and additive, like outlook_reply with draftOnly: nothing is
      // overwritten or sent. Not idempotent: a repeat creates a second draft.
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true },
      _meta: workMeta('change', { aliases: ['draft', 'draft an email'] }),
      inputSchema: z.object({
        to: recipientList,
        cc: recipientList,
        subject: z.string().describe('Subject line'),
        body: z.string().describe('Message body'),
        format: writeFormatParam,
        html: htmlAliasParam,
        table: tableParam,
        attachments: attachmentsParam,
        confirmToken: confirmTokenParam.describe('Only with `attachments`: the token from the preview'),
      }),
    },
    async ({ to, cc, subject, body, format, html, table, attachments, confirmToken }, ctx) => {
      const payload = {
        ...messageBody(subject, body, resolveFormat(format, html), table),
        ToRecipients: toRecipients(to),
        ...(cc?.length ? { CcRecipients: toRecipients(cc) } : {}),
      };
      const files = await prepareAttachments(attachments, attachOpts);
      if (files.length) {
        await requireScopes(client, ['Mail.ReadWrite'], 'attach files to a draft');
        const gate = await confirmWrite(ctx, {
          tool: 'outlook_create_draft',
          action: 'mail.draft_create',
          message: 'Review and confirm these files before they are uploaded to a new draft (nothing is sent):',
          summary: `Create draft "${subject}"${attachmentSummary(files)}. Nothing is sent.`,
          account: undefined,
          request: { method: 'POST', path: '/me/messages', body: { ...payload, Attachments: attachmentBinding(files) } },
          preview: { attachments: attachmentPreview(files, `new draft "${subject}" in Drafts`) },
          confirmToken,
        });
        if (gate) return gate;
      }
      // Nothing leaves the mailbox, so there is no one to protect with a
      // confirmation (same rule as outlook_reply draftOnly). A lost answer
      // says to look in Drafts before retrying, so a retry does not duplicate.
      const create = await writeOrUnknown(
        () => client.write<{ Id?: string; WebLink?: string }>('POST', '/me/messages', payload),
        'Drafts',
      );
      if (!create.ok) return create.result;
      const created = create.value;
      if (files.length) {
        if (!created?.Id) {
          throw new McpToolError('Outlook did not return the draft it created, so the files were not attached.', {
            hint: 'Check the Drafts folder before trying again.',
          });
        }
        const att = await attachAndVerify(client, created.Id, files);
        if (!att.ok) {
          return minifiedResult({
            created: true,
            Id: created.Id,
            WebLink: created.WebLink,
            attached: att.attached,
            warning: `${att.warning} The draft was created without all its files: add them with outlook_update_draft, or delete it.`,
          });
        }
        return minifiedResult({ created: true, Id: created.Id, WebLink: created.WebLink, ...(await filesResult(files, att.attached)) });
      }
      return minifiedResult({ created: true, Id: created?.Id, WebLink: created?.WebLink });
    },
  );

  registerWrite(server, defineWrite({

    _meta: workMeta('change'),
    name: 'outlook_mark_read',
    description:
      'Mark a message read or unread. The result is verified by re-reading the message — a 2xx alone is not proof it persisted.',
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: true },
    inputSchema: z.object({
      id: z.string().min(1).describe('Message Id'),
      isRead: z.boolean().describe('true to mark read, false to mark unread'),
    }),
    plan: ({ id, isRead }) => {
      const path = messagePath(id);
      const payload = { IsRead: isRead };
      return {
        gate: {
          action: 'mail.mark_read',
          message: 'Review and confirm this change:',
          summary: `Mark message ${id} as ${isRead ? 'read' : 'unread'}`,
          // One signed-in mailbox per server process.
          account: undefined,
          target: id,
          request: { method: 'PATCH', path: path, body: payload },
        },
        state: { path, payload, isRead },
      };
    },
    execute: async ({ path, payload, isRead }) => {
      await client.write('PATCH', path, payload);
      // Re-read rather than trust the status. IsRead is the field the write
      // requested, so it is the field that proves it.
      const after = await client.get<{ IsRead?: boolean }>(`${path}?$select=IsRead`);
      return {
        updated: after?.IsRead === isRead,
        IsRead: after?.IsRead,
        ...(after?.IsRead === isRead ? {} : { warning: 'Outlook accepted the write but the value did not change.' }),
      };
    },
    render: minifiedResult,
  }));

  registerWrite(server, defineWrite({

    _meta: workMeta('change', { aliases: ['flag', 'categorize'] }),
    name: 'outlook_update_message',
    description:
      'Flag, categorise and/or mark read up to 50 messages at once — the filing step of the triage loop (outlook_list_unread_messages → act → update). `flag`: "flagged", "complete" or "none". `categories` replaces a message\'s categories; `addCategories`/`removeCategories` edit each message\'s current list instead (names from outlook_list_categories). Duplicate ids are collapsed, so each message is written once. Each id gets its own result `{ id, ok, error? }`, verified against what Outlook stored; one failure does not stop the rest, but a rejected or missing credential fails the whole call. Only your mailbox changes — nobody is notified.',
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: true },
    inputSchema: z.object({
      messageIds: z.array(z.string().min(1)).min(1).max(50).describe('Message Ids (1 to 50)'),
      flag: z.enum(['flagged', 'complete', 'none']).optional().describe('Follow-up flag to set'),
      categories: z
        .array(z.string().min(1))
        .optional()
        .describe('Replace the categories with exactly these ([] clears them)'),
      addCategories: z.array(z.string().min(1)).optional().describe('Categories to add'),
      removeCategories: z.array(z.string().min(1)).optional().describe('Categories to remove'),
      isRead: z.boolean().optional().describe('true to mark read, false to mark unread'),
    }),
    plan: ({ messageIds, flag, categories, addCategories, removeCategories, isRead }) => {
      const add = addCategories ?? [];
      const remove = removeCategories ?? [];
      const editing = add.length > 0 || remove.length > 0;
      if (categories !== undefined && editing) {
        throw new McpToolError('Pass `categories` or `addCategories`/`removeCategories`, not both.', {
          hint: '`categories` replaces the whole list; the add/remove pair edits the current one.',
        });
      }
      // The part of the PATCH that is the same for every message. An add/remove
      // edit is per message, worked out from each one's current list below.
      const fixed: MessageState = {
        ...(isRead !== undefined ? { IsRead: isRead } : {}),
        ...(flag ? { Flag: { FlagStatus: FLAG_STATUS[flag] } } : {}),
        ...(categories !== undefined ? { Categories: categories } : {}),
      };
      if (Object.keys(fixed).length === 0 && !editing) {
        throw new McpToolError('Nothing to update.', {
          hint: 'Pass at least one of flag, isRead, categories, addCategories or removeCategories.',
        });
      }

      const ids = [...new Set(messageIds)];
      const changes = [
        ...(flag ? [`flag ${flag}`] : []),
        ...(isRead !== undefined ? [isRead ? 'mark read' : 'mark unread'] : []),
        ...(categories !== undefined ? [`set categories [${categories.join(', ')}]`] : []),
        ...(add.length ? [`add categories [${add.join(', ')}]`] : []),
        ...(remove.length ? [`remove categories [${remove.join(', ')}]`] : []),
      ];
      return {
        gate: {
          action: 'mail.update',
          message: 'Review and confirm this change:',
          summary: `Update ${ids.length} message${ids.length === 1 ? '' : 's'}: ${changes.join('; ')}`,
          // One signed-in mailbox per server process.
          account: undefined,
          target: ids.join(','),
          request: {
            method: 'PATCH',
            path: ids.length === 1 ? messagePath(ids[0]) : '/me/messages/{id}',
            body: editing
              ? { ...fixed, Categories: `(each message's current categories${add.length ? ` + ${add.join(', ')}` : ''}${remove.length ? ` - ${remove.join(', ')}` : ''})` }
              : fixed,
          },
        },
        state: { ids, fixed, editing, add, remove },
      };
    },
    execute: async ({ ids, fixed, editing, add, remove }) => {
      const results = await mapWithConcurrency(ids, UPDATE_CONCURRENCY, async (id) => {
        try {
          const payload: MessageState = { ...fixed };
          if (editing) {
            // PATCH replaces the whole list, so build it from the current one.
            const current = await client.get<MessageState>(`${messagePath(id)}?$select=Categories`);
            payload.Categories = editCategories(current?.Categories, add, remove);
          }
          const echoed = await client.write<MessageState | undefined>('PATCH', messagePath(id), payload);
          // Outlook answers a PATCH with the updated message; check that rather
          // than trust the 2xx, and re-read only when it came back without one.
          const after =
            echoed && typeof echoed === 'object'
              ? echoed
              : ((await client.get<MessageState>(`${messagePath(id)}?$select=IsRead,Flag,Categories`)) ?? {});
          const unchanged = unchangedFields(payload, after);
          return unchanged.length
            ? { id, ok: false, error: `Outlook accepted the write but these did not change: ${unchanged.join(', ')}.` }
            : { id, ok: true };
        } catch (e) {
          // A rejected or missing credential fails every id alike: stop and say so once.
          if (isCredentialFailure(e)) throw e;
          // PATCH is idempotent, so a failed id is safe to send again as-is.
          return { id, ok: false, error: messageOf(e) };
        }
      });
      const updated = results.filter((r) => r.ok).length;
      return { updated, failed: results.length - updated, results };
    },
    render: minifiedResult,
  }));

  registerWrite(server, defineWrite({

    _meta: workMeta('change', { aliases: ['file', 'archive'] }),
    name: 'outlook_move_message',
    description:
      'Move a message to another folder (e.g. "archive", "deleteditems", or a folder id from outlook_list_folders). Moving assigns a NEW message id, which is returned.',
    annotations: { readOnlyHint: false, destructiveHint: false, openWorldHint: true },
    inputSchema: z.object({
      id: z.string().min(1).describe('Message Id'),
      destination: z
        .string()
        .min(1)
        .describe('Destination folder id, well-known name or slash path (e.g. "archive", "Inbox/Dev/Jira")'),
    }),
    plan: async ({ id, destination }) => {
      const path = `${messagePath(id)}/move`;
      const payload = { DestinationId: await resolveFolder(client, destination) };
      return {
        gate: {
          action: 'mail.move',
          message: 'Review and confirm this move:',
          summary: `Move message ${id} to ${destination}`,
          // One signed-in mailbox per server process.
          account: undefined,
          target: id,
          request: { method: 'POST', path: path, body: payload },
        },
        state: { path, payload },
      };
    },
    execute: async ({ path, payload }) => {
      const moved = await client.write<{ Id?: string; ParentFolderId?: string }>('POST', path, payload);
      return {
        moved: true,
        newId: moved?.Id,
        ParentFolderId: moved?.ParentFolderId,
        note: 'The message has a new Id after a move; the old one no longer resolves.',
      };
    },
    render: minifiedResult,
    produces: { newId: (r: { newId?: string }) => r.newId },
  }));

  server.registerTool(
    'outlook_create_event',
    {
      description:
        'Create a calendar event or meeting. A Microsoft Teams meeting is attached by default (`teamsMeeting: false` to skip) and its join link is returned. `timeZone` takes a WINDOWS zone name such as "Eastern Standard Time", not an IANA name. Attendees are emailed an invitation. To pick a time first, use outlook_find_meeting_times: each suggestion it returns carries `createEventArgs` that can be passed here as-is (add `subject` if the search did not set one). Pass `recurrence` to create a recurring series instead of one event — e.g. every other Thursday: { pattern: "weekly", interval: 2, daysOfWeek: ["thursday"] }, ending on `endDate`, after `occurrences`, or never; `start`/`end` are the FIRST meeting, and the series starts on that date. The confirmation spells the recurrence out in words. ' +
        SETTINGS_SENTENCE +
        ' With `recurrence` they apply to the whole series. The result reports the settings Outlook stored and warns if one did not stick.' +
        ' ' +
        CONFIRM_FLOW_SENTENCE +
        ' ' +
        TIMEOUT_SENTENCE +
        ' ' +
        CONFIRM_INJECTION_RULE,
      annotations: { readOnlyHint: false, destructiveHint: true, openWorldHint: true },
      _meta: workMeta('change', { aliases: ['book a meeting', 'schedule a meeting', 'invite'] }),
      inputSchema: createEventInput,
    },
    async (args, ctx) => {
      const { subject, timeZone, location, body, attendees, optionalAttendees, teamsMeeting, recurrence, confirmToken } = args;
      const bodyFormat = resolveFormat(args.format, args.html);
      // An all-day event runs midnight to midnight; a date alone is accepted
      // and its end defaults to the next day.
      let start = args.start;
      let end = args.end;
      if (args.isAllDay === true) {
        start = allDayBoundary(start, 'start');
        end = end !== undefined ? allDayBoundary(end, 'end') : addDays(start, 1);
        assertAllDayRange(start, end);
      } else if (end === undefined) {
        throw new McpToolError('`end` is required.', {
          hint: 'Give the end time, or pass isAllDay: true for an all-day event (its end defaults to the next day).',
        });
      }
      const settings = buildEventSettings(args);
      const settingLines = describeEventSettings(settings);
      const wantTeams = teamsMeeting !== false;
      const allAttendees = [
        ...(attendees ?? []).map((a) => attendee(a, 'Required')),
        ...(optionalAttendees ?? []).map((a) => attendee(a, 'Optional')),
      ];
      // Falls back to UTC only when the mailbox itself declares no zone; a
      // failed lookup refuses rather than guessing.
      const tz = timeZone ?? (await mailboxTimeZone(client, { required: true })) ?? 'UTC';
      const Recurrence = recurrence ? buildRecurrence(recurrence, start, tz) : undefined;
      const repeats = describeRecurrence(Recurrence);
      const payload = {
        Subject: subject,
        Start: { DateTime: start, TimeZone: tz },
        End: { DateTime: end, TimeZone: tz },
        ...(location ? { Location: { DisplayName: location } } : {}),
        ...(body ? { Body: composeBody(body, bodyFormat) } : {}),
        ...(allAttendees.length ? { Attendees: allAttendees } : {}),
        ...(wantTeams ? TEAMS : {}),
        ...(Recurrence ? { Recurrence } : {}),
        ...settings,
      };
      const preview: Record<string, unknown> = {
        ...(repeats ? { recurrence: repeats } : {}),
        ...(settingLines.length
          ? { settings: settingLines, ...(repeats ? { appliesTo: 'the whole series (every occurrence)' } : {}) }
          : {}),
      };
      const gate = await confirmWrite(ctx, {
        tool: 'outlook_create_event',
        action: 'calendar.create_event',
        message: repeats
          ? 'Review and confirm this recurring series (attendees are emailed an invitation to the whole series):'
          : 'Review and confirm this event (attendees are emailed an invitation):',
        summary:
          `Create ${repeats ? 'recurring ' : ''}${wantTeams ? 'Teams meeting' : 'event'} "${subject}" ${start} to ${end} (${tz})` +
          (repeats ? `, repeating: ${repeats}` : '') +
          (settingLines.length ? `; ${settingLines.join('; ')}` : ''),
        ...(Object.keys(preview).length ? { preview } : {}),
        // One signed-in mailbox per server process.
        account: undefined,
        request: { method: 'POST', path: '/me/events', body: payload },
        confirmToken,
      });
      if (gate) return gate;
      const write = await writeOrUnknown(
        () => client.write<StoredEvent & { WebLink?: string }>('POST', '/me/events', payload),
        'the calendar (outlook_list_events)',
      );
      if (!write.ok) return write.result;
      const created = write.value;
      let joinUrl = joinUrlOf(created);
      // A 201 is not proof the Teams meeting was provisioned — the link is.
      // Re-read once in case it was filled in after the create returned.
      if (wantTeams && !joinUrl && created?.Id) {
        const after = await client.get<StoredEvent>(
          `/me/events/${encodeURIComponent(created.Id)}?$select=OnlineMeeting`,
        );
        joinUrl = joinUrlOf(after);
      }
      // Check the settings against what Outlook stored: the create's echo, or
      // a re-read when the echo leaves any of them out.
      const sent = settingsKeys(settings);
      let stored: EventSettings | undefined = created;
      if (sent.length && created?.Id && sent.some((k) => created[k] === undefined)) {
        stored = await client.get<StoredEvent>(
          `/me/events/${encodeURIComponent(created.Id)}?$select=${SETTINGS_SELECT}`,
        );
      }
      const notStuck = sent.length ? unchangedSettings(settings, stored) : [];
      const warnings = [
        ...(wantTeams && !joinUrl ? ['The event was created, but Outlook returned no Teams join link.'] : []),
        ...(notStuck.length
          ? [`The event was created, but Outlook does not show these settings as sent: ${notStuck.join(', ')}.`]
          : []),
      ];
      return minifiedResult({
        created: true,
        Id: created?.Id,
        WebLink: created?.WebLink,
        TimeZone: tz,
        ...(Recurrence
          ? { Type: created?.Type ?? 'SeriesMaster', Recurrence: describeRecurrence(created?.Recurrence) ?? repeats }
          : {}),
        ...(joinUrl ? { JoinUrl: joinUrl } : {}),
        ...Object.fromEntries(sent.map((k) => [k, stored?.[k] ?? settings[k]])),
        ...(warnings.length ? { warning: warnings.join(' ') } : {}),
      });
    },
  );

  server.registerTool(
    'outlook_update_event',
    {
      description:
        'Update a meeting you organize: retitle, move, relocate, edit the description, or add/remove attendees. Moving only `start` keeps the meeting\'s length. It does not add a Microsoft Teams meeting unless you pass `teamsMeeting: true` (on an event that lacks one). Attendees are sent an updated invitation (and when the time changes their responses reset to Not responded). On recurring meetings pass `scope`: "series" (whole series, from a master or occurrence id) or "occurrence" (one meeting); the confirmation shows the scope, the recurrence in words, how many occurrences are affected when known, and the re-notification. Only the organizer can update a meeting — an attendee\'s edit would change their own copy alone, so it is refused. Pass `recurrence` (same shape as outlook_create_event\'s) with a SERIES MASTER\'s id to change the whole series\' pattern or end, or with a one-off event\'s id to make it recurring; an occurrence\'s id is refused (use its series master, `SeriesMasterId` in outlook_get_event view:"full"). The new recurrence replaces the old one and starts on the event\'s (new) start date. ' +
        SETTINGS_SENTENCE +
        ' `addCategories`/`removeCategories` edit the current categories instead of replacing them. On a series master\'s id the settings apply to the whole series; on an occurrence\'s id, to that occurrence only (Outlook keeps it as an exception). Moving an all-day event keeps it all day; `isAllDay: false` on one needs new `start` and `end` times. The result is verified by re-reading the event.' +
        ' ' +
        CONFIRM_FLOW_SENTENCE +
        ' ' +
        CONFIRM_INJECTION_RULE,
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: true },
      _meta: workMeta('change', { aliases: ['reschedule', 'move the meeting'] }),
      inputSchema: z.object({
        id: z.string().min(1).describe('Event Id from outlook_list_events or outlook_get_event'),
        subject: z.string().optional().describe('New title'),
        start: z.string().optional().describe('New start, ISO 8601 local time e.g. 2026-09-22T15:00:00'),
        end: z
          .string()
          .optional()
          .describe('New end. Omit when moving `start` to keep the current length.'),
        timeZone: z
          .string()
          .optional()
          .describe('Windows time-zone name for start/end. Defaults to the MAILBOX time zone.'),
        location: z.string().optional().describe('New location display name'),
        body: z.string().optional().describe('New description (replaces the existing one). Plain text by default; with format "html" (or html: true) it is sent as HTML, so <table>/<th>/<td colspan>, <a>, <strong>, <em>, lists and inline style="color:…;background-color:…" are kept as written.'),
        format: writeFormatParam.describe('How `body` is written: "text" (default), "markdown" or "html". Only with `body`.'),
        html: htmlAliasParam,
        scope: z
          .enum(['occurrence', 'series'])
          .optional()
          .describe('What to change on a recurring meeting. "series" changes the whole series (an occurrence id is resolved to its series master); "occurrence" changes only the one meeting the id names (an occurrence id, not a master id). Omit it and the id decides: a master id is the series, an occurrence id is that occurrence; the confirmation says which.'),
        addAttendees: recipientList.describe('Required attendees to add'),
        addOptionalAttendees: recipientList.describe('Optional attendees to add'),
        removeAttendees: recipientList.describe('Attendees to remove'),
        teamsMeeting: addTeamsMeetingParam,
        recurrence: recurrenceInput.optional(),
        ...eventSettingsFields,
        addCategories: z.array(z.string().min(1)).optional().describe('Categories to add to the current ones'),
        removeCategories: z.array(z.string().min(1)).optional().describe('Categories to remove from the current ones'),
        confirmToken: confirmTokenParam,
      }),
    },
    async (args, ctx) => {
      const addCats = args.addCategories ?? [];
      const removeCats = args.removeCategories ?? [];
      const editingCats = addCats.length > 0 || removeCats.length > 0;
      if (args.categories !== undefined && editingCats) {
        throw new McpToolError('Pass `categories` or `addCategories`/`removeCategories`, not both.', {
          hint: '`categories` replaces the whole list; the add/remove pair edits the current one.',
        });
      }
      const tz = args.timeZone ?? (await mailboxTimeZone(client, { required: true })) ?? 'UTC';
      let eventId = args.id;
      let path = `/me/events/${encodeURIComponent(eventId)}`;
      const readEvent = (zone: string) =>
        client.get<StoredEvent>(`${path}?$select=${EVENT_STATE_SELECT}`, {
          prefer: `outlook.timezone="${zone}"`,
        });
      let current = await readEvent(tz);
      // scope: check it against what the id really is, and resolve a series change to its master.
      const kind = current?.Type;
      const inSeries = kind === 'Occurrence' || kind === 'Exception';
      if (args.scope === 'series') {
        if (inSeries) {
          if (!current?.SeriesMasterId) {
            throw new McpToolError('Cannot find the series master for this occurrence.', {
              hint: 'Read it with outlook_get_event view:"full" and pass its SeriesMasterId as `id`.',
            });
          }
          eventId = current.SeriesMasterId;
          path = `/me/events/${encodeURIComponent(eventId)}`;
          current = await readEvent(tz);
        } else if (kind !== 'SeriesMaster') {
          throw new McpToolError('This event is not part of a recurring series.', {
            hint: 'Omit `scope` to change this one event, or pass a recurring meeting\'s id.',
          });
        }
      } else if (args.scope === 'occurrence') {
        if (kind === 'SeriesMaster') {
          throw new McpToolError('This id is the series master, so it would change the whole series, not one occurrence.', {
            hint: 'Pass an occurrence\'s id (outlook_list_events with type "Occurrence"; its SeriesMasterId is this one), or scope: "series" to change them all.',
          });
        }
        if (!inSeries) {
          throw new McpToolError('This event is not part of a recurring series.', {
            hint: 'Omit `scope` to change this one event.',
          });
        }
      }
      if (current?.IsOrganizer === false) {
        throw new McpToolError('Only the organizer can update this meeting.', {
          hint:
            "You are an attendee. Changing your copy would not reach the organizer or anyone else; ask the organizer, or propose a new time from Outlook.",
        });
      }

      const payload: Record<string, unknown> = {};
      if (args.subject !== undefined) payload.Subject = args.subject;
      if (args.location !== undefined) payload.Location = { DisplayName: args.location };
      if (args.body !== undefined) payload.Body = composeBody(args.body, resolveFormat(args.format, args.html));

      // All-day: Outlook needs midnight-to-midnight. Making an event all day
      // (or moving one that already is) works in dates; a timed event made all
      // day lands on its own date, one day long.
      const allDay =
        args.isAllDay === true ||
        (args.isAllDay === undefined && current?.IsAllDay === true && (args.start !== undefined || args.end !== undefined));
      if (args.isAllDay === false && current?.IsAllDay === true && (args.start === undefined || args.end === undefined)) {
        throw new McpToolError('Turning all day off needs new `start` and `end` times.', {
          hint: 'An all-day event runs midnight to midnight; give the timed start and end it should have instead.',
        });
      }
      if (allDay) {
        const curStart = current?.Start?.DateTime;
        const curEnd = current?.End?.DateTime;
        let start: string;
        if (args.start !== undefined) start = allDayBoundary(args.start, 'start');
        else if (curStart) start = `${curStart.slice(0, 10)}T00:00:00`;
        else {
          throw new McpToolError('Cannot read the event\'s current start to make it all day.', {
            hint: 'Pass `start` (a date, YYYY-MM-DD).',
          });
        }
        let end: string;
        if (args.end !== undefined) end = allDayBoundary(args.end, 'end');
        else if (current?.IsAllDay === true && args.start !== undefined && curStart && curEnd) {
          // Moving an all-day event keeps its length in days.
          end = addDays(start, Math.max(1, Math.round((naiveMs(curEnd) - naiveMs(curStart)) / 86_400_000)));
        } else if (current?.IsAllDay === true && args.start === undefined && curEnd) {
          end = `${curEnd.slice(0, 10)}T00:00:00`;
        } else end = addDays(start, 1);
        assertAllDayRange(start, end);
        payload.Start = { DateTime: start, TimeZone: tz };
        payload.End = { DateTime: end, TimeZone: tz };
      } else if (args.start !== undefined || args.end !== undefined) {
        const start = args.start !== undefined ? dateTimeTimeZone(args.start, tz) : undefined;
        let end = args.end !== undefined ? dateTimeTimeZone(args.end, tz) : undefined;
        // Moving the start alone keeps the length. The current times were read
        // in `tz`, so convert the duration onto whatever zone the new start uses.
        if (start && !end && current?.Start?.DateTime && current?.End?.DateTime) {
          const length = naiveMs(current.End.DateTime) - naiveMs(current.Start.DateTime);
          end = { DateTime: fromNaiveMs(naiveMs(start.DateTime) + length), TimeZone: start.TimeZone };
        }
        // A wall-clock time and one with an offset cannot be ordered without
        // the Windows zone's rules, which we do not have. Refuse rather than
        // skip the order check and write a meeting that ends before it starts.
        if (args.start !== undefined && args.end !== undefined && start?.TimeZone !== end?.TimeZone) {
          throw new McpToolError('`start` and `end` are in different zones.', {
            hint: 'Give both the same way: both local wall-clock times, or both with Z or an offset.',
          });
        }
        // Order check against the start the meeting will have. When only `end`
        // moves that is the current start, read in the end's zone.
        const startIn =
          start ??
          (end && end.TimeZone !== tz
            ? (await readEvent(end.TimeZone))?.Start
            : current?.Start);
        if (
          end &&
          startIn?.DateTime &&
          naiveMs(end.DateTime) <= naiveMs(startIn.DateTime)
        ) {
          throw new McpToolError('The meeting would end before it starts.', {
            hint: '`end` must be later than `start`.',
          });
        }
        if (start) payload.Start = start;
        if (end) payload.End = end;
      }

      const adding = [
        ...(args.addAttendees ?? []).map((a) => attendee(a, 'Required')),
        ...(args.addOptionalAttendees ?? []).map((a) => attendee(a, 'Optional')),
      ];
      const removing = new Set((args.removeAttendees ?? []).map((a) => a.toLowerCase()));
      if (adding.length || removing.size) {
        // PATCH replaces the whole list, so build it from the current one.
        const next: Attendee[] = (current?.Attendees ?? [])
          .filter((a) => !removing.has(lower(a) ?? ''))
          .map(({ Type, EmailAddress }) => ({ Type, EmailAddress }));
        for (const a of adding) {
          if (!next.some((n) => lower(n) === lower(a))) next.push(a);
        }
        payload.Attendees = next;
      }

      const addTeams = args.teamsMeeting === true && !(current && isTeams(current));
      if (addTeams) Object.assign(payload, TEAMS);

      let repeats: string | undefined;
      if (args.recurrence) {
        if (current?.Type === 'Occurrence' || current?.Type === 'Exception') {
          throw new McpToolError('This is one occurrence of a series; a recurrence belongs to the series master.', {
            hint: current.SeriesMasterId
              ? `Pass the series master's id (${current.SeriesMasterId}) to change the whole series.`
              : "Pass the series master's id (SeriesMasterId in outlook_get_event view:\"full\") to change the whole series.",
          });
        }
        // The series starts with its first meeting: the new start if it moves,
        // else the current one (read in `tz`).
        const first = (payload.Start as { DateTime: string; TimeZone: string } | undefined) ?? {
          DateTime: current?.Start?.DateTime ?? '',
          TimeZone: tz,
        };
        const recurrence = buildRecurrence(args.recurrence, first.DateTime, first.TimeZone);
        payload.Recurrence = recurrence;
        repeats = describeRecurrence(recurrence);
      }

      // PATCH replaces the whole category list, so an add/remove edit is built
      // from the current one.
      const settings = buildEventSettings({
        ...args,
        categories: editingCats ? editCategories(current?.Categories, addCats, removeCats) : args.categories,
      });
      Object.assign(payload, settings);
      const settingLines = describeEventSettings(settings);
      const seriesText = describeRecurrence(current?.Recurrence);
      const effectiveScope =
        current?.Type === 'SeriesMaster' ? 'series' : current?.Type === 'Occurrence' || current?.Type === 'Exception' ? 'occurrence' : undefined;
      const affected =
        effectiveScope === 'series'
          ? await occurrencesAffected(client, eventId, current?.Recurrence, current?.Start?.DateTime, tz)
          : effectiveScope === 'occurrence'
            ? '1 occurrence'
            : undefined;
      const hasAttendees = (current?.Attendees?.length ?? 0) > 0 || adding.length > 0;
      const timeMoves = payload.Start !== undefined || payload.End !== undefined;
      const appliesTo =
        current?.Type === 'SeriesMaster'
          ? 'the whole series (every occurrence)'
          : current?.Type === 'Occurrence' || current?.Type === 'Exception'
            ? 'this occurrence only; the rest of the series is unchanged'
            : undefined;

      if (Object.keys(payload).length === 0) {
        throw new McpToolError('Nothing to update.', {
          hint: 'Pass at least one of subject, start, end, location, body, attendee changes, recurrence, teamsMeeting: true, showAs, a reminder, isAllDay, sensitivity, categories (or add/remove) or responseRequested.',
        });
      }
      const preview: Record<string, unknown> = {
        ...(effectiveScope
          ? { scope: `${effectiveScope}${args.scope === undefined ? ' (from the id; pass scope to be explicit)' : ''}` }
          : {}),
        ...(repeats ? { recurrence: repeats } : seriesText ? { recurrence: seriesText } : {}),
        ...(appliesTo ? { appliesTo } : {}),
        ...(affected ? { occurrencesAffected: affected } : {}),
        ...(hasAttendees
          ? {
              notifications: `Attendees are re-notified with an updated invitation${timeMoves ? ' and their responses reset to Not responded' : ''}.`,
            }
          : {}),
        ...(settingLines.length ? { settings: settingLines } : {}),
      };

      const gate = await confirmWrite(ctx, {
        tool: 'outlook_update_event',
        action: 'calendar.update_event',
        message: addTeams
          ? 'Review and confirm this change (attendees are sent an updated invitation). This will also make it a Microsoft Teams meeting: attendees get a Teams join link.'
          : 'Review and confirm this change (attendees are sent an updated invitation):',
        summary: `Update "${current?.Subject ?? eventId}"${effectiveScope ? ` (${effectiveScope === 'series' ? 'whole series' : 'this occurrence only'})` : ''}: ${[
          Object.keys(payload).filter((k) => !(k in TEAMS)).join(', '),
          addTeams ? 'this will also make it a Microsoft Teams meeting' : '',
          repeats ? `repeating: ${repeats}` : '',
          settingLines.join('; '),
          settingLines.length && appliesTo ? `applies to ${appliesTo}` : '',
        ]
          .filter((part) => part !== '')
          .join('; ')}`,
        // One signed-in mailbox per server process.
        account: undefined,
        target: eventId,
        request: { method: 'PATCH', path, body: payload },
        ...(Object.keys(preview).length ? { preview } : {}),
        confirmToken: args.confirmToken,
      });
      if (gate) return gate;

      await client.write('PATCH', path, payload);

      // Re-read rather than trust the status, in the zone the write used so
      // the times compare like for like.
      // Start and End share a zone (enforced above), but either may be alone.
      const writtenZone =
        ((payload.Start ?? payload.End) as { TimeZone?: string } | undefined)?.TimeZone ?? tz;
      const after = await readEvent(writtenZone);
      const unchanged: string[] = [];
      if (payload.Subject !== undefined && after?.Subject !== payload.Subject) unchanged.push('Subject');
      for (const key of ['Start', 'End'] as const) {
        const want = payload[key] as { DateTime: string } | undefined;
        if (want && trimTime(after?.[key]?.DateTime) !== trimTime(want.DateTime)) unchanged.push(key);
      }
      if (payload.Location !== undefined && after?.Location?.DisplayName !== args.location) {
        unchanged.push('Location');
      }
      if (payload.Attendees !== undefined) {
        const want = (payload.Attendees as Attendee[]).map(lower).sort().join();
        const got = (after?.Attendees ?? []).map(lower).sort().join();
        if (want !== got) unchanged.push('Attendees');
      }
      if (payload.Recurrence !== undefined && !sameRecurrence(payload.Recurrence as OutlookRecurrence, after?.Recurrence)) {
        unchanged.push('Recurrence');
      }
      unchanged.push(...unchangedSettings(settings, after));
      const joinUrl = joinUrlOf(after);
      if (addTeams && !joinUrl) unchanged.push('Teams meeting');

      return minifiedResult({
        updated: unchanged.length === 0,
        Id: after?.Id ?? eventId,
        changed: Object.keys(payload),
        ...(repeats ? { Recurrence: describeRecurrence(after?.Recurrence) ?? repeats } : {}),
        ...(joinUrl ? { JoinUrl: joinUrl } : {}),
        ...(unchanged.length
          ? { warning: `Outlook accepted the update but these did not change: ${unchanged.join(', ')}.` }
          : {}),
      });
    },
  );

  server.registerTool(
    'outlook_respond_to_invite',
    {
      description:
        'Accept, tentatively accept or decline a meeting invitation. Pass the invite\'s `messageId` (from outlook_list_unread_messages, which marks it kind "meetingRequest") or the event\'s `eventId` — exactly one. The organizer is sent your response unless `sendResponse: false`, in which case only your calendar changes and no confirmation is asked. Cancelled meetings and meetings you organize are refused. The result is verified by re-reading the event\'s response status; a declined meeting may leave your calendar entirely. Outlook then moves the invite message itself to Deleted Items (under a new id), so an answered invite needs no outlook_mark_read.' +
        ' ' +
        CONFIRM_FLOW_SENTENCE +
        ' ' +
        TIMEOUT_SENTENCE +
        ' ' +
        CONFIRM_INJECTION_RULE,
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: true },
      _meta: workMeta('send', { aliases: ['accept', 'decline', 'rsvp'] }),
      inputSchema: z.object({
        messageId: z
          .string()
          .min(1)
          .optional()
          .describe('Id of the invite message (resolved to its event). Give this or eventId.'),
        eventId: z.string().min(1).optional().describe('Event Id. Give this or messageId.'),
        response: z.enum(['accept', 'tentative', 'decline']).describe('Your answer'),
        comment: z.string().optional().describe('Note to the organizer sent with the response'),
        sendResponse: z
          .boolean()
          .optional()
          .describe('Tell the organizer (default true). false changes only your calendar.'),
        confirmToken: confirmTokenParam,
      }),
    },
    async ({ messageId, eventId, response, comment, sendResponse, confirmToken }, ctx) => {
      if ((messageId === undefined) === (eventId === undefined)) {
        throw new McpToolError('Pass exactly one of messageId or eventId.', {
          hint: 'messageId is the invite in your inbox; eventId is the meeting on your calendar.',
        });
      }

      let event: InviteEvent | undefined;
      if (messageId !== undefined) {
        // A plain message has no Event to expand, which is how a non-invite
        // shows. An invite whose meeting is gone (already declined, cancelled
        // or deleted) is still an EventMessage, but expands an empty Event.
        const msg = await client.get<{ Event?: InviteEvent; MeetingMessageType?: string; '@odata.type'?: string }>(
          messagePath(messageId),
          { query: { $select: `Id,${MEETING_MESSAGE_TYPE}`, $expand: EVENT_EXPAND } },
        );
        event = resolvedEvent(msg?.Event);
        if (!event) {
          if (isMeetingMessage(msg)) {
            throw new McpToolError(
              "This invite's meeting is no longer on your calendar (already declined, cancelled or deleted) — there is nothing to respond to.",
              { hint: "Mark the invite read or file it; answering it again is not possible." },
            );
          }
          throw new McpToolError('That message is not a meeting invite.', {
            hint: 'Only messages outlook_list_unread_messages marks kind "meetingRequest" carry an event to answer.',
          });
        }
      } else {
        event = await client.get<InviteEvent>(
          `/me/events/${encodeURIComponent(eventId!)}?$select=${INVITE_EVENT_SELECT}`,
        );
      }
      const id = event?.Id ?? eventId!;

      if (event?.IsCancelled === true) {
        throw new McpToolError('This meeting has been cancelled; there is nothing to respond to.', {
          hint: 'Remove it from your calendar with outlook_delete_event if it is still shown.',
        });
      }
      if (event?.IsOrganizer === true || event?.ResponseStatus?.Response === 'Organizer') {
        throw new McpToolError('You organize this meeting, so you cannot respond to it.', {
          hint: 'To change or call it off, use outlook_update_event or Outlook itself.',
        });
      }

      const { verb, status } = INVITE_RESPONSES[response];
      const notify = sendResponse !== false;
      // Outlook rejects SendResponse:false alongside ANY Comment, even an empty
      // one ("'SendResponse' must be true when 'Comment' is not null" — live,
      // 2026-10-10), so the key is only sent when there is text to send.
      if (!notify && comment) {
        throw new McpToolError('A comment can only go with a response the organizer receives.', {
          hint: 'Drop the comment, or leave sendResponse at its default (true) so the organizer gets both.',
        });
      }
      const path = `/me/events/${encodeURIComponent(id)}/${verb}`;
      const payload = { ...(comment ? { Comment: comment } : {}), SendResponse: notify };

      // Only a response the organizer receives reaches another person; without
      // one this is a change to your own calendar and needs no confirmation.
      if (notify) {
        const when = `${trimTime(event?.Start?.DateTime) ?? '?'} to ${trimTime(event?.End?.DateTime) ?? '?'}${event?.Start?.TimeZone ? ` (${event.Start.TimeZone})` : ''}`;
        const organizer = event?.Organizer?.EmailAddress?.Address ?? 'the organizer';
        const gate = await confirmWrite(ctx, {
          tool: 'outlook_respond_to_invite',
          action: 'calendar.respond_to_invite',
          message: 'Review and confirm this response (the organizer is notified):',
          summary:
            `${response === 'tentative' ? 'Tentatively accept' : response === 'accept' ? 'Accept' : 'Decline'}` +
            ` "${event?.Subject ?? id}" ${when}, organized by ${organizer}` +
            (comment ? `, with comment: "${comment}"` : ''),
          // One signed-in mailbox per server process.
          account: undefined,
          target: id,
          request: { method: 'POST', path, body: payload },
          confirmToken,
        });
        if (gate) return gate;
      }

      const write = await writeOrUnknown(
        () => client.write('POST', path, payload),
        "the event's response (outlook_get_event)",
      );
      if (!write.ok) return write.result;

      // Re-read rather than trust the 202. Declining can remove the event from
      // the calendar, so a 404 after a decline is the expected end; any other
      // failed read-back (a 5xx, a timeout) says nothing either way.
      let after: InviteEvent | undefined;
      try {
        after = await client.get<InviteEvent>(
          `/me/events/${encodeURIComponent(id)}?$select=ResponseStatus`,
        );
      } catch (e) {
        if (response === 'decline' && errorStatusOf(e) === 404) {
          return minifiedResult({
            responded: true,
            eventId: id,
            response: status,
            sentResponse: notify,
            note: 'The declined meeting is no longer on your calendar.',
            inviteMessage: INVITE_FILED_NOTE,
          });
        }
        return minifiedResult({
          responded: null,
          eventId: id,
          sentResponse: notify,
          warning: `Outlook accepted the response but re-reading the event failed (${messageOf(e)}), so it is unverified.`,
          inviteMessage: INVITE_FILED_NOTE,
        });
      }
      const got = after?.ResponseStatus?.Response;
      return minifiedResult({
        responded: got === status,
        eventId: id,
        response: got,
        sentResponse: notify,
        ...(got === status
          ? {}
          : { warning: `Outlook accepted the response but the status did not change (still ${got ?? 'unknown'}).` }),
        inviteMessage: INVITE_FILED_NOTE,
      });
    },
  );

  server.registerTool(
    'outlook_delete_event',
    {
      description:
        'Delete a calendar event. An occurrence\'s id deletes only that occurrence; a series master\'s id (Type "SeriesMaster" in outlook_get_event) deletes the WHOLE series. Only the organizer can delete a meeting — for an invite you received, decline it with outlook_respond_to_invite instead (a meeting the organizer already cancelled can be removed here). Deleting a meeting that has attendees sends each of them a cancellation, so it is confirmed first; your own appointment with no attendees, or a cancelled meeting, is removed without asking because only your calendar changes. The result is verified by re-reading the event.' +
        ' ' +
        CONFIRM_FLOW_SENTENCE +
        ' ' +
        TIMEOUT_SENTENCE +
        ' ' +
        CONFIRM_INJECTION_RULE,
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: true },
      _meta: workMeta('change', { aliases: ['cancel the meeting'] }),
      inputSchema: z.object({
        id: z
          .string()
          .min(1)
          .describe('Event Id from outlook_list_events or outlook_get_event (an occurrence, or a series master)'),
        confirmToken: confirmTokenParam,
      }),
    },
    async ({ id, confirmToken }, ctx) => {
      const path = `/me/events/${encodeURIComponent(id)}`;
      // The zone is only for stating the time in the preview; a failed lookup
      // leaves Outlook's own zone rather than blocking the delete.
      const zone = await mailboxTimeZone(client);
      const event = await client.get<DeletableEvent>(
        `${path}?$select=${DELETE_EVENT_SELECT}`,
        zone ? { prefer: `outlook.timezone="${zone}"` } : {},
      );

      const organizer = event?.IsOrganizer === true || event?.ResponseStatus?.Response === 'Organizer';
      const cancelled = event?.IsCancelled === true;
      if (!organizer && !cancelled) {
        throw new McpToolError('Only the organizer can delete this meeting.', {
          hint:
            'You are an attendee: deleting your copy would not tell the organizer. To drop it, decline with outlook_respond_to_invite (response: "decline"), which also removes it from your calendar.',
        });
      }

      const scope =
        event?.Type === 'SeriesMaster'
          ? 'the whole series (every occurrence)'
          : event?.Type === 'Occurrence' || event?.Type === 'Exception'
            ? 'only this occurrence (the rest of the series stays)'
            : 'this event';
      const attendeeCount = event?.Attendees?.length ?? 0;
      // An organizer deleting a meeting with attendees sends each a
      // cancellation. A cancelled meeting (an attendee's leftover copy) or an
      // appointment with nobody invited changes only this calendar, so — like
      // outlook_respond_to_invite with sendResponse:false — it needs no confirmation.
      const notifies = organizer && !cancelled && attendeeCount > 0;

      if (notifies) {
        const when = `${trimTime(event?.Start?.DateTime) ?? '?'} to ${trimTime(event?.End?.DateTime) ?? '?'}${event?.Start?.TimeZone ? ` (${event.Start.TimeZone})` : ''}`;
        const gate = await confirmWrite(ctx, {
          tool: 'outlook_delete_event',
          action: 'calendar.delete_event',
          message: 'Review and confirm this deletion (every attendee is sent a cancellation):',
          summary:
            `Delete "${event?.Subject ?? id}" ${when} — ${scope}; ` +
            `${attendeeCount} attendee${attendeeCount === 1 ? '' : 's'} will be sent a cancellation`,
          // One signed-in mailbox per server process.
          account: undefined,
          target: id,
          request: { method: 'DELETE', path },
          preview: { scope, attendees: attendeeCount },
          confirmToken,
        });
        if (gate) return gate;
      }

      const write = await writeOrUnknown(
        () => client.write('DELETE', path),
        'the calendar (outlook_get_event)',
      );
      if (!write.ok) return write.result;

      // Re-read rather than trust the 204: a 404 is the proof it is gone; any
      // other failed read (a 5xx, a timeout) says nothing either way.
      const base = { Id: id, Subject: event?.Subject, scope, cancellationSent: notifies };
      let after: DeletableEvent | undefined;
      try {
        after = await client.get<DeletableEvent>(`${path}?$select=Id`);
      } catch (e) {
        if (errorStatusOf(e) === 404) return minifiedResult({ deleted: true, ...base });
        return minifiedResult({
          deleted: null,
          ...base,
          warning: `Outlook accepted the delete but re-reading the event failed (${messageOf(e)}), so it is unverified.`,
        });
      }
      return minifiedResult({
        deleted: false,
        ...base,
        warning: `Outlook accepted the delete but the event is still on the calendar${after?.Id ? ` (${after.Id})` : ''}.`,
      });
    },
  );

  server.registerTool(
    'outlook_reply',
    {
      description:
        'Reply, reply-all or forward a message, with `comment` as your new text above the quoted original. Outlook picks the recipients for reply (the sender, or its Reply-To) and reply-all (sender plus the original To and Cc, minus you); a forward needs `to`. `cc` and `bcc` ADD people on top of those: on a reply-all the thread\'s existing Cc is kept and yours is appended, never replaced. `format: "markdown"` sends the comment formatted (bold, lists, links, quotes) above the quote. `draftOnly: true` leaves the reply in Drafts and returns its id, sending nothing and asking no confirmation; otherwise it is sent at once, in this one call even with `cc`/`bcc`, a formatted comment or attachments (no separate draft edit or send needed). With `attachments`, even `draftOnly` asks first, because the files leave this machine.' +
        ' ' +
        CONFIRM_FLOW_SENTENCE +
        ' The preview shows the recipients, subject, comment and each attached file. ' +
        ATTACH_SENTENCE +
        ' ' +
        TIMEOUT_SENTENCE +
        ' ' +
        CONFIRM_INJECTION_RULE +
        ' ' +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: { readOnlyHint: false, destructiveHint: true, openWorldHint: true },
      _meta: workMeta('send', { aliases: ['reply', 'reply all', 'forward', 'reply and cc'] }),
      inputSchema: z.object({
        messageId: z.string().min(1).describe('Id of the message to answer or forward'),
        mode: z.enum(['reply', 'replyAll', 'forward']).describe('reply (sender only), replyAll, or forward'),
        comment: z.string().describe('Your text, placed above the quoted original'),
        format: writeFormatParam,
        table: tableParam,
        to: recipientList.describe('Forward recipients\' email addresses (forward only, required there)'),
        cc: recipientList.describe('Extra Cc addresses, added to the ones Outlook keeps (reply-all keeps the thread\'s Cc)'),
        bcc: recipientList.describe('Bcc addresses to add'),
        draftOnly: z
          .boolean()
          .optional()
          .describe('Save to Drafts instead of sending (default false)'),
        attachments: attachmentsParam,
        confirmToken: confirmTokenParam,
      }),
    },
    async ({ messageId, mode, comment, format, table, to, cc, bcc, draftOnly, attachments, confirmToken }, ctx) => {
      const commentFormat = resolveFormat(format, undefined);
      if (mode === 'forward' && !to?.length) {
        throw new McpToolError('A forward needs at least one recipient.', {
          hint: 'Pass `to` with the addresses to forward to.',
        });
      }
      if (mode !== 'forward' && to?.length) {
        throw new McpToolError('`to` applies only to a forward.', {
          hint: 'A reply goes where Outlook computes; add people with `cc`/`bcc`, use mode "forward" to send it somewhere else, or outlook_send_message.',
        });
      }
      const files = await prepareAttachments(attachments, attachOpts);
      if (files.length) {
        await requireScopes(
          client,
          draftOnly === true ? ['Mail.ReadWrite'] : ['Mail.ReadWrite', 'Mail.Send'],
          draftOnly === true ? 'attach files to a draft' : 'attach files and send them',
        );
      }
      const { send, draft, prefix } = REPLY_MODES[mode];
      const base = messagePath(messageId);
      const forwardTo = mode === 'forward' ? { ToRecipients: toRecipients(to) } : {};
      const extraCc = cc ?? [];
      const extraBcc = bcc ?? [];
      // The reply/replyall/forward send endpoints take only a comment, so
      // adding people means: draft it, add them to what Outlook filled in,
      // then send that draft.
      const adding = extraCc.length > 0 || extraBcc.length > 0;
      // The same goes for a formatted comment: the send endpoints insert the
      // comment as plain text, so it is written into a draft as HTML instead.
      // And for files, which can only be added to a draft.
      const viaDraft = adding || commentFormat !== 'text' || table !== undefined || files.length > 0;
      // Outlook's own entries are kept as they are (with their display
      // names); only addresses not already there are appended.
      const merged = (have: Address[] | undefined, extra: string[]) => {
        const seen = new Set(addresses(have).map((a) => a.toLowerCase()));
        const out: Address[] = [...(have ?? [])];
        for (const a of extra) {
          if (seen.has(a.toLowerCase())) continue;
          seen.add(a.toLowerCase());
          out.push({ EmailAddress: { Address: a } });
        }
        return out;
      };
      const addedRecipients = (created: DraftReply) => ({
        ...(extraCc.length ? { CcRecipients: merged(created.CcRecipients, extraCc) } : {}),
        ...(extraBcc.length ? { BccRecipients: merged(created.BccRecipients, extraBcc) } : {}),
      });

      /**
       * Create the reply draft and write the comment (and any added
       * recipients) into it. `ok: false` carries the result to return: the
       * draft may exist, and then its id is in it so a retry does not leave
       * a second one.
       */
      const buildDraft = async (
        sending: boolean,
      ): Promise<
        | { ok: true; created: DraftReply; after: DraftReply | undefined; attached: AttachedFile[] }
        | { ok: false; result: ReturnType<typeof minifiedResult> }
      > => {
        // The create is not idempotent: a retry after a lost answer leaves a
        // second draft, so an unconfirmed one says to look in Drafts first.
        const create = await writeOrUnknown(() => client.write<DraftReply>('POST', `${base}/${draft}`, {}), 'Drafts');
        if (!create.ok) return create;
        const created = create.value;
        if (!created?.Id) {
          throw new McpToolError('Outlook did not return the draft it created.', {
            hint: 'Check the Drafts folder before trying again.',
          });
        }
        try {
          const after = await client.write<DraftReply | undefined>('PATCH', messagePath(created.Id), {
            Body: bodyWithComment(created.Body, comment, commentFormat, table),
            ...forwardTo,
            ...addedRecipients(created),
          });
          if (files.length === 0) return { ok: true, created, after, attached: [] };
          const att = await attachAndVerify(client, created.Id, files);
          if (!att.ok) return { ok: false, result: keptDraft({ mode }, created.Id, created.WebLink, att.attached, att.warning, sending) };
          return { ok: true, created, after, attached: att.attached };
        } catch (e) {
          const what = `your comment${mode === 'forward' || adding ? ' and recipients' : ''}`;
          const reason = messageOf(e);
          // A rejected or missing credential is not about this draft: every
          // next call fails the same way, so it stays the tool error — with
          // the draft id in it, so a retry does not leave a second draft.
          if (isCredentialFailure(e)) {
            throw new McpToolError(
              `The reply draft was created (draftId ${created.Id}) but adding ${what} failed${sending ? ', so nothing was sent' : ''}: ${reason}`,
              {
                hint: `${e instanceof McpToolError && e.hint ? `${e.hint} ` : ''}Then edit draft ${created.Id} in Drafts, or delete it before trying again.`,
                cause: e,
                kind: errorKindOf(e),
                status: errorStatusOf(e),
              },
            );
          }
          // The draft exists either way; an error here would hide its id and
          // invite a retry that leaves a second one. A PATCH that was sent
          // but never answered may well have landed, so it is not "failed".
          const warning =
            e instanceof WriteOutcomeUnknownError
              ? `The draft was created, and ${what} may have been applied: Outlook did not confirm the edit (${e.timedOut ? 'it did not answer in time' : 'the connection dropped'}). Check the draft in Drafts before editing it again or trying again.`
              : `The draft was created but adding ${what} failed (${reason}). Edit it in Drafts, or delete it before trying again.`;
          return {
            ok: false,
            result: minifiedResult({
              drafted: true,
              ...(sending ? { sent: false } : {}),
              mode,
              draftId: created.Id,
              WebLink: created.WebLink,
              warning: sending ? `Not sent. ${warning}` : warning,
            }),
          };
        }
      };

      if (draftOnly === true) {
        // Nothing leaves the mailbox: the draft sits in Drafts until sent from
        // Outlook, so there is no one to protect with a confirmation — unless
        // files are attached, which do leave this machine.
        if (files.length) {
          const gate = await confirmWrite(ctx, {
            tool: 'outlook_reply',
            action: 'mail.reply_draft',
            message: 'Review and confirm these files before they are uploaded to a reply draft (nothing is sent):',
            summary: `Draft a ${mode} to message ${messageId}${attachmentSummary(files)}. Nothing is sent.`,
            account: undefined,
            target: messageId,
            request: {
              method: 'POST',
              path: `${base}/${draft}`,
              body: { Comment: comment, ...forwardTo, addCc: extraCc, addBcc: extraBcc, format: commentFormat, Attachments: attachmentBinding(files) },
            },
            preview: { attachments: attachmentPreview(files, `${mode} draft in Drafts`) },
            confirmToken,
          });
          if (gate) return gate;
        }
        const built = await buildDraft(false);
        if (!built.ok) return built.result;
        return minifiedResult({
          drafted: true,
          mode,
          draftId: built.created.Id,
          WebLink: built.created.WebLink,
          ...(files.length ? await filesResult(files, built.attached) : {}),
        });
      }

      // What Outlook will address the reply to, for the preview. The send
      // endpoint computes this itself; the read only shows it in advance.
      const orig = await client.get<ReplyOriginal>(base, {
        query: { $select: 'Subject,From,ReplyTo,ToRecipients,CcRecipients' },
      });
      const sender = orig?.ReplyTo?.length ? orig.ReplyTo : orig?.From ? [orig.From] : [];
      const added = toRecipients(extraCc);
      const recipients =
        mode === 'forward'
          ? { to: to ?? [], cc: addresses(added) }
          : mode === 'replyAll'
            ? { to: addresses(sender, orig?.ToRecipients), cc: addresses(orig?.CcRecipients, added) }
            : { to: addresses(sender), cc: addresses(added) };
      const bccList = addresses(toRecipients(extraBcc));
      const subject = `${prefix}${orig?.Subject ?? ''}`;
      const path = `${base}/${send}`;
      const payload = { Comment: comment, ...forwardTo };
      const everyone = [
        ...recipients.to,
        ...recipients.cc.map((c) => `cc ${c}`),
        ...bccList.map((b) => `bcc ${b}`),
      ];
      const who =
        everyone.length > MAX_RECIPIENTS
          ? `${everyone.slice(0, MAX_RECIPIENTS).join(', ')} and ${(everyone.length - MAX_RECIPIENTS).toLocaleString('en-US')} more`
          : everyone.join(', ');
      const gate = await confirmWrite(ctx, {
        tool: 'outlook_reply',
        action: `mail.${send}`,
        message: 'Review and confirm this email before it is sent:',
        summary:
          `${mode === 'forward' ? 'Forward' : mode === 'replyAll' ? 'Reply all' : 'Reply'} "${subject}"` +
          ` to ${who || '(no recipients)'}${mode === 'replyAll' ? ' (Outlook leaves out your own address)' : ''}` +
          `, with comment: "${comment}"${attachmentSummary(files)}`,
        // One signed-in mailbox per server process.
        account: undefined,
        target: messageId,
        // With added people or a formatted comment the writes are draft → edit
        // → send; the token is bound to the people added and the format, so a
        // preview without them cannot send with them.
        request: viaDraft
          ? {
              method: 'POST',
              path: `${base}/${draft}`,
              body: {
                ...payload,
                addCc: extraCc,
                addBcc: extraBcc,
                format: commentFormat,
                ...(files.length ? { Attachments: attachmentBinding(files) } : {}),
              },
            }
          : { method: 'POST', path, body: payload },
        ...(files.length ? { preview: { attachments: attachmentPreview(files, `${mode} "${subject}" to ${who || '(no recipients)'}`) } } : {}),
        confirmToken,
      });
      if (gate) return gate;

      if (!viaDraft) {
        const sent = await writeOrUnknown(() => client.write('POST', path, payload), 'Sent Items');
        if (!sent.ok) return sent.result;
        // Like sendmail, these return 202 with no body: nothing to re-read. The
        // subject is the original sender's text, so it goes back fenced.
        return mailboxUntrusted({
          sent: true,
          mode,
          subject,
          ...cappedRecipients('to', recipients.to),
          ...cappedRecipients('cc', recipients.cc),
        });
      }

      const built = await buildDraft(true);
      if (!built.ok) return built.result;
      const draftId = built.created.Id!;
      const final = built.after && typeof built.after === 'object' && built.after.Id ? built.after : undefined;
      if (final) {
        // Send only what was confirmed: if Outlook's copy of the draft lacks
        // someone who was added, stop with the draft left for review.
        const have = new Set(addresses(final.CcRecipients, final.BccRecipients).map((a) => a.toLowerCase()));
        const missing = [...extraCc, ...extraBcc].filter((a) => !have.has(a.toLowerCase()));
        if (missing.length) {
          return minifiedResult({
            drafted: true,
            sent: false,
            mode,
            draftId,
            WebLink: built.created.WebLink,
            warning: `Not sent: Outlook's draft does not include ${missing.join(', ')}. Check draft ${draftId} in Drafts, then send it with outlook_send_draft or delete it.`,
          });
        }
      }
      const sendPath = `${messagePath(draftId)}/send`;
      const sent = await writeOrUnknown(() => client.write('POST', sendPath), 'Sent Items');
      if (!sent.ok) return sent.result;
      const shownTo = final ? addresses(final.ToRecipients) : recipients.to;
      const shownCc = final ? addresses(final.CcRecipients) : recipients.cc;
      const shownBcc = final ? addresses(final.BccRecipients) : bccList;
      return mailboxUntrusted({
        sent: true,
        mode,
        subject,
        ...cappedRecipients('to', shownTo),
        ...cappedRecipients('cc', shownCc),
        ...(shownBcc.length ? cappedRecipients('bcc', shownBcc) : {}),
        ...(files.length ? { messageId: draftId, ...(await filesResult(files, built.attached)) } : {}),
      });
    },
  );
}

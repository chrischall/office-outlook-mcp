import { z } from 'zod';
import type { McpServer } from '@modelcontextprotocol/server';
import {
  CONFIRM_FLOW_SENTENCE,
  CONFIRM_INJECTION_RULE,
  confirmTokenParam,
  confirmWrite,
  currentCallSignal,
  errorStatusOf,
  McpToolError,
  minifiedResult,
  messageOf,
} from '@chrischall/mcp-utils';
import { isCredentialFailure, type OutlookClient } from '../client.js';
import { workMeta } from './_hints.js';
import { everyone, mailFields } from './_mailPreview.js';
import { readBack, unverified } from './rules.js';
import { messagePath, recipientList, TIMEOUT_SENTENCE, toRecipients, writeOrUnknown } from './writes.js';
import { tableParam } from './_table.js';
import { composeBody, htmlAliasParam, resolveFormat, writeFormatParam } from './_body.js';
import {
  attachAndVerify,
  attachmentBinding,
  attachmentPreview,
  attachmentsParam,
  listAttachments,
  prepareAttachments,
  releaseAll,
  requireScopes,
  type AttachedFile,
  type AttachmentOptions,
} from './_attach.js';

type Recipient = { EmailAddress?: { Address?: string } };
type Draft = {
  Id?: string;
  IsDraft?: boolean;
  Subject?: string;
  Body?: { ContentType?: string; Content?: string };
  ToRecipients?: Recipient[];
  CcRecipients?: Recipient[];
  BccRecipients?: Recipient[];
  WebLink?: string;
};

const DRAFT_SELECT = 'Id,IsDraft,Subject,Body,ToRecipients,CcRecipients,BccRecipients,WebLink';

/** The preview shows the body being replaced; past this it is cut, and says so. */
const PREVIEW_BODY_MAX = 2000;

const addresses = (list: Recipient[] | undefined) => (list ?? []).map((r) => r.EmailAddress?.Address ?? '');
const sameAddresses = (a: Recipient[] | undefined, b: Recipient[] | undefined) =>
  addresses(a).map((x) => x.toLowerCase()).sort().join('\n') === addresses(b).map((x) => x.toLowerCase()).sort().join('\n');

/** Outlook may store line breaks as CRLF; the words are what must match. */
const sameText = (a: string | undefined, b: string | undefined) =>
  (a ?? '').replace(/\r\n/g, '\n').trim() === (b ?? '').replace(/\r\n/g, '\n').trim();

function shown(d: Draft) {
  return {
    Id: d.Id,
    Subject: d.Subject,
    To: addresses(d.ToRecipients),
    Cc: addresses(d.CcRecipients),
    Bcc: addresses(d.BccRecipients),
    WebLink: d.WebLink,
  };
}

function currentBody(d: Draft): string {
  const content = d.Body?.Content ?? '';
  return content.length > PREVIEW_BODY_MAX ? `${content.slice(0, PREVIEW_BODY_MAX)}… (${content.length} characters in all)` : content;
}

/** Fields the PATCH set that the draft Outlook returned does not show. */
function unchanged(payload: Draft, after: Draft): string[] {
  const out: string[] = [];
  if (payload.Subject !== undefined && after.Subject !== payload.Subject) out.push('Subject');
  if (payload.Body) {
    // Outlook wraps an HTML body in its own <html><head>…, so only its type can be checked.
    const ok =
      payload.Body.ContentType === 'HTML'
        ? after.Body?.ContentType === 'HTML'
        : after.Body?.ContentType === 'Text' && sameText(after.Body?.Content, payload.Body.Content);
    if (!ok) out.push('Body');
  }
  if (payload.ToRecipients && !sameAddresses(after.ToRecipients, payload.ToRecipients)) out.push('To');
  if (payload.CcRecipients && !sameAddresses(after.CcRecipients, payload.CcRecipients)) out.push('Cc');
  if (payload.BccRecipients && !sameAddresses(after.BccRecipients, payload.BccRecipients)) out.push('Bcc');
  return out;
}

async function readDraft(client: OutlookClient, id: string): Promise<Draft> {
  let found: Draft;
  try {
    found = await client.get<Draft>(`${messagePath(id)}?$select=${DRAFT_SELECT}`);
  } catch (e) {
    const status = errorStatusOf(e);
    if (status !== 400 && status !== 404) throw e;
    throw new McpToolError(`No message matches "${id}".`, {
      hint: 'Pass a draft Id from outlook_create_draft, outlook_reply with draftOnly, or outlook_list_messages with folder "drafts".',
    });
  }
  if (found.IsDraft !== true) {
    throw new McpToolError(`"${found.Subject ?? id}" is not a draft, so it cannot be edited.`, {
      hint: 'Only unsent drafts can be changed. To send something different, create a new draft or use outlook_send_message.',
    });
  }
  return found;
}

/**
 * How long to watch for a sent draft to leave Drafts. Outlook answers the send
 * with 202 and delivers in the background: live 2026-11-10 the draft was still
 * readable as a draft straight after the 202 although the mail arrived.
 */
const SEND_CHECK_TRIES = 8;

export interface DraftToolOptions extends AttachmentOptions {
  /** Pause between checks that a sent draft has left Drafts (default 1500 ms). */
  sendCheckDelayMs?: number;
}

type Listed = Awaited<ReturnType<typeof listAttachments>>[number];

/**
 * The draft's attachments named in `wanted`, by attachment id or (without
 * regard to case) by name. A name that matches several is refused, naming
 * their ids; one that matches none is refused, listing what is there.
 */
function pickAttachments(current: Listed[], wanted: string[]): Listed[] {
  const out: Listed[] = [];
  const list = () => (current.length ? current.map((a) => `${a.Name} (${a.Id})`).join(', ') : '(none)');
  for (const w of wanted) {
    const byId = current.find((a) => a.Id === w);
    const hits = byId ? [byId] : current.filter((a) => (a.Name ?? '').toLowerCase() === w.toLowerCase());
    if (hits.length === 0) {
      throw new McpToolError(`No attachment "${w}" on this draft.`, { hint: `Its attachments are: ${list()}.` });
    }
    if (hits.length > 1) {
      throw new McpToolError(`"${w}" matches ${hits.length} attachments on this draft.`, {
        hint: `Pass the attachment id instead: ${hits.map((a) => a.Id).join(', ')}.`,
      });
    }
    if (!out.some((a) => a.Id === hits[0].Id)) out.push(hits[0]);
  }
  return out;
}

const attachmentView = (a: Listed) => ({ id: a.Id, name: a.Name, size: a.Size, type: a.ContentType });

export function registerDraftTools(server: McpServer, client: OutlookClient, opts: DraftToolOptions = {}): void {
  const delayMs = opts.sendCheckDelayMs ?? 1500;
  const attachOpts: AttachmentOptions = { ...(opts.env ? { env: opts.env } : {}), ...(opts.store !== undefined ? { store: opts.store } : {}) };
  server.registerTool(
    'outlook_update_draft',
    {
      description:
        'Edit an unsent draft: its subject, body, To, Cc or Bcc recipients, and its attachments. Only what you pass changes, and each field you pass replaces the current one: `body` replaces the WHOLE body (in a reply or forward draft that includes the quoted original), and `to: []` clears the To line. `format: "markdown"` writes the new body formatted. To add or drop a Cc without retyping the rest, use `addCc` / `removeCc` instead of `cc`: the existing Cc stays. `attachments` adds files (on the hosted connector, from outlook_upload_slots) and `removeAttachments` takes attachments off by id or name; the confirmation lists the draft\'s current attachments and each file to add or remove, and nothing is uploaded until it is confirmed. Nothing is sent; send it with outlook_send_draft. Messages that are not drafts are refused. The confirmation shows the draft as it is now, because the replaced text cannot be recovered. The result is checked against the draft Outlook returns. ' +
        TIMEOUT_SENTENCE +
        ' ' +
        CONFIRM_FLOW_SENTENCE,
      // Overwrites text that is not kept anywhere else, so it is destructive
      // even though it reaches nobody. Repeating the same edit changes nothing.
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: true },
      _meta: workMeta('change', { aliases: ['edit draft', 'change draft', 'rewrite draft'] }),
      inputSchema: z.object({
        id: z.string().min(1).describe('Draft Id (from outlook_create_draft, outlook_reply draftOnly, or outlook_list_messages folder "drafts")'),
        subject: z.string().optional().describe('New subject line'),
        body: z.string().optional().describe('New body; replaces the whole current body'),
        format: writeFormatParam.describe('How `body` is written: "text" (default), "markdown" (sent as formatted HTML) or "html". Only with `body`.'),
        html: htmlAliasParam.describe('Same as format "html" (older spelling). Only with `body`.'),
        table: tableParam.describe('A table rendered as a real HTML <table> with a <th> header row: {headers, rows, colspanRows?}. Goes after `body` (or alone), which makes the body HTML.'),
        to: recipientList.describe('New To recipients; replaces the list ([] clears it)'),
        cc: recipientList.describe('New Cc recipients; replaces the list ([] clears it)'),
        bcc: recipientList.describe('New Bcc recipients; replaces the list ([] clears it)'),
        addCc: recipientList.describe('Cc addresses to add, keeping the current Cc (not with `cc`)'),
        removeCc: recipientList.describe('Cc addresses to take off, keeping the rest (not with `cc`)'),
        attachments: attachmentsParam,
        removeAttachments: z
          .array(z.string().min(1))
          .max(50)
          .optional()
          .describe('Attachments to take off the draft, each by attachment id (from outlook_list_attachments) or by file name'),
        confirmToken: confirmTokenParam,
      }),
    },
    async ({ id, subject, body, format, html, table, to, cc, bcc, addCc, removeCc, attachments, removeAttachments, confirmToken }, ctx) => {
      if ((html !== undefined || format !== undefined) && body === undefined) {
        throw new McpToolError(`\`${format !== undefined ? 'format' : 'html'}\` only applies together with \`body\`.`, {
          hint: 'Pass the new `body` as well.',
        });
      }
      const bodyFormat = resolveFormat(format, html);
      const editsCc = Boolean(addCc?.length || removeCc?.length);
      if (cc !== undefined && editsCc) {
        throw new McpToolError('Pass either `cc` (the whole new list) or `addCc` / `removeCc` (changes to it), not both.', {
          hint: 'Use addCc / removeCc to keep the current Cc, or cc alone to replace it.',
        });
      }
      const payload: Draft = {
        ...(subject !== undefined ? { Subject: subject } : {}),
        ...(body !== undefined || table !== undefined ? { Body: composeBody(body ?? '', bodyFormat, table) } : {}),
        ...(to !== undefined ? { ToRecipients: toRecipients(to) } : {}),
        ...(cc !== undefined ? { CcRecipients: toRecipients(cc) } : {}),
        ...(bcc !== undefined ? { BccRecipients: toRecipients(bcc) } : {}),
      };
      const files = await prepareAttachments(attachments, attachOpts);
      const removing = removeAttachments ?? [];
      if (Object.keys(payload).length === 0 && !editsCc && files.length === 0 && removing.length === 0) {
        throw new McpToolError('Nothing to change on this draft.', {
          hint: 'Pass at least one of subject, body, to, cc, addCc, removeCc, bcc, attachments or removeAttachments.',
        });
      }
      const current = await readDraft(client, id);
      const touchesFiles = files.length > 0 || removing.length > 0;
      const existing = touchesFiles ? await listAttachments(client, id) : [];
      const dropping = pickAttachments(existing, removing);
      if (files.length) await requireScopes(client, ['Mail.ReadWrite'], 'attach files to a draft');
      let ccChange = '';
      if (editsCc) {
        const now = addresses(current.CcRecipients).filter(Boolean);
        const lower = (xs: string[]) => new Set(xs.map((x) => x.toLowerCase()));
        const absent = (removeCc ?? []).filter((r) => !lower(now).has(r.toLowerCase()));
        if (absent.length) {
          throw new McpToolError(`Not on this draft's Cc line: ${absent.join(', ')}.`, {
            hint: `The current Cc is: ${now.length ? now.join(', ') : '(empty)'}.`,
          });
        }
        const dropped = lower(removeCc ?? []);
        // Entries already on the draft are kept as Outlook has them (display names included).
        const kept = (current.CcRecipients ?? []).filter((r) => !dropped.has((r.EmailAddress?.Address ?? '').toLowerCase()));
        const keptSet = lower(addresses(kept));
        const fresh: string[] = [];
        for (const a of addCc ?? []) {
          if (dropped.has(a.toLowerCase()) || keptSet.has(a.toLowerCase())) continue;
          keptSet.add(a.toLowerCase());
          fresh.push(a);
        }
        payload.CcRecipients = [...kept, ...toRecipients(fresh)];
        const next = addresses(payload.CcRecipients);
        ccChange = [
          addCc?.length ? `adding ${addCc.join(', ')}` : '',
          removeCc?.length ? `removing ${removeCc.join(', ')}` : '',
        ]
          .filter(Boolean)
          .join(' and ');
        ccChange = `Cc list (${ccChange}; it becomes: ${next.length ? next.join(', ') : '(empty)'})`;
      }
      const fields = [
        ...(subject !== undefined ? ['subject'] : []),
        ...(body !== undefined ? ['whole body'] : []),
        ...(to !== undefined ? ['To list'] : []),
        ...(cc !== undefined ? ['Cc list'] : []),
        ...(ccChange ? [ccChange] : []),
        ...(bcc !== undefined ? ['Bcc list'] : []),
      ];
      const fileChanges = [
        ...(dropping.length ? [`remove attachment${dropping.length === 1 ? '' : 's'} ${dropping.map((a) => a.Name).join(', ')}`] : []),
        ...(files.length ? [`add ${files.length} attachment${files.length === 1 ? '' : 's'} (${files.map((f) => f.name).join(', ')})`] : []),
      ];
      const what = [...(fields.length ? [`replace its ${fields.join(', ')}`] : []), ...fileChanges].join('; ');
      const path = messagePath(id);
      const gate = await confirmWrite(ctx, {
        tool: 'outlook_update_draft',
        action: 'mail.draft_update',
        message: `Review and confirm this draft edit. It will ${what}; the current draft is shown below. Nothing is sent.`,
        summary: `Edit draft "${current.Subject ?? id}": ${what}. Nothing is sent.`,
        account: undefined,
        target: id,
        request: {
          method: 'PATCH',
          path,
          body: touchesFiles
            ? { ...payload, addAttachments: attachmentBinding(files), removeAttachmentIds: dropping.map((a) => a.Id) }
            : payload,
        },
        confirmToken,
        preview: {
          current: { ...shown(current), Body: currentBody(current), ...(touchesFiles ? { Attachments: existing.map(attachmentView) } : {}) },
          ...(files.length ? { addAttachments: attachmentPreview(files, `draft "${current.Subject ?? id}"`) } : {}),
          ...(dropping.length ? { removeAttachments: dropping.map(attachmentView) } : {}),
        },
      });
      if (gate) return gate;

      // Only attachments change: no PATCH, the draft as read is what stays.
      if (Object.keys(payload).length === 0) {
        return minifiedResult({ ...shown(current), ...(await changeAttachments(id, dropping, files)) });
      }

      const write = await writeOrUnknown(() => client.write<Draft | undefined>('PATCH', path, payload), 'Drafts');
      if (!write.ok) return write.result;
      // Outlook answers the PATCH with the updated draft; re-read only when it did not.
      const echoed = write.value;
      let after: Draft;
      if (echoed && typeof echoed === 'object' && echoed.Id) {
        after = echoed;
      } else {
        const read = await readBack(() => client.get<Draft>(`${path}?$select=${DRAFT_SELECT}`));
        if (!read.ok) return minifiedResult({ updated: true, Id: id, ...unverified('the draft in Drafts') });
        after = read.value;
      }
      const stale = unchanged(payload, after);
      const fileResult = touchesFiles ? await changeAttachments(id, dropping, files) : undefined;
      const warnings = [
        ...(stale.length ? [`Outlook accepted the edit but these did not change: ${stale.join(', ')}.`] : []),
        ...(fileResult?.warning ? [fileResult.warning] : []),
      ];
      return minifiedResult({
        ...shown(after),
        ...fileResult,
        updated: stale.length === 0 && (fileResult?.updated ?? true),
        ...(warnings.length ? { warning: warnings.join(' ') } : {}),
      });
    },
  );

  /**
   * Take attachments off draft `id`, then add files to it, stopping at the
   * first failure. The draft is never sent here.
   */
  async function changeAttachments(
    id: string,
    dropping: Listed[],
    files: Awaited<ReturnType<typeof prepareAttachments>>,
  ): Promise<{
    updated: boolean;
    attachmentsRemoved?: ReturnType<typeof attachmentView>[];
    attachmentsAdded?: AttachedFile[];
    uploadsDeleted?: Awaited<ReturnType<typeof releaseAll>>;
    warning?: string;
  }> {
    const removed: ReturnType<typeof attachmentView>[] = [];
    for (const a of dropping) {
      try {
        await client.write('DELETE', `${messagePath(id)}/attachments/${encodeURIComponent(a.Id ?? '')}`);
        removed.push(attachmentView(a));
      } catch (e) {
        return {
          updated: false,
          ...(removed.length ? { attachmentsRemoved: removed } : {}),
          warning: `Removing ${a.Name} failed (${messageOf(e)}); no files were added. Check the draft before trying again.`,
        };
      }
    }
    if (files.length === 0) return { updated: true, attachmentsRemoved: removed };
    const att = await attachAndVerify(client, id, files);
    if (!att.ok) {
      return {
        updated: false,
        ...(removed.length ? { attachmentsRemoved: removed } : {}),
        attachmentsAdded: att.attached,
        warning: `${att.warning} Check the draft's attachments with outlook_list_attachments before trying again.`,
      };
    }
    const uploads = await releaseAll(files);
    return {
      updated: true,
      ...(removed.length ? { attachmentsRemoved: removed } : {}),
      attachmentsAdded: att.attached,
      ...(uploads ? { uploadsDeleted: uploads } : {}),
    };
  }

  server.registerTool(
    'outlook_send_draft',
    {
      description:
        'Send an existing draft as it stands: its subject, body, recipients and attachments go out unchanged (the confirmation lists the attachments on it). To change it first, use outlook_update_draft. Refuses a message that is not a draft, or a draft with no recipients. The confirmation shows exactly what will be sent and to whom. Once sent, Outlook files the copy in Sent Items under a new id. Outlook finishes a send in the background, so the result waits a few seconds for the draft to leave Drafts; if it has not, the result says to check Sent Items, never to resend. ' +
        TIMEOUT_SENTENCE +
        ' ' +
        CONFIRM_FLOW_SENTENCE +
        ' ' +
        CONFIRM_INJECTION_RULE,
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: true },
      _meta: workMeta('send', { aliases: ['send draft', 'send the draft'] }),
      inputSchema: z.object({
        id: z.string().min(1).describe('Draft Id (from outlook_create_draft, outlook_reply draftOnly, or outlook_list_messages folder "drafts")'),
        confirmToken: confirmTokenParam,
      }),
    },
    async ({ id, confirmToken }, ctx) => {
      const current = await readDraft(client, id);
      const view = shown(current);
      const recipients = [...view.To, ...view.Cc, ...view.Bcc];
      const people = { to: view.To, cc: view.Cc, bcc: view.Bcc };
      if (recipients.length === 0) {
        throw new McpToolError(`Draft "${current.Subject ?? id}" has no recipients, so there is no one to send it to.`, {
          hint: 'Add To, Cc or Bcc recipients with outlook_update_draft, then send it.',
        });
      }
      const path = `${messagePath(id)}/send`;
      // The files that go out with it, so the confirmation shows them too.
      // A listing that fails must not read as "no attachments": the send still
      // carries whatever files the draft holds, so the confirmation says it
      // could not list them. A credential failure or an abort still stops here.
      let files: { name?: string; size?: number; type?: string }[] = [];
      let unlisted: { unlisted: true; error: string; note: string } | undefined;
      try {
        files = (await listAttachments(client, id)).map((a) => ({ name: a.Name, size: a.Size, type: a.ContentType }));
      } catch (err) {
        if (isCredentialFailure(err) || currentCallSignal()?.aborted) throw err;
        unlisted = {
          unlisted: true,
          error: messageOf(err),
          note: 'Could not list the attachments on this draft; any files it holds will still be sent with it.',
        };
      }
      const gate = await confirmWrite(ctx, {
        tool: 'outlook_send_draft',
        action: 'mail.send_draft',
        message: 'Review and confirm this email before it is sent:',
        summary:
          `Send draft to ${everyone(people)}: "${current.Subject ?? ''}"` +
          (unlisted ? ' (could not list its attachments; any it has will be sent)' : ''),
        preview: mailFields(people, current.Subject ?? ''),
        account: undefined,
        target: id,
        request: { method: 'POST', path },
        // The send carries no body: what goes out is the stored draft, so that is what is shown and bound.
        willSend: {
          Subject: current.Subject,
          To: view.To,
          Cc: view.Cc,
          Bcc: view.Bcc,
          Body: currentBody(current),
          ...(unlisted ? { Attachments: unlisted } : files.length ? { Attachments: files } : {}),
        },
        confirmToken,
      });
      if (gate) return gate;

      const write = await writeOrUnknown(() => client.write('POST', path), 'Sent Items');
      if (!write.ok) return write.result;
      const summary = { subject: current.Subject, recipients };
      // Sending moves the draft out of Drafts, so its old id stops resolving,
      // but only once Outlook has finished: watch for that for a few seconds.
      // Outlook accepted the send, so nothing here ever reports "not sent": a
      // resend on that word would mail everyone twice.
      for (let attempt = 1; attempt <= SEND_CHECK_TRIES; attempt++) {
        const read = await readBack(() => client.get<Draft>(`${messagePath(id)}?$select=Id,IsDraft`));
        if (!read.ok && errorStatusOf(read.error) === 404) return minifiedResult({ sent: true, ...summary });
        if (!read.ok) return minifiedResult({ sent: true, ...summary, ...unverified('Sent Items') });
        if (read.value.IsDraft !== true) return minifiedResult({ sent: true, ...summary });
        if (attempt < SEND_CHECK_TRIES) await new Promise((r) => setTimeout(r, delayMs));
      }
      return minifiedResult({
        sent: true,
        verified: false,
        ...summary,
        warning: `Outlook accepted the send, but the draft had not left Drafts after ${Math.round((delayMs * (SEND_CHECK_TRIES - 1)) / 1000)} s; Outlook is probably still delivering it. Check Sent Items before doing anything else, and do not send it again unless it is missing there.`,
      });
    },
  );
}

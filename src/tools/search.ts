/**
 * `outlook_search_messages` — find mail by sender, recipient, subject, text
 * and date.
 *
 * The API is Outlook REST v2.0 (not Graph), which has two ways to narrow a
 * message listing that cannot be used together:
 *
 * - `$filter`: exact, ordered, unlimited, but only over From (a whole
 *   address), ReceivedDateTime, HasAttachments and IsRead. It has no
 *   `contains`.
 * - `$search`: text, recipients, subject and partial senders, but it refuses
 *   `$filter` and `$orderby`, always answers by date, and stops after a fixed
 *   number of results (documented as 250).
 *
 * So a call whose conditions all fit `$filter` uses it, and any other uses
 * `$search`. There the dates go into the query a day wide on each side (how
 * Outlook reads a day's boundary in a search is not documented) and are then
 * applied exactly, here, to each hit's own ReceivedDateTime.
 */
import { z } from 'zod';
import type { McpServer } from '@modelcontextprotocol/server';
import {
  errorStatusOf,
  McpToolError,
  messageOf,
  resolveUserTimeZone,
  shiftIsoDate,
  throwIfCancelled,
  toIsoDateUtc,
  zonedWallTimeToInstant,
} from '@chrischall/mcp-utils';
import type { OutlookClient, QueryParams } from '../client.js';
import type { OutlookMessage } from '../view.js';
import { odataString } from './bulk.js';
import { resolveFolder } from './_folderpath.js';
import { workMeta } from './_hints.js';
import { OPERATORS, parseKql, restriction, searchParam } from './_kql.js';
import { nextLinkParam, parseTime, utcLiteral } from './_paging.js';
import { mailboxUntrusted, UNTRUSTED_DESCRIPTION_SUFFIX } from './_untrusted.js';

const DEFAULT_LIMIT = 25;
const MAX_LIMIT = 100;
/** Pages read in one call while none has held a hit inside the window. */
const MAX_EMPTY_PAGES = 10;
/** Pages of {@link MAX_LIMIT} a relevance sort reads: twice the documented 250-result cap. */
const RANK_PAGES = 5;
const SELECT = 'Id,Subject,From,Sender,ReceivedDateTime,IsRead,HasAttachments,BodyPreview,WebLink';
/** Outlook rejects a $filter that does not lead with the $orderby property. */
const EPOCH = '1970-01-01T00:00:00Z';

type Page = { value?: OutlookMessage[]; '@odata.nextLink'?: string };

/** What each hit is held to here, whatever Outlook's search made of it. */
interface Check {
  /** Inclusive. */
  since?: number;
  /** Exclusive. */
  until?: number;
  hasAttachments?: boolean;
}

const DAY = /^\d{4}-\d{2}-\d{2}$/;

/** `since` / `until` as an instant. A bare day, or a time with no zone, is read in `zone`. */
function instant(name: 'since' | 'until', raw: string | undefined, zone: string): number | undefined {
  if (raw === undefined) return undefined;
  const asUtc = parseTime(raw);
  if (asUtc === undefined) {
    throw new McpToolError(`\`${name}\` is not a valid ISO 8601 date or time: ${raw}`, {
      hint: 'Pass a day ("2026-10-31", the whole day included) or a time ("2026-10-31T09:00:00Z").',
    });
  }
  if (/T.*(Z|[+-]\d{2}:?\d{2})$/i.test(raw)) return asUtc;
  const wall = DAY.test(raw) ? `${name === 'until' ? shiftIsoDate(raw, 1) : raw}T00:00:00` : raw;
  return zonedWallTimeToInstant(wall, zone).getTime();
}

function passes(m: OutlookMessage, c: Check): boolean {
  if (c.hasAttachments !== undefined && m.HasAttachments !== undefined && m.HasAttachments !== c.hasAttachments) return false;
  const at = Date.parse(m.ReceivedDateTime ?? '');
  // An undated row is kept: dropping it would hide a hit Outlook returned.
  return Number.isNaN(at) || ((c.since === undefined || at >= c.since) && (c.until === undefined || at < c.until));
}

/** The checks travel on `nextLink` as its fragment, which is never sent to Outlook. */
function withCheck(link: string, c: Check): string {
  const p = new URLSearchParams();
  for (const [k, v] of Object.entries(c)) if (v !== undefined) p.set(k, String(v));
  const fragment = p.toString();
  return fragment ? `${link}#${fragment}` : link;
}

function readCheck(nextLink: string): { url: string; check: Check } {
  const at = nextLink.indexOf('#');
  if (at < 0) return { url: nextLink, check: {} };
  const p = new URLSearchParams(nextLink.slice(at + 1));
  const check: Check = {};
  for (const [k, v] of p) {
    if ((k === 'since' || k === 'until') && /^-?\d+$/.test(v)) check[k] = Number(v);
    else if (k === 'hasAttachments' && /^(true|false)$/.test(v)) check.hasAttachments = v === 'true';
    else throw new McpToolError('This `nextLink` was changed since a search returned it.', { hint: 'Pass it unchanged, or run the search again.' });
  }
  return { url: nextLink.slice(0, at), check };
}

function hit(m: OutlookMessage): Record<string, unknown> {
  const who = (m.From ?? m.Sender)?.EmailAddress;
  return {
    id: m.Id,
    time: m.ReceivedDateTime,
    sender: who?.Name || who?.Address || '',
    senderEmail: who?.Address,
    subject: m.Subject,
    preview: m.BodyPreview?.trim() || undefined,
    webUrl: m.WebLink,
    hasAttachments: m.HasAttachments,
    isRead: m.IsRead,
  };
}

const receivedMs = (m: OutlookMessage): number => Date.parse(m.ReceivedDateTime ?? '') || 0;
const newestFirst = (a: OutlookMessage, b: OutlookMessage): number => receivedMs(b) - receivedMs(a);

/** How well a hit's visible text matches: subject 3, sender 2, preview 1, for each term. */
function score(m: OutlookMessage, terms: string[]): number {
  const who = (m.From ?? m.Sender)?.EmailAddress;
  const fields: [number, string][] = [
    [3, m.Subject ?? ''],
    [2, `${who?.Name ?? ''} ${who?.Address ?? ''}`],
    [1, m.BodyPreview ?? ''],
  ];
  return terms.reduce((sum, t) => sum + fields.reduce((s, [weight, text]) => s + (text.toLowerCase().includes(t) ? weight : 0), 0), 0);
}

/** The address in "ann@x.com" or "Ann <ann@x.com>" (how the other mail tools print a sender). */
function wholeAddress(from: string): string | undefined {
  return /^(?:.*<)?([^\s@"<>()]+@[^\s@"<>()]+\.[^\s@"<>()]+)>?$/.exec(from.trim())?.[1];
}

const DESCRIPTION =
  'Search mail by sender, recipient, subject, text, date or attachments, across the whole mailbox or one `folder`. Each hit has id, time, sender, senderEmail, subject, preview and webUrl; read one with outlook_get_message. ' +
  `The named arguments are ANDed with \`query\`, which takes words, "quoted phrases", AND / OR / NOT, parentheses and these operators, with no space after the colon: ${OPERATORS}. An unknown operator or argument is an error, never ignored. ` +
  '`since` and `until` are exact, and a bare `until` day is included whole; prefer them to received: in `query`, whose day boundaries Outlook decides. ' +
  'Limits of the Outlook API: its text search ($search) cannot be combined with $filter, so `unreadOnly` is refused together with `query`, `to`, `subject` or a `from` that is not a whole address; with only `since`, `until`, `hasAttachments`, `unreadOnly` and a whole `from` address, the search runs as an exact $filter instead. A text search returns at most about 250 messages (the newest), so narrow a broad one by date. ' +
  '`sort: "relevance"` is ranked by this server (Outlook orders a search only by date). ' +
  'More results: pass `nextLink` back on its own. ' +
  UNTRUSTED_DESCRIPTION_SUFFIX;

export function registerSearchTools(server: McpServer, client: OutlookClient): void {
  /** One page, with a refused query reported as such. */
  async function read(fetch: () => Promise<Page>, ran: string): Promise<Page> {
    throwIfCancelled();
    try {
      return await fetch();
    } catch (e) {
      if (errorStatusOf(e) !== 400) throw e;
      throw new McpToolError(`Outlook could not run this search (400): ${messageOf(e)}`, {
        hint: `It was sent as ${ran}. Simplify \`query\`, or use the from, to, subject, since and until arguments.`,
        status: 400,
        cause: e,
      });
    }
  }

  /** Read on until a page holds a hit, so `limit` never has to cut one page short and lose rows. */
  async function newest(first: () => Promise<Page>, check: Check, ran: string): Promise<Record<string, unknown>> {
    let page = await read(first, ran);
    for (let n = 1; ; n++) {
      const rows = (page?.value ?? []).filter((m) => passes(m, check)).sort(newestFirst);
      const next = page?.['@odata.nextLink'];
      if (rows.length > 0 || !next || n >= MAX_EMPTY_PAGES) {
        return {
          count: rows.length,
          hits: rows.map(hit),
          ...(next ? { nextLink: withCheck(next, check) } : {}),
          ...(next && rows.length === 0
            ? { unfinished: `No hit in the first ${n} pages, but the search is not finished: pass nextLink to go on.` }
            : {}),
        };
      }
      page = await read(() => client.getAbsolute<Page>(next), ran);
    }
  }

  async function ranked(first: () => Promise<Page>, check: Check, ran: string, terms: string[], limit: number): Promise<Record<string, unknown>> {
    let page = await read(first, ran);
    const rows = [...(page?.value ?? [])];
    let next = page?.['@odata.nextLink'];
    for (let n = 1; next && n < RANK_PAGES; n++) {
      const link = next;
      page = await read(() => client.getAbsolute<Page>(link), ran);
      rows.push(...(page?.value ?? []));
      next = page?.['@odata.nextLink'];
    }
    const matched = rows
      .filter((m) => passes(m, check))
      .map((m) => ({ m, s: score(m, terms) }))
      .sort((a, b) => b.s - a.s || newestFirst(a.m, b.m));
    const hits = matched.slice(0, limit).map(({ m }) => hit(m));
    const hints = [
      ...(matched.length > hits.length ? [`Only the best ${hits.length} of ${matched.length} are returned: raise limit (max ${MAX_LIMIT}) or narrow the search.`] : []),
      ...(next ? ['Outlook had more results than were read and ranked: narrow the search by date.'] : []),
    ];
    return {
      count: hits.length,
      hits,
      ranked: {
        by: 'this server: search words found in the subject, then sender, then preview; ties newest first',
        read: rows.length,
        matched: matched.length,
        complete: !next,
        ...(hints.length ? { hint: hints.join(' ') } : {}),
      },
    };
  }

  server.registerTool(
    'outlook_search_messages',
    {
      description: DESCRIPTION,
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('lookup', { aliases: ['search mail', 'find an email', 'search inbox'] }),
      inputSchema: z.object({
        query: z
          .string()
          .min(1)
          .max(1000)
          .optional()
          .describe('Words to find in the sender, subject or body, and/or operators, e.g. `budget from:ann received>=2026-10-01`. Put text containing a colon or = in double quotes (links and times like 10:30 are recognised)'),
        folder: z.string().min(1).optional().describe('Folder id, well-known name or path like "Inbox/Dev", not including its subfolders. Omit to search the whole mailbox'),
        from: z.string().min(1).optional().describe('Sender: an email address, or a name or part of one'),
        to: z.string().min(1).optional().describe('A To recipient: an email address or name'),
        subject: z.string().min(1).optional().describe('Words in the subject, next to each other in this order'),
        since: z.string().min(1).optional().describe("Received at or after: a day (YYYY-MM-DD) or an ISO 8601 time. With no zone it is in the user's zone (MCP_USER_TZ, else the host's); the zone used is in the result"),
        until: z.string().min(1).optional().describe('Received up to: a day (YYYY-MM-DD), the whole day included, or before an ISO 8601 time. Zone as for `since`'),
        hasAttachments: z.boolean().optional().describe('true: only mail with attachments; false: only mail without (inline images do not count)'),
        unreadOnly: z.boolean().optional().describe('Only unread mail. Not with `query`, `to`, `subject` or a partial `from` (see above)'),
        sort: z
          .enum(['newest', 'relevance'])
          .optional()
          .describe('"newest" (default), or "relevance": reads up to 500 results, ranks them by where the words of `query` and `subject` appear, and returns the best `limit` with no nextLink'),
        limit: z.number().int().min(1).max(MAX_LIMIT).optional().describe(`Max hits (default ${DEFAULT_LIMIT}, max ${MAX_LIMIT}). A page can hold fewer and still have a nextLink`),
        nextLink: nextLinkParam.describe('The next page of a previous search: its `nextLink`, unchanged and with no other argument (it carries them all)'),
      }),
    },
    async (args) => {
      const { query, folder, from, to, subject, since, until, hasAttachments, unreadOnly, sort, nextLink } = args;
      if (nextLink !== undefined) {
        const extra = Object.entries(args).filter(([k, v]) => k !== 'nextLink' && v !== undefined).map(([k]) => `\`${k}\``);
        if (extra.length) {
          throw new McpToolError(`\`nextLink\` cannot be combined with ${extra.join(', ')}.`, {
            hint: 'It already carries the whole search: pass it alone, or drop it to start a new search.',
          });
        }
        const { url, check } = readCheck(nextLink);
        return mailboxUntrusted(await newest(() => client.getAbsolute<Page>(url), check, 'the nextLink'));
      }

      if ([query, from, to, subject, since, until, hasAttachments].every((v) => v === undefined) && unreadOnly !== true) {
        throw new McpToolError('Nothing to search for.', {
          hint: 'Pass query, from, to, subject, since, until, hasAttachments or unreadOnly. To list a folder, use outlook_list_messages.',
        });
      }

      const zone = resolveUserTimeZone() ?? Intl.DateTimeFormat().resolvedOptions().timeZone;
      const check: Check = { since: instant('since', since, zone), until: instant('until', until, zone), hasAttachments };
      if (check.since !== undefined && check.until !== undefined && check.until <= check.since) {
        throw new McpToolError('`until` is before `since`.', { hint: 'For one day, give the same date twice.' });
      }

      const parsed = query === undefined ? undefined : parseKql(query);
      const address = from === undefined ? undefined : wholeAddress(from);
      const needSearch = Object.entries({ query, to, subject, from: address === undefined ? from : undefined })
        .filter(([, v]) => v !== undefined)
        .map(([k]) => `\`${k}\``);
      const limit = args.limit ?? DEFAULT_LIMIT;
      const params: QueryParams = { $top: sort === 'relevance' ? MAX_LIMIT : limit, $select: SELECT };
      const terms = [...(parsed?.terms ?? []), ...(subject === undefined ? [] : [subject.replace(/["\s]+/g, ' ').trim().toLowerCase()])];
      if (sort === 'relevance' && terms.length === 0) {
        throw new McpToolError('`sort: "relevance"` needs words to rank by.', { hint: 'Put words in `query` or `subject`, or leave `sort` out for newest first.' });
      }

      let ran: string;
      if (needSearch.length > 0) {
        if (unreadOnly === true) {
          throw new McpToolError(`\`unreadOnly\` cannot be combined with ${needSearch.join(', ')}.`, {
            hint:
              'Those need Outlook\'s $search, which rejects the $filter that `unreadOnly` needs. Drop `unreadOnly` and read `isRead` on each hit, or narrow with only since, until, hasAttachments and a whole `from` address.',
          });
        }
        ran = [
          ...(parsed ? [parsed.kql] : []),
          ...(from === undefined ? [] : [restriction('from', address ?? from)]),
          ...(to === undefined ? [] : [restriction('to', wholeAddress(to) ?? to)]),
          ...(subject === undefined ? [] : [restriction('subject', subject)]),
          ...(hasAttachments === undefined ? [] : [`hasattachment:${hasAttachments}`]),
          ...(check.since === undefined ? [] : [`received>=${shiftIsoDate(toIsoDateUtc(new Date(check.since)), -1)}`]),
          ...(check.until === undefined ? [] : [`received<=${shiftIsoDate(toIsoDateUtc(new Date(check.until)), 1)}`]),
        ]
          .map((part, i, all) => (i === 0 && parsed && !parsed.single && all.length > 1 ? `(${part})` : part))
          .join(' AND ');
        params.$search = searchParam(ran);
      } else {
        ran = [
          ...(check.since === undefined ? [] : [`ReceivedDateTime ge ${utcLiteral(check.since)}`]),
          ...(check.until === undefined ? [] : [`ReceivedDateTime lt ${utcLiteral(check.until)}`]),
          ...(check.since === undefined && check.until === undefined ? [`ReceivedDateTime ge ${EPOCH}`] : []),
          ...(address === undefined ? [] : [`From/EmailAddress/Address eq ${odataString(address)}`]),
          ...(hasAttachments === undefined ? [] : [`HasAttachments eq ${hasAttachments}`]),
          ...(unreadOnly === true ? ['IsRead eq false'] : []),
        ].join(' and ');
        params.$filter = ran;
        params.$orderby = 'ReceivedDateTime desc';
      }

      const path = folder === undefined ? '/me/messages' : `/me/mailfolders/${encodeURIComponent(await resolveFolder(client, folder))}/messages`;
      const first = () => client.get<Page>(path, { query: params });
      const found = sort === 'relevance' ? await ranked(first, check, ran, terms, limit) : await newest(first, check, ran);
      return mailboxUntrusted({
        ...found,
        searched: {
          [needSearch.length > 0 ? '$search' : '$filter']: ran,
          ...(check.since === undefined ? {} : { since: utcLiteral(check.since) }),
          ...(check.until === undefined ? {} : { until: utcLiteral(check.until) }),
          ...(check.since === undefined && check.until === undefined ? {} : { timeZone: zone }),
        },
      });
    },
  );
}

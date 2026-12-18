import { z } from 'zod';
import type { McpServer } from '@modelcontextprotocol/server';
import {
  briefDate,
  briefLine,
  briefResult,
  briefViewParam,
  briefWindowParams,
  inBriefWindow,
  McpToolError,
  minifiedResult,
  NO_DATE,
  resolveView,
  viewParam,
} from '@chrischall/mcp-utils';
import type { OutlookClient } from '../client.js';
import { BRIEF_UNTITLED, spaced, workMeta } from './_hints.js';
import { MAILBOX_WRITERS } from './_untrusted.js';
import { stripOData, VIEWS } from '../view.js';
import { fetchPage, nextLinkParam, plainCollection } from './_paging.js';

type Page = { value?: Record<string, unknown>[]; '@odata.nextLink'?: string };

function collection(data: Page, raw: boolean): Record<string, unknown> {
  if (raw) return data as Record<string, unknown>;
  return plainCollection(data);
}

/** A task's due day as its brief line prints it, so a range can never disagree with the line. */
function taskDue(t: Record<string, unknown>): string {
  return briefDate((t.DueDateTime as { DateTime?: string } | undefined)?.DateTime);
}

/** One task as a brief line: subject — due — status. */
function briefTask(t: Record<string, unknown>): string {
  const status = typeof t.Status === 'string' && t.Status ? spaced(t.Status) : 'no status';
  return briefLine(
    { title: typeof t.Subject === 'string' ? t.Subject : undefined, date: taskDue(t), status },
    { untitled: BRIEF_UNTITLED },
  );
}

const TASKS_PATH = '/me/tasks';
const TASK_SELECT = 'Id,Subject,Status,Importance,DueDateTime,CompletedDateTime';
const DEFAULT_TASK_LIMIT = 50;
/** Page size and page cap of a ranged read: 5,000 tasks before it answers "there is more". */
const RANGE_PAGE_SIZE = 200;
const RANGE_MAX_PAGES = 25;

interface RangedTasks {
  /** Due in the range, soonest first, at most `limit`. */
  tasks: Record<string, unknown>[];
  /** How many matched in the pages read. */
  matched: number;
  /** Open tasks the range leaves out, counted so they are never dropped silently. */
  openBeforeStart: number;
  openUndated: number;
  /** Set when the page cap stopped the read. */
  nextLink?: string;
}

/**
 * Tasks due in an inclusive day range. Every page is read and filtered here:
 * a due-date `$filter` on `/me/tasks` is not verified (docs/OUTLOOK-API.md).
 */
async function tasksInRange(
  client: OutlookClient,
  { start, end, limit, nextLink }: { start?: string; end?: string; limit: number; nextLink?: string },
): Promise<RangedTasks> {
  if (start !== undefined && end !== undefined && end < start) {
    throw new McpToolError('`end` is before `start`.', { hint: 'Both are YYYY-MM-DD days and both are included.' });
  }
  const matched: Record<string, unknown>[] = [];
  let openBeforeStart = 0;
  let openUndated = 0;
  let next = nextLink;
  for (let page = 0; page < RANGE_MAX_PAGES && (page === 0 || next !== undefined); page++) {
    const data = await fetchPage<Page>(client, next, TASKS_PATH, { query: { $top: RANGE_PAGE_SIZE, $select: TASK_SELECT } });
    for (const t of data?.value ?? []) {
      const due = taskDue(t);
      if (inBriefWindow(due, start, end)) matched.push(t);
      else if (t.Status === 'Completed') continue;
      else if (due === NO_DATE) openUndated++;
      else if (start !== undefined && due < start) openBeforeStart++;
    }
    next = data?.['@odata.nextLink'];
  }
  matched.sort((a, b) => taskDue(a).localeCompare(taskDue(b)));
  return { tasks: matched.slice(0, limit), matched: matched.length, openBeforeStart, openUndated, nextLink: next };
}

/** The notes for what a range leaves out: an overdue task is the one "due this week" must not hide. */
function leftOutNotes(r: RangedTasks, start: string | undefined): string[] {
  return [
    ...(r.openBeforeStart > 0 ? [`${r.openBeforeStart} open due before ${start}, not listed`] : []),
    ...(r.openUndated > 0 ? [`${r.openUndated} open with no due date, not listed`] : []),
  ];
}

/** A ranged answer in the non-brief views. */
function rangedCollection(r: RangedTasks, raw: boolean): Record<string, unknown> {
  const cut = r.matched > r.tasks.length;
  return {
    count: r.tasks.length,
    items: raw ? r.tasks : r.tasks.map(stripOData),
    ...(cut && r.nextLink === undefined ? { total: r.matched } : {}),
    // Following the link would skip the rows `limit` cut, so it is given only when none were.
    ...(r.nextLink === undefined ? {} : cut ? { more: true } : { nextLink: r.nextLink }),
    ...(r.openBeforeStart > 0 ? { openBeforeStart: r.openBeforeStart } : {}),
    ...(r.openUndated > 0 ? { openUndated: r.openUndated } : {}),
  };
}

export function registerDirectoryTools(server: McpServer, client: OutlookClient): void {
  server.registerTool(
    'outlook_get_profile',
    {
      description:
        "Get the signed-in mailbox's identity (email address, display name, alias). The cheapest call that proves the credential works.",
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('lookup'),
      inputSchema: z.object({}),
    },
    async () => minifiedResult(stripOData(await client.get<Record<string, unknown>>('/me'))),
  );

  server.registerTool(
    'outlook_get_mailbox_settings',
    {
      description:
        'Get mailbox settings: time zone, working hours, language, and automatic-replies (out-of-office) configuration.',
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('lookup', { aliases: ['out of office', 'working hours'] }),
      inputSchema: z.object({}),
    },
    async () =>
      minifiedResult(stripOData(await client.get<Record<string, unknown>>('/me/MailboxSettings'))),
  );

  server.registerTool(
    'outlook_list_contacts',
    {
      description: 'List saved contacts from the mailbox address book.',
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('lookup', { aliases: ['contacts', 'address book'] }),
      inputSchema: z.object({
        view: viewParam(VIEWS),
        limit: z.number().int().min(1).max(200).optional().describe('Max contacts (default 50)'),
        skip: z.number().int().min(0).optional().describe('Offset for paging'),
        nextLink: nextLinkParam,
      }),
    },
    async ({ view, limit, skip, nextLink }) => {
      const data = await fetchPage<Page>(
        client,
        nextLink,
        '/me/contacts',
        {
          query: {
            $top: limit ?? 50,
            $skip: skip,
            // `MobilePhone1`, not `MobilePhone`: the latter is the Graph name and
            // the v2.0 Contact type rejects it outright with a 400.
            $select: 'Id,DisplayName,EmailAddresses,CompanyName,JobTitle,MobilePhone1',
          },
        },
      );
      return minifiedResult(collection(data, resolveView(view, VIEWS) === 'raw'));
    },
  );

  server.registerTool(
    'outlook_list_people',
    {
      description:
        'List people ranked by relevance to the user — colleagues and frequent correspondents, drawn from mail traffic rather than the saved address book. Better than outlook_list_contacts for resolving "who is X" in a work mailbox.',
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('lookup'),
      inputSchema: z.object({
        view: viewParam(VIEWS),
        limit: z.number().int().min(1).max(100).optional().describe('Max people (default 25)'),
        nextLink: nextLinkParam,
      }),
    },
    async ({ view, limit, nextLink }) => {
      const data = await fetchPage<Page>(
        client,
        nextLink,
        '/me/people',
        {
          query: {
            $top: limit ?? 25,
            $select: 'Id,DisplayName,ScoredEmailAddresses,JobTitle,CompanyName',
          },
        },
      );
      return minifiedResult(collection(data, resolveView(view, VIEWS) === 'raw'));
    },
  );

  server.registerTool(
    'outlook_list_tasks',
    {
      description:
        'List Outlook tasks with status and due dates. With `start` and/or `end` it answers only the tasks due in that range (both days included, soonest first), whatever page they are on, and counts the open tasks the range leaves out: those due before `start` (so overdue work is not hidden) and those with no due date. With neither it lists every task, a page at a time.',
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('whats-due', { canonical: true, when: { start: 'start', end: 'end' }, aliases: ['tasks', 'to do', 'to-dos', 'due', 'deadlines'] }),
      inputSchema: z.object({
        view: briefViewParam(VIEWS, 'A brief status is the task\'s own (not started, in progress, completed, …). A last line `-- more` means another page exists: re-ask without "brief" for its nextLink. With a range, `-- N of M shown` means `limit` cut the answer, and notes count the open tasks left out.'),
        ...briefWindowParams(),
        limit: z.number().int().min(1).max(200).optional().describe('Max tasks (default 50). With a range: the most matching tasks to return.'),
        nextLink: nextLinkParam.describe(
          'Continue a previous listing: pass its `nextLink` value unchanged to fetch the next page. `start`, `end` and, with a range, `limit` still apply, so pass them again.',
        ),
      }),
    },
    async ({ view, start, end, limit, nextLink }) => {
      if (start !== undefined || end !== undefined) {
        const r = await tasksInRange(client, { start, end, limit: limit ?? DEFAULT_TASK_LIMIT, nextLink });
        if (view === 'brief') {
          return briefResult(r.tasks.map(briefTask), {
            header: leftOutNotes(r, start),
            // A total is only known once every page was read.
            ...(r.nextLink === undefined ? { total: r.matched } : { more: true }),
            whoWrote: MAILBOX_WRITERS,
          });
        }
        return minifiedResult(rangedCollection(r, resolveView(view, VIEWS) === 'raw'));
      }
      const data = await fetchPage<Page>(client, nextLink, TASKS_PATH, {
        query: { $top: limit ?? DEFAULT_TASK_LIMIT, $select: TASK_SELECT },
      });
      if (view === 'brief') {
        return briefResult((data?.value ?? []).map(briefTask), { more: Boolean(data?.['@odata.nextLink']), whoWrote: MAILBOX_WRITERS });
      }
      return minifiedResult(collection(data, resolveView(view, VIEWS) === 'raw'));
    },
  );

  server.registerTool(
    'outlook_list_categories',
    {
      description:
        "List the mailbox's categories (the master list) with their colours — the names outlook_update_message can add or remove.",
      annotations: { readOnlyHint: true, openWorldHint: true },
      _meta: workMeta('lookup'),
      inputSchema: z.object({}),
    },
    async () => {
      const data = await client.get<{ value?: { DisplayName?: string; Color?: string }[] }>(
        '/me/outlook/masterCategories',
      );
      const categories = (data?.value ?? []).map((c) => ({ name: c.DisplayName, color: c.Color }));
      return minifiedResult({ count: categories.length, categories });
    },
  );
}

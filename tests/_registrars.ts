/**
 * Every registrar the server runs (src/index.ts), bound to stand-in clients,
 * for the contract tests that read the served `tools/list` in-process
 * (`listRegisteredTools`). `outlook_batch` stays last: its description lists
 * the batchable writes registered before it.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { registerMailTools } from '../src/tools/mail.js';
import { registerSearchTools } from '../src/tools/search.js';
import { registerCalendarTools } from '../src/tools/calendar.js';
import { registerDirectoryTools } from '../src/tools/directory.js';
import { registerWriteTools } from '../src/tools/writes.js';
import { registerHealthcheckTool } from '../src/tools/healthcheck.js';
import { registerExportTools } from '../src/tools/export.js';
import { registerRuleTools } from '../src/tools/rules.js';
import { registerFolderTools } from '../src/tools/folders.js';
import { registerDraftTools } from '../src/tools/drafts.js';
import { registerCopilotTools } from '../src/tools/copilot.js';
import { registerBatchTools } from '../src/tools/batch.js';
import { registerBulkTools } from '../src/tools/bulk.js';
import type { CopilotClient } from '../src/copilot/client.js';
import type { OutlookClient } from '../src/client.js';

export function registrars(client: OutlookClient = {} as OutlookClient): ((server: McpServer) => void)[] {
  return [
    (s) => registerMailTools(s, client),
    (s) => registerSearchTools(s, client),
    (s) => registerCalendarTools(s, client),
    (s) => registerDirectoryTools(s, client),
    (s) => registerWriteTools(s, client),
    (s) => registerBulkTools(s, client),
    (s) => registerExportTools(s, client),
    (s) => registerRuleTools(s, client),
    (s) => registerFolderTools(s, client),
    (s) => registerDraftTools(s, client),
    (s) => registerCopilotTools(s, {} as CopilotClient, {} as OutlookClient),
    (s) => registerHealthcheckTool(s, client),
    (s) => registerBatchTools(s, client),
  ];
}

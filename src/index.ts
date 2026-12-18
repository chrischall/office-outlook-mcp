#!/usr/bin/env node
import type { McpServer } from '@modelcontextprotocol/server';
import { runMcp, loadDotenvSafely } from '@chrischall/mcp-utils';
import { VERSION } from './version.js';
import { OutlookClient } from './client.js';
import { registerMailTools } from './tools/mail.js';
import { registerSearchTools } from './tools/search.js';
import { registerCalendarTools } from './tools/calendar.js';
import { registerDirectoryTools } from './tools/directory.js';
import { registerWriteTools } from './tools/writes.js';
import { registerBulkTools } from './tools/bulk.js';
import { registerHealthcheckTool } from './tools/healthcheck.js';
import { registerExportTools } from './tools/export.js';
import { registerRuleTools } from './tools/rules.js';
import { registerFolderTools } from './tools/folders.js';
import { registerDraftTools } from './tools/drafts.js';
import { registerCopilotTools } from './tools/copilot.js';
import { registerBatchTools } from './tools/batch.js';
import { CopilotClient } from './copilot/client.js';
import { strictArgs } from './tools/_strict.js';

loadDotenvSafely();

/**
 * Built HERE, in the caller, not inside a registrar.
 *
 * `runMcp` constructs a server instance per served connection — and one more
 * for a `server/discover` probe that the client then discards — so the
 * registrars run more than once. Anything built inside one would be rebuilt,
 * which for this client would mean a second TokenManager and a second browser
 * capture. Registrars register; state lives in `deps`.
 *
 * The constructor also never throws on missing config, so the server boots and
 * answers an install-time `tools/list` with no credential present.
 */
const client = new OutlookClient();

/**
 * The Copilot client is its own dependency (its own MSAL cache handle and
 * conversation state), separate from the OutlookClient. It is built here for the
 * same reason — registrars run per connection — and closed over by the one
 * registrar that needs it, so the shared `deps` stays the OutlookClient. Nothing
 * here opens a socket or loads MSAL until the first ask.
 */
const copilot = new CopilotClient();

await runMcp({
  name: 'office-outlook-mcp',
  version: VERSION,
  banner:
    '[office-outlook-mcp] This project was developed and is maintained by AI. Use at your own discretion.',
  deps: client,
  // Every tool takes only the arguments it declares: an unknown key is named, not dropped.
  tools: [
    registerMailTools,
    registerSearchTools,
    registerCalendarTools,
    registerDirectoryTools,
    registerWriteTools,
    registerBulkTools,
    registerExportTools,
    registerRuleTools,
    registerFolderTools,
    registerDraftTools,
    (server: McpServer) => registerCopilotTools(server, copilot, client),
    registerHealthcheckTool,
    // Last: outlook_batch lists the batchable writes registered before it.
    registerBatchTools,
  ].map((register: (server: McpServer, deps: OutlookClient) => void) => (server: McpServer, deps: OutlookClient) => register(strictArgs(server), deps)),
});

import { join } from 'node:path';
import { defineServerBootSuite } from '@chrischall/mcp-utils/test';

/**
 * The npm bin boots with node_modules, and the bundle — copied alone beside a
 * `{"type":"module"}` package.json — boots WITHOUT them (the .mcpb runtime: an
 * eager import of an esbuild-external dependency throws ERR_MODULE_NOT_FOUND
 * before the server can answer initialize, and the host reports only
 * "transport closed unexpectedly").
 *
 * No credential, and the bridge off: the server must still boot and answer
 * tools/list, which is what a host's install-time probe does.
 */
defineServerBootSuite({
  root: join(import.meta.dirname, '..'),
  // A floor, not an exact count: PR CI runs the branch merged with main.
  minTools: 18,
  mustInclude: ['outlook_healthcheck', 'outlook_list_messages'],
  blankEnv: ['OUTLOOK_ACCESS_TOKEN'],
  env: { OUTLOOK_DISABLE_FETCHPROXY: '1' },
  timeoutMs: 30_000,
});

/**
 * Global test setup.
 *
 * Pins the token cache into a throwaway directory and turns it off, so no test
 * can read or write the developer's real `~/.office-outlook-mcp` — or, worse,
 * trigger a live browser capture. Every credential in the suite is injected.
 * The home tripwire fails the run if anything still reaches that directory.
 */
import { join } from 'node:path';
import { installHomeLeakGuard, isolateStateDir } from '@chrischall/mcp-utils/test';

const { realHome } = isolateStateDir({
  prefix: 'office-outlook-mcp-test-',
  env: {
    OUTLOOK_TOKEN_FILE: (dir) => join(dir, 'token.json'),
    OUTLOOK_TOKEN_CACHE: 'false',
  },
});
installHomeLeakGuard({ home: realHome, stateDirs: ['.office-outlook-mcp'] });

// Guard against a test accidentally reaching the bridge: without a declared
// token the client should surface a config error, never open a socket.
delete process.env.OUTLOOK_ACCESS_TOKEN;

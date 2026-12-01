import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { versionSyncTest } from '@chrischall/mcp-utils/test';
import { createTestHarness } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { registerMailTools } from '../src/tools/mail.js';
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

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const read = (p: string) => JSON.parse(readFileSync(join(root, p), 'utf8'));
const pkg = read('package.json');

describe('version sync', () => {
  it('keeps every version marker equal to package.json', () => {
    expect(versionSyncTest({ srcDir: join(root, 'src'), pkgPath: join(root, 'package.json') })).toEqual(
      [],
    );
  });

  it('keeps the manifests on the same version', () => {
    const v = pkg.version;
    expect(read('manifest.json').version).toBe(v);
    expect(read('server.json').version).toBe(v);
    expect(read('server.json').packages[0].version).toBe(v);
    expect(read('.claude-plugin/plugin.json').version).toBe(v);
    expect(read('.claude-plugin/marketplace.json').metadata.version).toBe(v);
    expect(read('.claude-plugin/marketplace.json').plugins[0].version).toBe(v);
  });

  it('registers every version-bearing file with release-please', () => {
    const extras = read('release-please-config.json').packages['.']['extra-files'];
    const paths = extras.map((e: unknown) => (typeof e === 'string' ? e : (e as { path: string }).path));
    for (const p of [
      'manifest.json',
      'server.json',
      '.claude-plugin/plugin.json',
      '.claude-plugin/marketplace.json',
      'src/version.ts',
    ]) {
      expect(paths).toContain(p);
    }
  });
});

describe('opencode install docs', () => {
  const readme = readFileSync(join(root, 'README.md'), 'utf8');
  const mcpBlocks = [...readme.matchAll(/```jsonc?\n([\s\S]*?)```/g)]
    .map((m) => m[1])
    .filter((b) => b.includes('"mcp"'));

  it('documents opencode at all', () => {
    expect(readme).toMatch(/opencode/i);
    expect(mcpBlocks.length).toBeGreaterThan(0);
  });

  it('leads with the nested `servers` shape, which serves opencode 2 AND current 1', () => {
    // Measured 2026-09-20 against real binaries: opencode 2.0.11 reads
    // `mcp.servers.<name>`; opencode 1.18.28 and 1.18.31 read it too. Only
    // older 1.x rejects it, and does so LOUDLY ("Configuration is invalid"),
    // which is the failure mode you want — the user is told to switch shapes.
    const primary = mcpBlocks[0];
    expect(primary).toContain('"servers"');
    expect(primary).toContain('@chrischall/office-outlook-mcp');
  });

  it('never shows both shapes in one file — opencode 2 drops the lot in silence', () => {
    // THE trap, and the reason this test exists. Given a `mcp` block carrying
    // both a v1-style `mcp.<name>` entry and `mcp.servers`, opencode 2.0.11
    // parses the document (it shows up in `debug config`) and then reports "No
    // MCP servers configured" — no error, no warning, every server gone.
    // Verified A/B in one directory against one service: remove the v1 sibling
    // and the same file connects.
    for (const block of mcpBlocks) {
      if (!block.includes('"servers"')) continue;
      const mcp = (JSON.parse(block) as { mcp: Record<string, unknown> }).mcp;
      expect(Object.keys(mcp).filter((k) => k !== 'servers' && k !== 'timeout')).toEqual([]);
    }
  });

  it('keeps every documented block valid JSON', () => {
    for (const block of mcpBlocks) expect(() => JSON.parse(block)).not.toThrow();
  });
});

describe('publish scaffold', () => {
  it('declares the repository url npm provenance validates against', () => {
    // Without this the publish 422s AFTER release-please has already tagged,
    // and re-running the job cannot fix it.
    expect(pkg.repository?.url).toBe(
      'git+https://github.com/chrischall/office-outlook-mcp.git',
    );
  });

  it('publishes under the chrischall scope with public access', () => {
    // Scoped because `outlook-mcp` and `office-mcp` both exist on npm, and an
    // unscoped `office-outlook-mcp` risks npm's "too similar" rejection at
    // publish time. Scoped names are exempt from that check.
    expect(pkg.name).toBe('@chrischall/office-outlook-mcp');
    expect(pkg.publishConfig?.access).toBe('public');
  });

  it('points the plugin at a config that resolves under a plugin install', () => {
    // The two launch paths need DIFFERENT configs, which is why they are two
    // files: a plugin install defines `${CLAUDE_PLUGIN_ROOT}` and a
    // project-scoped `.mcp.json` does not. Sharing one file broke whichever
    // path it was not written for.
    //
    // The key is `mcpServers`, and its path resolves against the PLUGIN ROOT
    // (the folder holding .claude-plugin/), not against .claude-plugin/. The
    // old `mcp` key is unknown to Claude Code, which ignores it at load time
    // (`claude plugin validate` says so), leaving the plugin on the root
    // `.mcp.json` and its cwd-relative path.
    const plugin = read('.claude-plugin/plugin.json');
    expect(plugin).not.toHaveProperty('mcp');
    expect(typeof plugin.mcpServers).toBe('string');
    const pluginMcp = plugin.mcpServers as string;
    expect(existsSync(join(root, pluginMcp))).toBe(true);
    const cfg = read(pluginMcp);
    const names = Object.keys(cfg.mcpServers);
    expect(names.length).toBeGreaterThan(0);
    // A git-source plugin install never builds the repo, so dist/ is absent
    // (fleet-audit#1195): the plugin launches the published package instead.
    for (const name of names) {
      expect(cfg.mcpServers[name].command).toBe('npx');
      expect(cfg.mcpServers[name].args).toEqual(['-y', pkg.name]);
    }
  });

  it('names the plugin server the same as the root .mcp.json server', () => {
    // A plugin install loads the root `.mcp.json` first; a later server with
    // the SAME name replaces it. Matching names are what let the
    // ${CLAUDE_PLUGIN_ROOT} config override the cwd-relative one.
    const cfg = read(read('.claude-plugin/plugin.json').mcpServers as string);
    expect(Object.keys(cfg.mcpServers).sort()).toEqual(
      Object.keys(read('.mcp.json').mcpServers).sort(),
    );
  });

  it('ships the files an install and a registration need', () => {
    // `skills` and `mint.yaml` are both silent-omission traps: without them the
    // access skill never ships and an --npm registration reads a blank wizard.
    for (const f of ['dist', 'skills', 'mint.yaml', 'server.json', '.claude-plugin']) {
      expect(pkg.files).toContain(f);
    }
  });

  it('keeps the registry description within the 100-char schema limit', () => {
    expect(read('server.json').description.length).toBeLessThanOrEqual(100);
  });

  it('keeps the mcpb runtime floor on an LTS Node so LTS users can install', () => {
    // Nested under `compatibility` — there is NO top-level `runtimes` in the
    // mcpb schema, and `mcpb pack` rejects the whole manifest for an
    // unrecognised key. That failure lands in the PUBLISH job, after
    // release-please has already tagged and cut the GitHub Release, and it
    // runs BEFORE `npm publish` — so one stray key means the tag exists, the
    // Release exists, and npm never moves.
    expect(read('manifest.json').compatibility.runtimes.node).toBe('>=22.5.0');
  });

  it('carries no key the mcpb schema would reject', () => {
    // A value-only assertion cannot see a key in the wrong PLACE, which is how
    // the invalid manifest shipped green. This pins the shape instead.
    const allowed = new Set([
      '$schema', 'manifest_version', 'name', 'display_name', 'version',
      'description', 'author', 'repository', 'homepage', 'support', 'license',
      'keywords', 'server', 'user_config', 'tools', 'compatibility', 'icon',
      'screenshots', 'long_description', 'documentation', 'privacy_policies',
      'tools_generated', 'prompts', 'prompts_generated',
    ]);
    const unknown = Object.keys(read('manifest.json')).filter((k) => !allowed.has(k));
    expect(unknown).toEqual([]);
  });
});

/**
 * The env keys the server honours. The `OUTLOOK_*` keys are this server's own
 * (.env.example / README): the token's source, cache and capture deadline,
 * the bridge port and the API base. `FETCHPROXY_WS_HOST` and
 * `FETCHPROXY_IDENTITY_DIR` are read by the bundled `@fetchproxy/server`. The
 * `MCP_CONFIRM_*` keys are mcp-utils' `confirmWrite` settings for the write
 * tools, as the README's Confirmations table documents them — without them an
 * mcpb or registry install has no way to set the confirmation mode at all.
 * `OUTLOOK_COPILOT_MSAL_CACHE` points outlook_ask_copilot at the MSAL cache
 * written by `opencode-m365 login`.
 */
const ENV = [
  'FETCHPROXY_IDENTITY_DIR',
  'FETCHPROXY_WS_HOST',
  'MCP_CONFIRM_ELICITATION',
  'MCP_CONFIRM_MODE',
  'MCP_CONFIRM_SECRET',
  'MCP_CONFIRM_TTL_SECONDS',
  'OUTLOOK_ACCESS_TOKEN',
  'OUTLOOK_API_BASE',
  'OUTLOOK_ATTACHMENT_ROOTS',
  'OUTLOOK_CAPTURE_TIMEOUT',
  'OUTLOOK_COPILOT_MSAL_CACHE',
  'OUTLOOK_DISABLE_FETCHPROXY',
  'OUTLOOK_OUTPUT_DIR',
  'OUTLOOK_TOKEN_CACHE',
  'OUTLOOK_TOKEN_FILE',
  'OUTLOOK_WEB_HOST',
  'OUTLOOK_WS_PORT',
];

describe('install surfaces pass every honoured env key', () => {
  it('manifest.json passes each one from an optional user_config entry', () => {
    const m = read('manifest.json');
    const env = (m.server.mcp_config.env ?? {}) as Record<string, string>;
    expect(Object.keys(env).sort()).toEqual(ENV);
    for (const [key, value] of Object.entries(env)) {
      const ref = /^\$\{user_config\.([^}]+)\}$/.exec(value)?.[1];
      expect(ref, key).toBeDefined();
      expect(m.user_config?.[ref!]?.required, key).toBe(false);
    }
  });

  it('server.json declares each one as optional', () => {
    const vars = read('server.json').packages[0].environmentVariables as { name: string; isRequired: boolean }[];
    expect(vars.map((v) => v.name).sort()).toEqual(ENV);
    expect(vars.every((v) => v.isRequired === false)).toBe(true);
  });

  it('marks the access token and the confirm signing key secret on both surfaces, and nothing else', () => {
    const SECRET = ['MCP_CONFIRM_SECRET', 'OUTLOOK_ACCESS_TOKEN'];
    const vars = read('server.json').packages[0].environmentVariables as { name: string; isSecret?: boolean }[];
    expect(vars.filter((v) => v.isSecret).map((v) => v.name).sort()).toEqual(SECRET);

    const m = read('manifest.json');
    const refs = SECRET.map((k) => /^\$\{user_config\.([^}]+)\}$/.exec(m.server.mcp_config.env[k])![1]).sort();
    const sensitive = Object.entries(m.user_config as Record<string, { sensitive?: boolean }>)
      .filter(([, c]) => c.sensitive === true)
      .map(([k]) => k)
      .sort();
    expect(sensitive).toEqual(refs);
  });

  it('documents in the README every MCP_CONFIRM_* key it passes', () => {
    const readme = readFileSync(join(root, 'README.md'), 'utf8');
    for (const k of ENV.filter((e) => e.startsWith('MCP_CONFIRM_'))) expect(readme, k).toContain(`\`${k}\``);
  });
});

/** Every tool the server registers, with its published description. */
async function registeredTools(): Promise<{ name: string; description?: string }[]> {
  const client = {
    get: async () => ({ value: [] }),
    write: async () => ({}),
    refreshTokenIfNeeded: async () => {},
    tokenExpiresAt: () => null,
    tokenSource: 'test',
    apiBase: 'https://outlook.office.com/api/v2.0',
  } as unknown as OutlookClient;

  const h = await createTestHarness((server: McpServer) => {
    registerMailTools(server, client);
    registerCalendarTools(server, client);
    registerDirectoryTools(server, client);
    registerWriteTools(server, client);
    registerHealthcheckTool(server, client);
    registerExportTools(server, client);
    registerRuleTools(server, client);
    registerFolderTools(server, client);
    registerDraftTools(server, client);
    registerCopilotTools(server, {} as CopilotClient, {} as OutlookClient);
    registerBulkTools(server, client);
    registerBatchTools(server, client);
  });
  const tools = await h.listTools();
  await h.close();
  return tools;
}

describe('manifest tool roster', () => {
  it('matches the registered tools in BOTH directions', async () => {
    // A tool missing from manifest.json is invisible to an mcpb host even
    // though the server answers it, and nothing else reads that file.
    const registered = (await registeredTools()).map((t) => t.name).sort();

    const declared = read('manifest.json').tools.map((t: { name: string }) => t.name).sort();
    expect(declared).toEqual(registered);

    for (const t of read('manifest.json').tools) {
      expect(t.description, `${t.name} needs a description`).toBeTruthy();
    }
  });
});

describe('host lists', () => {
  it('lets a hosted registration reach both Outlook Web hosts', async () => {
    const { OUTLOOK_WEB_HOSTS } = await import('../src/auth-fetchproxy.js');
    const mint = readFileSync(join(root, 'mint.yaml'), 'utf8');
    const allow = mint.split(/^egress:/m)[1].match(/^\s+- (\S+)$/gm)!.map((l) => l.trim().slice(2));
    for (const host of OUTLOOK_WEB_HOSTS) expect(allow).toContain(host);
  });

  it('scopes the fpx skill profile to the one default capture host', async () => {
    // One domain, as the server declares: a second makes the bridge open a
    // relay tab on it after every hello, and outlook.office.com redirects.
    const { captureHost } = await import('../src/auth-fetchproxy.js');
    const skill = readFileSync(join(root, 'skills/outlook-fpx/SKILL.md'), 'utf8');
    const profileAdd = skill.match(/fpx profile add outlook(?:[^\n]*\\\n)*[^\n]*/)![0];
    const domains = [...profileAdd.matchAll(/--domain (\S+)/g)].map((m) => m[1]);
    expect(domains).toEqual([captureHost({})]);
  });
});

describe('README tool docs', () => {
  const readme = readFileSync(join(root, 'README.md'), 'utf8');
  const section = (heading: string) => readme.split(`\n## ${heading}\n`)[1]?.split(/\n## /)[0] ?? '';
  const named = (text: string) => new Set([...text.matchAll(/`(outlook_[a-z_]+)`/g)].map((m) => m[1]));

  it('names every registered tool under Tools, and no tool that does not exist', async () => {
    // The README is where a person decides whether to install; a tool that
    // ships undocumented may as well not exist, and a stale name misleads.
    const registered = (await registeredTools()).map((t) => t.name).sort();
    expect([...named(section('Tools'))].sort()).toEqual(registered);
  });

  it('documents the triage loop end to end', () => {
    // The loop an agent runs over new mail: read the batch, act on each item
    // (answer an invite, reply, schedule a follow-up), file it, mark it read.
    const loop = named(section('Triage loop'));
    for (const tool of [
      'outlook_list_unread_messages',
      'outlook_respond_to_invite',
      'outlook_reply',
      'outlook_find_meeting_times',
      'outlook_create_event',
      'outlook_update_message',
      'outlook_mark_read',
    ]) {
      expect(loop, `${tool} missing from the triage loop`).toContain(tool);
    }
  });

  it('says an answered invite is already filed, so mark-read is for plain mail', () => {
    // Live 2026-10-10: responding moves the invite to Deleted Items under a new
    // id, so the loop's old "respond, then mark the ids read" 404'd on invites.
    const loop = section('Triage loop');
    expect(loop).toMatch(/Deleted Items/);
    expect(loop).toMatch(/plain mail/i);
  });

  it('lists every tool that wraps third-party text in the untrusted envelope', async () => {
    // Read off the registered descriptions, so a new tool that wraps its
    // result cannot be left out of the paragraph that tells people it does.
    const { UNTRUSTED_DESCRIPTION_SUFFIX } = await import('../src/tools/_untrusted.js');
    const wrapping = (await registeredTools())
      .filter((t) => t.description?.includes(UNTRUSTED_DESCRIPTION_SUFFIX))
      .map((t) => t.name);
    expect(wrapping.length).toBeGreaterThan(0);
    const paragraph = readme.split('\n\n').find((p) => /untrusted-content\s+envelope/.test(p)) ?? '';
    const listed = named(paragraph);
    for (const tool of wrapping) expect(listed, `${tool} wraps but is not listed`).toContain(tool);
  });
});

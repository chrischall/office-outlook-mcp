import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import {
  checkManifestRoster,
  checkPackaging,
  checkReleaseFiles,
  listRegisteredTools,
  versionSyncTest,
} from '@chrischall/mcp-utils/test';
import type { OutlookClient } from '../src/client.js';
import { registrars } from './_registrars.js';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const read = (p: string) => JSON.parse(readFileSync(join(root, p), 'utf8'));
const pkg = read('package.json');

describe('version sync', () => {
  it('keeps every version marker equal to package.json', () => {
    expect(versionSyncTest({ srcDir: join(root, 'src'), pkgPath: join(root, 'package.json') })).toEqual([]);
  });

  it('keeps every version-bearing file on the package version and registered with release-please', () => {
    expect(checkReleaseFiles({ root, versionFiles: ['src/version.ts'] })).toEqual([]);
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
  it('meets the fleet publish invariants (package.json, plugin, .mcp.json, server.json, manifest schema)', () => {
    // Each of these only fails once a tag exists: a missing repository url
    // 422s npm provenance, a stray manifest key fails `mcpb pack` in the
    // publish job after the Release is cut, a >100-char registry description
    // 422s mcp-publisher, and a `dist/` launch dies on a git-source install.
    expect(checkPackaging({ root, requireFiles: ['server.json', '.claude-plugin'] })).toEqual([]);
  });

  it('publishes under the chrischall scope', () => {
    // Scoped because `outlook-mcp` and `office-mcp` both exist on npm, and an
    // unscoped `office-outlook-mcp` risks npm's "too similar" rejection at
    // publish time. Scoped names are exempt from that check.
    expect(pkg.name).toBe('@chrischall/office-outlook-mcp');
  });

  it('launches the published package from the plugin config too', () => {
    // A git-source plugin install never builds the repo, so dist/ is absent
    // (fleet-audit#1195): the plugin launches the published package instead.
    const cfg = read(read('.claude-plugin/plugin.json').mcpServers as string);
    const names = Object.keys(cfg.mcpServers);
    expect(names.length).toBeGreaterThan(0);
    for (const name of names) {
      expect(cfg.mcpServers[name].command).toBe('npx');
      expect(cfg.mcpServers[name].args).toEqual(['-y', pkg.name]);
    }
  });

  it('names the plugin server the same as the root .mcp.json server', () => {
    // A plugin install loads the root `.mcp.json` first; a later server with
    // the SAME name replaces it.
    const cfg = read(read('.claude-plugin/plugin.json').mcpServers as string);
    expect(Object.keys(cfg.mcpServers).sort()).toEqual(
      Object.keys(read('.mcp.json').mcpServers).sort(),
    );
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
  return listRegisteredTools(registrars({} as OutlookClient));
}

describe('manifest tool roster', () => {
  it('matches the registered tools in BOTH directions, and the README names each one', async () => {
    // A tool missing from manifest.json is invisible to an mcpb host even
    // though the server answers it, and nothing else reads that file.
    expect(
      checkManifestRoster({ root, registered: await registeredTools(), readme: true, prefix: 'outlook' }),
    ).toEqual([]);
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

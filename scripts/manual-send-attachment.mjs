#!/usr/bin/env node
/**
 * MANUAL live check for attachment sending — never run by CI or the test suite.
 *
 * Emails two files to the signed-in mailbox itself through the BUILT server
 * (dist/bundle.js) over stdio, exactly as an MCP client would:
 *
 *   - a small text file  → one FileAttachment POST
 *   - a ~4 MiB file      → an upload session (createUploadSession + ranged PUTs)
 *
 * Usage (from the repo root, with a signed-in Outlook tab or OUTLOOK_ACCESS_TOKEN):
 *
 *   npm run build
 *   node scripts/manual-send-attachment.mjs          # previews only: nothing is uploaded or sent
 *   node scripts/manual-send-attachment.mjs --send   # confirms the preview and sends to yourself
 *   node scripts/manual-send-attachment.mjs --send --small-only   # skip the upload-session file
 *
 * What to check afterwards: the mail arrives in your inbox with both files,
 * each opening intact (the text file reads "office-outlook-mcp attachment
 * check", the .bin is 4 MiB of a repeating pattern); the result printed here
 * has sent: true, a messageId, and per file its name and size.
 *
 * The two files are written to a fresh folder in your home directory (the
 * default attachment root) and deleted at the end.
 */
import { spawn } from 'node:child_process';
import { mkdirSync, rmdirSync, unlinkSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const send = process.argv.includes('--send');
const smallOnly = process.argv.includes('--small-only');
const root = join(dirname(fileURLToPath(import.meta.url)), '..');

const dir = join(homedir(), `office-outlook-mcp-attach-check-${Date.now()}`);
mkdirSync(dir);
const small = join(dir, 'attachment-check.txt');
const large = join(dir, 'attachment-check-4MiB.bin');
writeFileSync(small, 'office-outlook-mcp attachment check\n');
const files = [small];
if (!smallOnly) {
  const big = Buffer.alloc(4 * 1024 * 1024);
  for (let i = 0; i < big.length; i++) big[i] = i % 251;
  writeFileSync(large, big);
  files.push(large);
}

const child = spawn(process.execPath, [join(root, 'dist', 'bundle.js')], {
  stdio: ['pipe', 'pipe', 'inherit'],
  // auto: the token from the preview may be used without a prompt — this
  // script IS the human's approval (it only sends with --send, to yourself).
  env: { ...process.env, MCP_CONFIRM_MODE: 'auto', MCP_CONFIRM_ELICITATION: 'off' },
});

let buf = '';
const waiting = new Map();
child.stdout.setEncoding('utf8');
child.stdout.on('data', (d) => {
  buf += d;
  let nl;
  while ((nl = buf.indexOf('\n')) >= 0) {
    const line = buf.slice(0, nl);
    buf = buf.slice(nl + 1);
    if (!line.trim()) continue;
    const msg = JSON.parse(line);
    if (msg.id !== undefined && waiting.has(msg.id)) {
      waiting.get(msg.id)(msg);
      waiting.delete(msg.id);
    }
  }
});

let nextId = 1;
function rpc(method, params) {
  const id = nextId++;
  child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id, method, params })}\n`);
  return new Promise((resolve) => waiting.set(id, resolve));
}

async function tool(name, args) {
  const res = await rpc('tools/call', { name, arguments: args });
  if (res.error) throw new Error(`${name}: ${JSON.stringify(res.error)}`);
  const text = res.result.content.map((c) => c.text ?? '').join('');
  let parsed;
  try {
    parsed = JSON.parse(text);
  } catch {
    parsed = { text };
  }
  if (res.result.isError) throw new Error(`${name} failed: ${text}`);
  return parsed;
}

function cleanup() {
  for (const f of files) {
    try {
      unlinkSync(f);
    } catch {}
  }
  try {
    rmdirSync(dir);
  } catch {}
}

try {
  await rpc('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'manual-attachment-check', version: '1' } });
  child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' })}\n`);

  const me = await tool('outlook_get_profile', {});
  const address = me.EmailAddress ?? me.emailAddress;
  if (!address) throw new Error(`no EmailAddress in the profile: ${JSON.stringify(me)}`);
  console.log(`Signed in as ${address}; the mail goes only to that address.`);

  const args = {
    to: [address],
    subject: `office-outlook-mcp attachment check ${new Date().toISOString()}`,
    body: 'Sent by scripts/manual-send-attachment.mjs to check attachments. Safe to delete.',
    attachments: files.map((path) => ({ path })),
  };
  const preview = await tool('outlook_send_message', args);
  console.log('\nPreview (nothing uploaded or sent yet):');
  console.log(JSON.stringify(preview, null, 2));
  if (!send) {
    console.log('\nStopped at the preview. Re-run with --send to send it to yourself.');
  } else {
    if (!preview.confirmToken) throw new Error('the preview carried no confirmToken');
    const result = await tool('outlook_send_message', { ...args, confirmToken: preview.confirmToken });
    console.log('\nResult:');
    console.log(JSON.stringify(result, null, 2));
    console.log(result.sent === true ? '\nSent. Check your inbox for both files.' : '\nNOT sent: see the warning above.');
  }
} catch (e) {
  console.error(String(e instanceof Error ? e.message : e));
  process.exitCode = 1;
} finally {
  cleanup();
  child.kill();
}

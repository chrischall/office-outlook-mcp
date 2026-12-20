import { describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { registerWriteTools } from '../src/tools/writes.js';
import { registerDraftTools } from '../src/tools/drafts.js';
import type { OutlookClient } from '../src/client.js';

/**
 * A client that reads a confirmation aloud, or draws it on a card, shows the
 * summary and the top-level fields before `willSend`. So who gets the mail, and
 * its subject, are flat fields, and the summary names the people before any
 * free text. Fixtures are synthetic.
 */

type Rec = Record<string, unknown>;
type Phase1 = { status: string; preview: Rec & { action: string } };

const addr = (Address: string) => ({ EmailAddress: { Address } });
const ORIGINAL = {
  Id: 'm-1',
  Subject: 'Budget review',
  From: addr('alice@example.test'),
  ToRecipients: [addr('bob@example.test')],
  CcRecipients: [addr('carol@example.test')],
  ReplyTo: [],
};
const DRAFT = {
  Id: 'd-1',
  IsDraft: true,
  Subject: 'Plan',
  Body: { ContentType: 'Text', Content: 'hi' },
  ToRecipients: [addr('ann@example.test')],
  CcRecipients: [addr('carol@example.test')],
  BccRecipients: [addr('dan@example.test')],
};

async function preview(tool: string, args: Rec) {
  const client = {
    get: vi.fn(async (path: string) => (path.includes('/attachments') ? { value: [] } : path.includes('d-1') ? DRAFT : ORIGINAL)),
    write: vi.fn(),
  };
  const h = await createTestHarness((s: McpServer) => {
    registerWriteTools(s, client as unknown as OutlookClient);
    registerDraftTools(s, client as unknown as OutlookClient);
  });
  const out = parseToolResult<Phase1>(await h.callTool(tool, args));
  await h.close();
  expect(out.status).toBe('confirmation-required');
  expect(client.write).not.toHaveBeenCalled();
  return out.preview;
}

describe('mail confirmations name the people and the subject in flat fields', () => {
  it('outlook_send_message', async () => {
    const p = await preview('outlook_send_message', {
      to: ['ann@example.test', 'bob@example.test'],
      cc: ['carol@example.test'],
      bcc: ['dan@example.test'],
      subject: 'Plan',
      body: 'hi',
    });
    expect(p).toMatchObject({
      to: 'ann@example.test, bob@example.test',
      cc: 'carol@example.test',
      bcc: 'dan@example.test',
      subject: 'Plan',
    });
    expect(p.action).toBe('Send mail to ann@example.test, bob@example.test, cc carol@example.test, bcc dan@example.test: "Plan"');
  });

  it('leaves out the lines that are empty', async () => {
    const p = await preview('outlook_send_message', { to: ['ann@example.test'], subject: 'Plan', body: 'hi' });
    expect(p).not.toHaveProperty('cc');
    expect(p).not.toHaveProperty('bcc');
  });

  it('caps a long list with its count, while willSend keeps every address', async () => {
    const to = Array.from({ length: 25 }, (_, i) => `u${i}@example.test`);
    const p = await preview('outlook_send_message', { to, subject: 'Plan', body: 'hi' });
    expect(p.to).toMatch(/u19@example\.test and 5 more$/);
    expect(p.action).toMatch(/and 5 more: "Plan"$/);
    expect(JSON.stringify(p.willSend)).toContain('u24@example.test');
  });

  it('outlook_reply, with the comment as a field of its own', async () => {
    const p = await preview('outlook_reply', { messageId: 'm-1', mode: 'replyAll', comment: 'Looks good', bcc: ['dan@example.test'] });
    expect(p).toMatchObject({
      to: 'alice@example.test, bob@example.test',
      cc: 'carol@example.test',
      bcc: 'dan@example.test',
      subject: 'RE: Budget review',
      comment: 'Looks good',
    });
    expect(p.action).toMatch(/^Reply all to alice@example\.test.*: "RE: Budget review"/);
    expect(p.action).not.toContain('Looks good');
  });

  it('outlook_send_draft', async () => {
    const p = await preview('outlook_send_draft', { id: 'd-1' });
    expect(p).toMatchObject({
      to: 'ann@example.test',
      cc: 'carol@example.test',
      bcc: 'dan@example.test',
      subject: 'Plan',
    });
    expect(p.action).toBe('Send draft to ann@example.test, cc carol@example.test, bcc dan@example.test: "Plan"');
  });
});

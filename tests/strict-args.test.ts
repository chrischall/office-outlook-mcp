import { describe, expect, it } from 'vitest';
import { z } from 'zod';
import { createTestHarness } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { didYouMean, strictArgs } from '../src/tools/_strict.js';
import { registrars } from './_registrars.js';

const text = (r: unknown) => ((r as { content: { text: string }[] }).content[0]?.text ?? '') as string;

const toy = (server: McpServer): void => {
  strictArgs(server).registerTool(
    'toy_list',
    {
      description: 'toy',
      inputSchema: z.object({ parent: z.string().optional(), limit: z.number().optional() }),
    },
    async (args: { parent?: string; limit?: number }) => ({ content: [{ type: 'text' as const, text: JSON.stringify(args) }] }),
  );
};

describe('strictArgs', () => {
  it('passes valid arguments through untouched', async () => {
    const h = await createTestHarness(toy);
    const r = await h.callTool('toy_list', { parent: 'inbox', limit: 3 });
    expect(JSON.parse(text(r))).toEqual({ parent: 'inbox', limit: 3 });
  });

  it('names the unknown key, suggests the near miss and lists the valid keys', async () => {
    const h = await createTestHarness(toy);
    const r = await h.callTool('toy_list', { parentFolderId: 'inbox' });
    expect((r as { isError?: boolean }).isError).toBe(true);
    const msg = text(r);
    expect(msg).toContain('parentFolderId');
    expect(msg).toMatch(/did you mean "parent"/i);
    expect(msg).toMatch(/parent, limit/);
  });

  it('names every unknown key and skips the suggestion when nothing is close', async () => {
    const h = await createTestHarness(toy);
    const msg = text(await h.callTool('toy_list', { zzz: 1, qqq: 2 }));
    expect(msg).toContain('zzz');
    expect(msg).toContain('qqq');
    expect(msg).not.toMatch(/did you mean/i);
  });

  it('still reports ordinary validation errors', async () => {
    const h = await createTestHarness(toy);
    const r = await h.callTool('toy_list', { limit: 'many' });
    expect((r as { isError?: boolean }).isError).toBe(true);
  });
});

describe('didYouMean', () => {
  it('maps parentFolderId to parent and ignores case and separators', () => {
    expect(didYouMean('parentFolderId', ['parent', 'limit'])).toBe('parent');
    expect(didYouMean('Next_Link', ['nextLink'])).toBe('nextLink');
    expect(didYouMean('limt', ['limit', 'skip'])).toBe('limit');
    expect(didYouMean('zzz', ['limit'])).toBeUndefined();
  });
});

describe('every registered tool is covered', () => {
  it('rejects an unknown key on each of them', async () => {
    const h = await createTestHarness((s: McpServer) => {
      for (const r of registrars()) r(strictArgs(s));
    });
    const tools = await h.listTools();
    expect(tools.length).toBeGreaterThan(30);
    for (const t of tools) {
      const r = await h.callTool(t.name, { definitelyNotAParameter: 1 });
      expect(text(r), t.name).toContain('definitelyNotAParameter');
      expect(text(r), t.name).toMatch(/unknown argument/i);
    }
  });
});

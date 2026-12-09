/**
 * Reject unknown arguments, once, for every tool.
 *
 * Zod's object schemas silently DROP keys they do not know, so a misnamed
 * argument (`parentFolderId` for `parent`) is ignored and the call runs without
 * it: a folder listing quietly lists the top level, a move quietly moves
 * nothing it was asked to. `strictArgs(server)` wraps a server so each tool's
 * input schema is rebuilt as a strict one whose "unrecognized key" error names
 * the bad key, suggests the nearest valid one and lists them all. The rebuild
 * keeps the schema's own checks, and the tool's JSON Schema now says
 * `additionalProperties: false`, which is what it always meant.
 *
 * Applied in `src/index.ts` around every registrar, so a new tool is covered
 * without anyone remembering to opt in.
 */
import { z } from 'zod';
import type { McpServer } from '@modelcontextprotocol/server';

/** Lower-cased with separators dropped, so `next_link`, `NextLink` and `nextlink` compare equal. */
const squash = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, '');

/** Edit distance, for a typo's nearest valid key. */
function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0] as number;
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const tmp = row[j] as number;
      row[j] = Math.min(tmp + 1, (row[j - 1] as number) + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = tmp;
    }
  }
  return row[b.length] as number;
}

/**
 * The valid key a bad one most likely meant: a case/separator-insensitive match,
 * a key the bad one extends or sits inside (`parentFolderId` -> `parent`), or a
 * near typo. `undefined` when nothing is close.
 */
export function didYouMean(bad: string, valid: readonly string[]): string | undefined {
  const b = squash(bad);
  if (b === '') return undefined;
  const exact = valid.find((v) => squash(v) === b);
  if (exact !== undefined) return exact;
  const contained = valid
    .filter((v) => squash(v).length >= 3 && (b.startsWith(squash(v)) || squash(v).startsWith(b)))
    .sort((x, y) => y.length - x.length)[0];
  if (contained !== undefined) return contained;
  let best: { key: string; d: number } | undefined;
  for (const v of valid) {
    const d = distance(b, squash(v));
    if (d <= Math.max(1, Math.floor(Math.min(b.length, squash(v).length) / 4)) && (best === undefined || d < best.d)) {
      best = { key: v, d };
    }
  }
  return best?.key;
}

function unknownMessage(tool: string, keys: readonly string[], valid: readonly string[]): string {
  const parts = keys.map((k) => {
    const near = didYouMean(k, valid);
    return `Unknown argument "${k}"${near === undefined ? '' : ` - did you mean "${near}"?`}`;
  });
  return `${parts.join(' ')} ${tool} takes: ${valid.length > 0 ? valid.join(', ') : '(no arguments)'}.`;
}

type ObjectSchema = z.ZodObject<z.ZodRawShape>;
const isObjectSchema = (s: unknown): s is ObjectSchema => s instanceof z.ZodObject;

/** The same object schema, refusing keys it does not declare, with a message that helps. */
export function strictSchema(tool: string, schema: ObjectSchema): ObjectSchema {
  const valid = Object.keys(schema.shape);
  return schema.clone({
    ...schema._zod.def,
    catchall: z.never(),
    error: (iss: { code?: string; keys?: string[] }) =>
      iss.code === 'unrecognized_keys' ? unknownMessage(tool, iss.keys ?? [], valid) : undefined,
  } as never) as ObjectSchema;
}

/** `server` with every tool registered through it taking only the arguments it declares. */
export function strictArgs(server: McpServer): McpServer {
  return new Proxy(server, {
    get(target, prop, receiver) {
      if (prop === 'registerTool') {
        return (name: string, config: { inputSchema?: unknown }, cb: unknown) =>
          (target.registerTool as (...a: unknown[]) => unknown)(
            name,
            isObjectSchema(config.inputSchema) ? { ...config, inputSchema: strictSchema(name, config.inputSchema) } : config,
            cb,
          );
      }
      const value = Reflect.get(target, prop, receiver);
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });
}

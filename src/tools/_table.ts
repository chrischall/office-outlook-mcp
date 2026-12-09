/**
 * A table spec rendered as a real HTML <table>.
 *
 * Markdown has no table syntax an email client keeps, and hand-written HTML is
 * what an agent gets wrong. A `table` argument says what the table holds; this
 * renders it with exactly the markup that survives Outlook and Teams: a `<th>`
 * header row (header cells stay bold where body cells lose their bold), links,
 * a text `color`, and `colspan` divider rows. Nothing else is emitted, so the
 * output stays inside the allow-list below.
 *
 * Self-contained on purpose: no mailbox, no client, only zod and the shared
 * HTML escaper. The Teams server's identical spec renders the same way, and the
 * calendar tools can take it for an event body without touching this file.
 *
 * Allow-list of what is ever written:
 *   tags        table, thead, tbody, tr, th, td, a
 *   attributes  style (on table, th, td, a), colspan (td), href (a)
 *   style       border-collapse, border, padding, text-align, color,
 *               background-color
 */
import { z } from 'zod';
import { McpToolError } from '@chrischall/mcp-utils';
import { escapeHtml } from '@chrischall/mcp-utils/rich';

/** A colour a person would write: #rgb, #rrggbb (with optional alpha), a plain name, or a simple rgb()/rgba(). */
const COLOR = /^(#[0-9a-f]{3,4}|#[0-9a-f]{6}|#[0-9a-f]{8}|[a-z]{3,20}|rgba?\(\s*\d{1,3}\s*,\s*\d{1,3}\s*,\s*\d{1,3}\s*(,\s*(0|1|0?\.\d+)\s*)?\))$/i;

const colorSchema = z
  .string()
  .min(1)
  .describe('A CSS colour: "#c00000", "red" or "rgb(192,0,0)"');

const cellSchema = z.union([
  z.string(),
  z.object({
    text: z.string().describe('Cell text'),
    href: z.string().min(1).optional().describe('Make the text a link (http, https or mailto)'),
    color: colorSchema.optional().describe('Text colour'),
  }),
]);

/** The `table` argument, shared by every tool that writes a message body. */
export const tableParam = z
  .object({
    headers: z.array(z.string()).min(1).max(30).describe('Column headings, rendered as a <th> header row'),
    rows: z.array(z.array(cellSchema).max(30)).max(500).describe('Body rows: each cell is a string or {text, href?, color?}'),
    colspanRows: z
      .array(
        z.object({
          afterRow: z.number().int().min(0).describe('Place it after this many body rows (0 = before the first row)'),
          text: z.string().describe('Text spanning every column, e.g. a "cut line" divider'),
          color: colorSchema.optional().describe('Text colour'),
        }),
      )
      .max(100)
      .optional()
      .describe('Full-width rows between body rows (a divider, a subtotal)'),
  })
  .optional()
  .describe(
    'A table appended after the body, rendered as a real HTML <table> with a <th> header row: {headers, rows, colspanRows?}. Forces an HTML body; `body` still goes above it.',
  );

export type TableSpec = NonNullable<z.infer<typeof tableParam>>;

function colorStyle(color: string | undefined, where: string): string {
  if (color === undefined) return '';
  if (!COLOR.test(color.trim())) {
    throw new McpToolError(`${where}: "${color}" is not a colour.`, {
      hint: 'Use a name ("red"), a hex value ("#c00000") or rgb(192,0,0).',
    });
  }
  return `color:${color.trim()};`;
}

function safeHref(href: string, where: string): string {
  if (!/^(https?:\/\/|mailto:)/i.test(href.trim())) {
    throw new McpToolError(`${where}: link "${href}" is not http(s) or mailto.`, {
      hint: 'Links in a table may go only to http, https or mailto addresses.',
    });
  }
  return escapeHtml(href.trim());
}

const CELL = 'border:1px solid #cccccc;padding:4px 8px;';

function cellHtml(cell: z.infer<typeof cellSchema>, where: string): string {
  const { text, href, color } = typeof cell === 'string' ? { text: cell, href: undefined, color: undefined } : cell;
  const style = `${CELL}${colorStyle(color, where)}`;
  const inner = escapeHtml(text).replace(/\r?\n/g, '<br>');
  const body =
    href === undefined
      ? inner
      : `<a href="${safeHref(href, where)}"${color === undefined ? '' : ` style="${colorStyle(color, where)}"`}>${inner}</a>`;
  return `<td style="${style}">${body}</td>`;
}

/** The table as HTML, ready to append to a message body. */
export function renderTable(spec: TableSpec): string {
  const cols = spec.headers.length;
  const head = spec.headers
    .map((h) => `<th style="${CELL}background-color:#f2f2f2;text-align:left;">${escapeHtml(h)}</th>`)
    .join('');
  const dividers = new Map<number, string[]>();
  for (const [i, d] of (spec.colspanRows ?? []).entries()) {
    if (d.afterRow > spec.rows.length) {
      throw new McpToolError(`table.colspanRows[${i}]: afterRow ${d.afterRow} is past the last row (${spec.rows.length} rows).`, {
        hint: 'afterRow counts body rows above the divider: 0 puts it first, the row count puts it last.',
      });
    }
    const style = `${CELL}${colorStyle(d.color, `table.colspanRows[${i}]`)}`;
    const row = `<tr><td colspan="${cols}" style="${style}">${escapeHtml(d.text).replace(/\r?\n/g, '<br>')}</td></tr>`;
    dividers.set(d.afterRow, [...(dividers.get(d.afterRow) ?? []), row]);
  }
  const body: string[] = [...(dividers.get(0) ?? [])];
  for (const [r, row] of spec.rows.entries()) {
    if (row.length > cols) {
      throw new McpToolError(`table.rows[${r}] has ${row.length} cells but there are ${cols} headers.`, {
        hint: 'Every row needs at most as many cells as there are headers (shorter rows are padded).',
      });
    }
    const cells = row.map((c, i) => cellHtml(c, `table.rows[${r}][${i}]`));
    while (cells.length < cols) cells.push(`<td style="${CELL}"></td>`);
    body.push(`<tr>${cells.join('')}</tr>`, ...(dividers.get(r + 1) ?? []));
  }
  return (
    '<table style="border-collapse:collapse;">' +
    `<thead><tr>${head}</tr></thead><tbody>${body.join('')}</tbody></table>`
  );
}

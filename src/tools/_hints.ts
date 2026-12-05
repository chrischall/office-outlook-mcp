/**
 * Context-group hints, published on each tool as `_meta.mint` (mcp-host's
 * `mintHintSchema`, spec 2026-11-03 D4). Inert data to any other client: a
 * host that does not read them sees an extra `_meta` key.
 *
 * The contract (types, vocabulary, limits) lives in `@chrischall/mcp-utils/mint`;
 * the `view: "brief"` rung the canonical reads answer a group's question in is
 * mcp-utils' `briefLine` / `briefDate` / `briefResult` / `briefViewParam`.
 * Only the Outlook-specific bits are here. No tool names a `subject`: one
 * signed-in mailbox has no listable set of subjects to fan out over.
 */
import { mintMeta } from '@chrischall/mcp-utils/mint';

/** `_meta` for an Outlook tool: every tool here is in the `work` group. */
export const workMeta = mintMeta('work');

/** What a brief line's title reads as when the item has no subject. */
export const BRIEF_UNTITLED = '(no subject)';

/** `NotStarted` → `not started`, `TentativelyAccepted` → `tentatively accepted`. */
export function spaced(value: string): string {
  return value.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase();
}

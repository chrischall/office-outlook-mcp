import { beforeAll, describe, expect, it } from 'vitest';
import { annotationProblems, listRegisteredTools } from '@chrischall/mcp-utils/test';
import { registrars } from './_registrars.js';

/**
 * The fleet annotation rules (explicit boolean readOnlyHint/openWorldHint, an
 * explicit destructiveHint on every write, no destructive or non-idempotent
 * read) come from the mcp-utils kit, read off the served `tools/list`. What
 * stays here is this server's own: every tool talks to Outlook, so all are
 * open-world, and the per-write classification by the inverse test.
 */
type Ann = { readOnlyHint?: unknown; destructiveHint?: unknown; idempotentHint?: unknown; openWorldHint?: unknown };

let annotations: Record<string, Ann | undefined>;
beforeAll(async () => {
  const tools = await listRegisteredTools(registrars());
  annotations = Object.fromEntries(tools.map((t) => [t.name, t.annotations as Ann | undefined]));
});
const registeredAnnotations = () => annotations;

describe('tool annotations', () => {
  it('follows the fleet annotation rules on every served tool', async () => {
    expect(annotationProblems(await listRegisteredTools(registrars()))).toEqual([]);
  });

  it('covers the full surface (guards against a registrar being dropped here)', () => {
    expect(Object.keys(registeredAnnotations())).toHaveLength(45);
  });

  it('follows the list/get naming rule: the renamed tools have no aliases', () => {
    // list_* returns a collection, get_* one item or a single view. The old
    // names were removed outright (breaking), so neither may still register.
    const names = Object.keys(registeredAnnotations());
    expect(names).toContain('outlook_list_unread_messages');
    expect(names).toContain('outlook_send_message');
    expect(names.filter((n) => ['outlook_get' + '_unread', 'outlook_send' + '_mail'].includes(n))).toEqual([]);
  });

  it('marks every tool open-world: each one calls the Outlook API', () => {
    const closed = Object.entries(registeredAnnotations())
      .filter(([, a]) => a?.openWorldHint !== true)
      .map(([name]) => name);
    expect(closed).toEqual([]);
  });

  it('classifies each write by the inverse test', () => {
    const ann = registeredAnnotations();
    const destructive = (name: string) => ann[name]?.destructiveHint;
    // Reach another person: mail, invitations and updated invitations cannot be unsent.
    expect(destructive('outlook_send_message')).toBe(true);
    expect(destructive('outlook_create_event')).toBe(true);
    expect(destructive('outlook_update_event')).toBe(true);
    expect(destructive('outlook_reply')).toBe(true);
    // Nothing restores a deleted event, and attendees are sent a cancellation.
    expect(destructive('outlook_delete_event')).toBe(true);
    // A draft reaches nobody and only adds to Drafts (as outlook_reply draftOnly does).
    expect(destructive('outlook_create_draft')).toBe(false);
    expect(ann['outlook_create_draft']?.idempotentHint).not.toBe(true);
    // Self-inverse: mark_read(isRead: !x) and move_message back to the old folder.
    expect(destructive('outlook_mark_read')).toBe(false);
    expect(destructive('outlook_move_message')).toBe(false);
    expect(destructive('outlook_move_messages')).toBe(false);
    // Flag, categories and read state can each be set back to what they were.
    expect(destructive('outlook_update_message')).toBe(false);
    // A response can be changed by responding again; nothing is deleted.
    expect(destructive('outlook_respond_to_invite')).toBe(false);
    // An empty new folder is removed again; a rename or move is undone by another.
    expect(destructive('outlook_create_folder')).toBe(false);
    expect(destructive('outlook_update_folder')).toBe(false);
    // Deleting a folder takes its mail and subfolders with it.
    expect(destructive('outlook_delete_folder')).toBe(true);
    // Editing a draft overwrites text that is kept nowhere else.
    expect(destructive('outlook_update_draft')).toBe(true);
    // Sending a draft reaches its recipients and cannot be unsent.
    expect(destructive('outlook_send_draft')).toBe(true);
  });
});

/**
 * An attached Outlook item — a forwarded email, event or contact — as a file.
 *
 * An ItemAttachment has no ContentBytes. Its `/$value` is the item's own
 * export: MIME for an email (saved as .eml), iCalendar for an event (.ics),
 * vCard for a contact (.vcf). Where that cannot be had, the item itself is
 * read with `$expand=Microsoft.OutlookServices.ItemAttachment/Item` and saved
 * as JSON. An attached email's own attachments stay inside its MIME: nothing
 * here recurses into them.
 */
import { currentCallSignal, errorKindOf } from '@chrischall/mcp-utils';
import { isCredentialFailure, type OutlookClient } from '../client.js';

export type ItemFormat = 'eml' | 'ics' | 'vcf' | 'json';
export type ItemType = 'message' | 'event' | 'contact' | 'item';

export interface ItemAttachmentFile {
  bytes: Buffer;
  format: ItemFormat;
  itemType: ItemType;
  contentType: string;
}

/** The item is over the byte cap: neither its raw content nor its JSON is kept. */
export class ItemTooLargeError extends Error {}

const CONTENT_TYPE: Record<ItemFormat, string> = {
  eml: 'message/rfc822',
  ics: 'text/calendar',
  vcf: 'text/vcard',
  json: 'application/json',
};

const ITEM_EXPAND = 'Microsoft.OutlookServices.ItemAttachment/Item';

interface FetchOptions {
  maxBytes: number;
  /** Wraps each request (the export's 429 retry and stop checks). */
  call?: <T>(fn: () => Promise<T>) => Promise<T>;
  /** An error that must end the whole operation, not fall back or be recorded. */
  isFatal?: (e: unknown) => boolean;
}

const defaultFatal = (e: unknown) => isCredentialFailure(e) || currentCallSignal()?.aborted === true;

/** What the raw body is, from its Content-Type and (when that is generic) its first bytes. */
function classify(bytes: Uint8Array, contentType: string | null): Exclude<ItemFormat, 'json'> | undefined {
  const ct = (contentType ?? '').toLowerCase();
  if (bytes.length === 0 || /json/.test(ct)) return undefined;
  const head = Buffer.from(bytes.subarray(0, 2048)).toString('latin1').replace(/^﻿|^ï»¿/, '').trimStart();
  if (/calendar/.test(ct) || /^BEGIN:VCALENDAR/i.test(head)) return 'ics';
  if (/vcard|directory/.test(ct) || /^BEGIN:VCARD/i.test(head)) return 'vcf';
  // A MIME message: labelled as one, or opening with a header line.
  if (/message\/rfc822/.test(ct) || /^[A-Za-z0-9-]+:[ \t]/.test(head)) return 'eml';
  return undefined;
}

const TYPE_OF: Record<Exclude<ItemFormat, 'json'>, ItemType> = { eml: 'message', ics: 'event', vcf: 'contact' };

function itemTypeOf(odataType: unknown): ItemType {
  const t = typeof odataType === 'string' ? odataType : '';
  if (/(Message|MeetingMessage|EventMessage\w*)$/i.test(t)) return 'message';
  if (/Event$/i.test(t)) return 'event';
  if (/Contact$/i.test(t)) return 'contact';
  return 'item';
}

const short = (e: unknown) => (e instanceof Error ? e.message : String(e));

/**
 * Fetch the attached item at `path` (`…/attachments/{id}`). Throws
 * {@link ItemTooLargeError} over `maxBytes`, a fatal error as it came, and
 * otherwise an Error naming why neither form could be had.
 */
export async function fetchItemAttachment(
  client: OutlookClient,
  path: string,
  opts: FetchOptions,
): Promise<ItemAttachmentFile> {
  const call = opts.call ?? (<T>(fn: () => Promise<T>) => fn());
  const isFatal = opts.isFatal ?? defaultFatal;
  let rawWhy: string;
  try {
    const raw = await call(() => client.getRaw(`${path}/$value`, { maxBytes: opts.maxBytes }));
    const format = classify(raw.bytes, raw.contentType);
    if (format) {
      return {
        bytes: Buffer.from(raw.bytes),
        format,
        itemType: TYPE_OF[format],
        contentType: CONTENT_TYPE[format],
      };
    }
    rawWhy = `its raw content was not MIME, iCalendar or vCard (${raw.contentType ?? 'no content type'})`;
  } catch (e) {
    if (isFatal(e)) throw e;
    if (errorKindOf(e) === 'too_large') throw new ItemTooLargeError('over the cap');
    rawWhy = short(e);
  }

  let item: unknown;
  try {
    const full = await call(() =>
      client.get<{ Item?: unknown }>(path, { query: { $expand: ITEM_EXPAND } }),
    );
    item = full?.Item;
  } catch (e) {
    if (isFatal(e)) throw e;
    throw new Error(`attached Outlook item could not be saved: ${rawWhy}; reading it as JSON also failed: ${short(e)}`);
  }
  if (item === null || typeof item !== 'object') {
    throw new Error(`attached Outlook item could not be saved: ${rawWhy}; Outlook returned no item to save as JSON`);
  }
  const bytes = Buffer.from(JSON.stringify(item, null, 2) + '\n', 'utf8');
  if (bytes.length > opts.maxBytes) throw new ItemTooLargeError('over the cap');
  return {
    bytes,
    format: 'json',
    itemType: itemTypeOf((item as Record<string, unknown>)['@odata.type']),
    contentType: CONTENT_TYPE.json,
  };
}

/** `<name>.<ext>` from the attachment's name (the item's subject), unless it already ends so. */
export function itemFileName(name: string | undefined, format: ItemFormat): string {
  const base = (name ?? '').trim() || 'attached-item';
  return base.toLowerCase().endsWith(`.${format}`) ? base : `${base}.${format}`;
}

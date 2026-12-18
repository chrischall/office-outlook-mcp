/**
 * Mail search queries: what a caller may write, checked before it is sent.
 *
 * Outlook does not report a search operator it does not know: the word simply
 * searches as text, so `sender_name:ann` would come back as "no such mail".
 * `parseKql` therefore names the operators it accepts and refuses the rest,
 * and quotes what only LOOKS like an operator (a URL, `10:30`) so Outlook
 * reads it as text too.
 *
 * Sources: the archived Outlook REST v2.0 reference and Microsoft Graph's
 * `$search` page for the properties, Microsoft's KQL reference for the syntax.
 * See docs/OUTLOOK-API.md for which of it has been seen live.
 */
import { McpToolError } from '@chrischall/mcp-utils';
import { parseTime } from './_paging.js';
import { didYouMean } from './_strict.js';

const TEXT_PROPS = ['from', 'to', 'cc', 'bcc', 'participants', 'recipients', 'sender', 'subject', 'body', 'attachment', 'category', 'kind', 'has'];
const DATE_PROPS = ['received', 'sent'];
const FLAG_PROPS = ['hasattachment', 'hasattachments'];
const PROPS = [...TEXT_PROPS, ...DATE_PROPS, ...FLAG_PROPS, 'importance', 'size'];

/** The operators `query` takes, for the tool's description and its errors. */
export const OPERATORS =
  'from:, to:, cc:, bcc:, participants:, recipients:, sender:, subject:, body:, attachment:, category:, kind:, has:, ' +
  'hasattachment:true|false, importance:low|medium|high, received and sent (: = < > <= >=, or a..b), size';

/** Prefixes that make a word a link or address, not a property restriction. */
const SCHEMES = new Set(['http', 'https', 'ftp', 'file', 'mailto', 'tel', 'sip', 'cid', 'urn', 'data']);
const DATE_WORDS = /^(today|yesterday|(this|last) (week|month|year))$/i;
const BOOLEANS = new Set(['AND', 'OR', 'NOT']);
/** A value that needs no quotes: nothing in it can be read as syntax. */
const PLAIN = /^[\p{L}\p{N}_][\p{L}\p{N}_.@'-]*$/u;

const QUOTE_HINT = 'To search for it as text, put it in double quotes. Operators: ';

function refuse(message: string, hint = `${QUOTE_HINT}${OPERATORS}.`): never {
  throw new McpToolError(message, { hint });
}

const phrase = (text: string): string => `"${text.replace(/["\s]+/g, ' ').trim()}"`;

/**
 * `name:value` for a value that came in as its own argument. Anything but a
 * plain word is quoted, and KQL has no escape for a double quote inside
 * quotes, so those become spaces: the value cannot leave its own property.
 */
export function restriction(name: string, value: string): string {
  const v = value.replace(/["\s\p{Cc}]+/gu, ' ').trim();
  if (!/[\p{L}\p{N}]/u.test(v)) {
    throw new McpToolError(`\`${name}\` has no letters or digits to search for: ${value}`);
  }
  return `${name}:${PLAIN.test(v) && !/^(AND|OR|NOT|O?NEAR|WORDS|XRANK)$/.test(v) ? v : `"${v}"`}`;
}

/** A finished KQL string as the `$search` value: wrapped in quotes, with those inside escaped. */
export const searchParam = (kql: string): string => `"${kql.replace(/[\\"]/g, '\\$&')}"`;

function isDate(v: string): boolean {
  if (DATE_WORDS.test(v)) return true;
  const us = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(v);
  return parseTime(us ? `${us[3]}-${us[1]!.padStart(2, '0')}-${us[2]!.padStart(2, '0')}` : v) !== undefined;
}

/** Refuse a value its property cannot hold. */
function checkValue(name: string, op: string, value: string): void {
  const prop = name.toLowerCase();
  const said = `${name}${op}${value}`;
  if (DATE_PROPS.includes(prop)) {
    if (!value.split('..').every(isDate) || value.split('..').length > 2) {
      refuse(`"${said}" does not give a date Outlook can read.`, 'Use YYYY-MM-DD (or MM/DD/YYYY), a range a..b, today, yesterday or "last week"; or pass the `since` and `until` arguments.');
    }
    return;
  }
  if (prop === 'size') {
    if (!/^\d+(\.\.\d+)?$/.test(value)) refuse(`"${said}" needs a size in bytes, e.g. size>1000000 or size:1..500000.`);
    return;
  }
  if (op !== ':' && op !== '=') refuse(`"${said}": ${op} works only with received, sent and size; use ${name}: here.`);
  if (FLAG_PROPS.includes(prop) && !/^(true|false)$/i.test(value)) refuse(`"${said}" must be true or false.`);
  if (prop === 'importance' && !/^(low|medium|high)$/i.test(value)) refuse(`"${said}" must be low, medium or high.`);
}

export interface ParsedQuery {
  /** The query to send, with everything that only looks like an operator quoted. */
  kql: string;
  /** Whether it is a single term, which needs no parentheses beside others. */
  single: boolean;
  /** Lower-cased words and phrases a hit's text can be ranked by (negated ones left out). */
  terms: string[];
}

type Token = { text: string; kind: 'open' | 'close' | 'bool' | 'term' };

/** Check a caller's query and normalise it. Throws a tool error naming what is wrong. */
export function parseKql(raw: string): ParsedQuery {
  const q = raw.replace(/[“”]/g, '"').replace(/[\s\p{Cc}]+/gu, ' ').trim();
  const tokens: Token[] = [];
  const terms: string[] = [];
  let depth = 0;
  let i = 0;
  let negated = false;

  const term = (text: string, rankBy?: string): void => {
    tokens.push({ text, kind: 'term' });
    const t = rankBy?.replace(/\*$/, '').toLowerCase().trim();
    if (t && !negated) terms.push(t);
    negated = false;
  };
  const open = (text: string): void => {
    tokens.push({ text, kind: 'open' });
    depth++;
    negated = false;
  };
  /** The quoted phrase starting at `i`, quotes included. */
  const readPhrase = (): string => {
    const end = q.indexOf('"', i + 1);
    if (end < 0) refuse('The query has a double quote that is never closed.', 'Close the quote, or remove it.');
    const body = phrase(q.slice(i + 1, end));
    if (!/[\p{L}\p{N}]/u.test(body)) refuse('The query has an empty quoted phrase.', 'Put words between the quotes, or remove them.');
    i = end + 1;
    return body;
  };

  while (i < q.length) {
    const c = q[i]!;
    if (c === ' ') { i++; continue; }
    if (c === '(') { open('('); i++; continue; }
    if (c === ')') {
      if (--depth < 0) refuse('The query has a ")" with no "(": the parentheses do not match.', 'Balance the parentheses, or quote the text they are in.');
      tokens.push({ text: ')', kind: 'close' });
      i++;
      continue;
    }
    // + and - in front of a term include and exclude it.
    const sign = /^[+-](?=["(\p{L}\p{N}])/u.exec(q.slice(i))?.[0] ?? '';
    if (sign) {
      i++;
      if (sign === '-') negated = true;
      if (q[i] === '(') { open(`${sign}(`); i++; continue; }
    }
    if (q[i] === '"') {
      const p = readPhrase();
      const star = q[i] === '*' ? '*' : '';
      i += star.length;
      term(sign + p + star, p.slice(1, -1));
      continue;
    }

    const rest = q.slice(i);
    const url = /^[a-z][a-z0-9+.-]*:\/\/\S*/i.exec(rest)?.[0];
    if (url !== undefined) {
      i += url.length;
      term(sign + phrase(url), url);
      continue;
    }
    const word = /^[^\s()"]+/.exec(rest)?.[0] ?? '';
    i += word.length;
    const glued = q[i] === '(' || q[i] === '"' ? q[i] : undefined;

    const m = /^([a-z][\w-]*)(:|<>|<=|>=|=|<|>)(.*)$/i.exec(word);
    if (m) {
      const [, name, op, value] = m as unknown as [string, string, string, string];
      if (PROPS.includes(name.toLowerCase())) {
        const text = ['subject', 'body'].includes(name.toLowerCase());
        if (value === '' && glued === '"') {
          const p = readPhrase();
          checkValue(name, op, p.slice(1, -1));
          term(`${sign}${name}${op}${p}`, text ? p.slice(1, -1) : undefined);
        } else if (value === '' && glued === '(' && TEXT_PROPS.includes(name.toLowerCase())) {
          open(`${sign}${name}${op}(`);
          i++;
        } else if (value === '') {
          refuse(`"${name}${op}" has no value: there must be no space after it.`, `Write ${name}${op}value, or ${name}${op}"two words".`);
        } else if (glued !== undefined) {
          refuse(`"${word}${glued}" is ambiguous: put the value of ${name}${op} in double quotes.`);
        } else {
          checkValue(name, op, value);
          const plain = !TEXT_PROPS.includes(name.toLowerCase()) || !/[:=<>]/.test(value);
          term(`${sign}${name}${op}${plain ? value : phrase(value)}`, text ? value : undefined);
        }
        continue;
      }
      // "Re: budget" is prose, "C:\x" a path, "mailto:" a link: text, all of them.
      if (op === ':' && value === '' && glued === undefined) {
        term(sign + (PLAIN.test(name) && !BOOLEANS.has(name) ? name : phrase(name)), name);
        continue;
      }
      if (!(op === ':' && (name.length === 1 || SCHEMES.has(name.toLowerCase())))) {
        const near = /^is_?read$/i.test(name) ? undefined : didYouMean(name, PROPS);
        refuse(
          `Unknown search operator "${name}${op}" in the query.` +
            (near ? ` Did you mean "${near}:"?` : /^is_?read$/i.test(name) ? ' For unread mail use the `unreadOnly` argument (not with a text search).' : ''),
        );
      }
    }
    const last = tokens[tokens.length - 1]?.text.toLowerCase();
    if (/^(:|=|<|>)/.test(word) && last !== undefined && PROPS.includes(last)) {
      refuse(`"${last} ${word}" is not an operator: there must be no space around ${word}.`, `Write it as ${last}${word}value.`);
    }
    if (sign === '' && BOOLEANS.has(word)) {
      tokens.push({ text: word, kind: 'bool' });
      if (word === 'NOT') negated = true;
      continue;
    }
    if (glued === '(' && /^(O?NEAR|WORDS|XRANK)$/.test(word)) {
      refuse(`${word}(…) is not supported in a mail search here.`);
    }
    // Punctuation on its own matches nothing and could be read as an operator.
    if (!/[\p{L}\p{N}]/u.test(word)) continue;
    term(sign + (/[:=<>\\]/.test(word) ? phrase(word) : word), word);
  }

  if (depth > 0) refuse('The query has a "(" that is never closed: the parentheses do not match.', 'Balance the parentheses, or quote the text they are in.');
  if (!tokens.length) refuse('The query has no words to search for.');
  tokens.forEach((t, n) => {
    const prev = tokens[n - 1];
    const next = tokens[n + 1];
    if (t.kind === 'open' && next?.kind === 'close') refuse('The query has empty parentheses.', 'Remove them, or put a condition inside.');
    if (t.kind !== 'bool') return;
    const needsLeft = t.text !== 'NOT' && (prev === undefined || prev.kind === 'open' || prev.kind === 'bool');
    const needsRight = next === undefined || next.kind === 'close' || (next.kind === 'bool' && next.text !== 'NOT');
    if (needsLeft || needsRight) {
      refuse(`${t.text} needs a term ${needsRight ? 'after' : 'before'} it.`, `Uppercase AND, OR and NOT are operators; write "${t.text}" in double quotes to search for the word.`);
    }
  });

  let kql = '';
  for (const t of tokens) kql += (kql === '' || kql.endsWith('(') || t.kind === 'close' ? '' : ' ') + t.text;
  return { kql, single: tokens.length === 1, terms: [...new Set(terms)] };
}

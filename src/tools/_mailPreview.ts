import { MAX_RECIPIENTS } from '../view.js';

/** Who a mail goes to, as plain addresses. */
export interface MailPeople {
  to?: string[];
  cc?: string[];
  bcc?: string[];
}

/** The first {@link MAX_RECIPIENTS} of `list`, with how many more there are. */
function line(list: string[]): string {
  const more = list.length - MAX_RECIPIENTS;
  return more > 0 ? `${list.slice(0, MAX_RECIPIENTS).join(', ')} and ${more.toLocaleString('en-US')} more` : list.join(', ');
}

/** Everyone a mail goes to, in one line for a confirmation's summary. */
export function everyone({ to = [], cc = [], bcc = [] }: MailPeople): string {
  return line([...to, ...cc.map((c) => `cc ${c}`), ...bcc.map((b) => `bcc ${b}`)]) || '(no recipients)';
}

/**
 * The people and the subject as flat preview fields. A client that reads a
 * confirmation aloud, or draws it on a card, shows the top-level fields before
 * `willSend`, where the addresses are three levels down. An empty line is left
 * out; `willSend` still holds what is sent, uncapped.
 */
export function mailFields({ to, cc, bcc }: MailPeople, subject: string): Record<string, string> {
  return {
    ...(to?.length ? { to: line(to) } : {}),
    ...(cc?.length ? { cc: line(cc) } : {}),
    ...(bcc?.length ? { bcc: line(bcc) } : {}),
    subject,
  };
}

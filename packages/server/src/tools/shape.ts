import * as z from 'zod/v4';

/** A recipient as Graph writes it. */
export interface GraphRecipient {
  emailAddress?: { name?: string | null; address?: string | null } | null;
}

/** `Name <address>`, or just the address when the name says nothing more. */
export function person(recipient: GraphRecipient | null | undefined): string | undefined {
  // An empty name or address is no name or address.
  const name = recipient?.emailAddress?.name?.trim() ?? '';
  const address = recipient?.emailAddress?.address?.trim() ?? '';
  if (address === '') return name === '' ? undefined : name;
  return name && name.toLowerCase() !== address.toLowerCase() ? `${name} <${address}>` : address;
}

export const people = (list: GraphRecipient[] | null | undefined): string[] | undefined => {
  const out = (list ?? []).map(person).filter((p): p is string => p !== undefined);
  return out.length > 0 ? out : undefined;
};

const ADDRESS = /^[^\s@<>]+@[^\s@<>]+$/;
const NAMED = /^\s*"?([^"<]*?)"?\s*<([^<>]+)>\s*$/;

/** A recipient as the tools write it to Graph. */
export interface Recipient {
  emailAddress: { address: string; name?: string };
}

/** Reads `a@b.c` or `Name <a@b.c>` into a Graph recipient; undefined when it is neither. */
export function parseRecipient(text: string): Recipient | undefined {
  const named = NAMED.exec(text);
  const address = (named?.[2] ?? text).trim();
  if (!ADDRESS.test(address)) return undefined;
  const name = named?.[1]?.trim();
  return { emailAddress: { address, ...(name && { name }) } };
}

/** A recipient argument: `a@b.c` or `Name <a@b.c>`. */
export const recipient = z
  .string()
  .min(3)
  .max(320)
  .refine((text) => parseRecipient(text) !== undefined, 'Expected an email address or "Name <address>"');

export const recipients = (description: string) => z.array(recipient).max(500).describe(description);

/** Recipients that the `recipient` schema has already checked. */
export const recipientList = (list: string[]): Recipient[] =>
  list.flatMap((text) => parseRecipient(text) ?? []);

export const toRecipients = (list: string[] | undefined): Recipient[] | undefined =>
  list && recipientList(list);

/** Drops what says nothing (undefined, null, empty strings and lists) so results stay short. */
export function compact<T extends Record<string, unknown>>(value: T): Partial<T> {
  return Object.fromEntries(
    Object.entries(value).filter(
      ([, v]) => !(v === undefined || v === null || v === '' || (Array.isArray(v) && v.length === 0)),
    ),
  ) as Partial<T>;
}

/** The lists that were given, empty ones included: a list given replaces the old one, so `[]` clears it. */
export function keptLists<T extends Record<string, unknown[] | undefined>>(lists: T): Partial<T> {
  return Object.fromEntries(Object.entries(lists).filter(([, v]) => v !== undefined)) as Partial<T>;
}

/** Collapses the blank lines and trailing spaces Outlook's text conversion leaves behind. */
export function tidyText(text: string): string {
  return text
    .replace(/\r\n?/g, '\n')
    .replace(/[ \t\u00a0]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** A page of a long text: `offset` and `max_chars`, and where to go on. */
export function page(text: string, offset: number, maxChars: number) {
  const slice = text.slice(offset, offset + maxChars);
  const end = offset + slice.length;
  return { text: slice, total_chars: text.length, next_offset: end < text.length ? end : null };
}

/** The body of a message or event as a tool argument. */
export const bodyType = z
  .enum(['text', 'html'])
  .default('text')
  .describe('format of `body`: text (default) or html');

export const graphBody = (content: string, type: 'text' | 'html') => ({
  contentType: type === 'html' ? 'HTML' : 'Text',
  content,
});

/** An item id copied from another tool's output. */
export const itemId = (from: string) =>
  z
    .string()
    .min(1)
    .max(1024)
    .refine((id) => !/^\.+$/.test(id), 'Not an id')
    .describe(`\`id\` from ${from}`);

/** Escapes a value for a single-quoted OData string literal. */
export const odataString = (value: string): string => `'${value.replaceAll("'", "''")}'`;

/** Shared state and helpers for the mock Microsoft Graph server. */
import { randomBytes } from 'node:crypto';
import type { Mailbox, MockUser, PendingCode } from './types.ts';

export const LOGIN_HOST = 'login.microsoftonline.com';
export const GRAPH_HOST = 'graph.microsoft.com';

export const USERS: MockUser[] = [
  { name: 'Alice Example', email: 'alice@contoso.com' },
  { name: 'Bob Builder', email: 'bob@contoso.com' },
];

export const token = (prefix: string): string => `${prefix}-${randomBytes(12).toString('hex')}`;
export const addr = (email: string, name?: string) => ({
  emailAddress: { address: email, ...(name && { name }) },
});
export const graphError = (status: number, code: string, message: string): Response =>
  Response.json({ error: { code, message } }, { status });
export const aadError = (error: string, description: string): Response =>
  Response.json({ error, error_description: description }, { status: 400 });
export const textOf = (html: string): string => html.replace(/<[^>]+>/g, '').trim();

// Mutable state, reset between scenario files.
export const access = new Map<string, MockUser>();
export const refresh = new Map<string, MockUser>();
export const codes = new Map<string, PendingCode>();
export const devices = new Map<string, MockUser | null>();
export const mailboxes = new Map<string, Mailbox>();

let nextId = 1;

export function nextIdValue(): number {
  return nextId++;
}

export function resetState(seedFn: (user: MockUser) => Mailbox): void {
  access.clear();
  refresh.clear();
  codes.clear();
  devices.clear();
  mailboxes.clear();
  for (const u of USERS) mailboxes.set(u.email, seedFn(u));
  nextId = 1;
}

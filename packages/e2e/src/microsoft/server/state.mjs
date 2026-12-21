// Shared state and helpers for the mock Microsoft Graph server.
import { randomBytes } from 'node:crypto';

export const LOGIN_HOST = 'login.microsoftonline.com';
export const GRAPH_HOST = 'graph.microsoft.com';

export const USERS = [
  { name: 'Alice Example', email: 'alice@contoso.com' },
  { name: 'Bob Builder', email: 'bob@contoso.com' },
];

export const token = (prefix) => `${prefix}-${randomBytes(12).toString('hex')}`;
export const addr = (email, name) => ({ emailAddress: { address: email, ...(name && { name }) } });
export const graphError = (status, code, message) =>
  Response.json({ error: { code, message } }, { status });
export const aadError = (error, description) =>
  Response.json({ error, error_description: description }, { status: 400 });
export const textOf = (html) => html.replace(/<[^>]+>/g, '').trim();

// Mutable state, reset between scenario files.
export const access = new Map();
export const refresh = new Map();
export const codes = new Map();
export const devices = new Map();
export const mailboxes = new Map();
export let nextId = 1;

export function setNextId(n) {
  nextId = n;
}

export function nextIdValue() {
  return nextId++;
}

export function resetState(seedFn) {
  access.clear();
  refresh.clear();
  codes.clear();
  devices.clear();
  mailboxes.clear();
  for (const u of USERS) mailboxes.set(u.email, seedFn(u));
  nextId = 1;
}

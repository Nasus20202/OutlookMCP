import * as z from 'zod/v4';

import { type GraphClient, mediaType, seg } from '../microsoft/graph.ts';
import { defineTool, Effect, ToolError } from './define.ts';
import { htmlToText } from './html-text.ts';
import { ToolName } from './names.ts';
import { cursor, fetchPage, type GraphPage, limit, nextCursor } from './paging.ts';
import {
  bodyType,
  compact,
  graphBody,
  type GraphRecipient,
  itemId,
  keptLists,
  odataString,
  page,
  people,
  person,
  recipient,
  recipients,
  tidyText,
  toRecipients,
} from './shape.ts';

/** Outlook's own folder names, which Graph accepts wherever a folder id goes. */
const WELL_KNOWN = 'inbox, drafts, sentitems, deleteditems, archive, junkemail, outbox';
const ALL_MAIL = 'all';

const DEFAULT_CHARS = 20_000;
const MAX_CHARS = 60_000;

const folderId = z
  .string()
  .min(1)
  .max(1024)
  .refine((id) => !/^\.+$/.test(id), 'Not an id');

const textPrefer = (format: 'text' | 'html') => [`outlook.body-content-type="${format}"`];

interface GraphMessage {
  id: string;
  subject?: string | null;
  from?: GraphRecipient | null;
  sender?: GraphRecipient | null;
  toRecipients?: GraphRecipient[];
  ccRecipients?: GraphRecipient[];
  bccRecipients?: GraphRecipient[];
  replyTo?: GraphRecipient[];
  receivedDateTime?: string;
  sentDateTime?: string;
  isRead?: boolean;
  isDraft?: boolean;
  hasAttachments?: boolean;
  importance?: string;
  flag?: { flagStatus?: string; dueDateTime?: { dateTime: string; timeZone: string } | null };
  categories?: string[];
  bodyPreview?: string;
  conversationId?: string;
  parentFolderId?: string;
  webLink?: string;
  body?: { contentType?: string; content?: string };
}

const SUMMARY_FIELDS =
  'id,subject,from,toRecipients,receivedDateTime,isRead,isDraft,hasAttachments,importance,flag,bodyPreview,conversationId';

/** What a listing shows of a message: enough to pick one, with the id get_message takes. */
export function summarize(m: GraphMessage) {
  return compact({
    id: m.id,
    subject: m.subject ?? '(no subject)',
    from: person(m.from),
    to: people(m.toRecipients),
    received: m.receivedDateTime,
    unread: m.isRead === false ? true : undefined,
    draft: m.isDraft ? true : undefined,
    attachments: m.hasAttachments ? true : undefined,
    importance: m.importance && m.importance !== 'normal' ? m.importance : undefined,
    flag: m.flag?.flagStatus && m.flag.flagStatus !== 'notFlagged' ? m.flag.flagStatus : undefined,
    preview: m.bodyPreview?.trim(),
    conversation_id: m.conversationId,
  });
}

/** A short confirmation of a draft or message that was just written. */
const written = (m: GraphMessage, note: string) =>
  compact({
    id: m.id,
    subject: m.subject ?? '',
    to: people(m.toRecipients),
    cc: people(m.ccRecipients),
    web_link: m.webLink,
    note,
  });

const DRAFT_NOTE =
  'Saved in Drafts, not sent. The user can review it in Outlook (web_link); send it with send_draft only when asked.';

/** Path of a folder's messages, or all mail. */
const messagesPath = (folder: string) =>
  folder.toLowerCase() === ALL_MAIL ? '/me/messages' : `/me/mailFolders/${seg(folder)}/messages`;

/** Lists of messages a cursor may lead to. */
const MESSAGE_LISTS = /^\/me\/(?:messages|mailFolders\/[^/]+\/messages)$/;

/** ISO date or date-time. */
const isoTime = z
  .string()
  .refine((t) => !Number.isNaN(Date.parse(t)), 'Expected an ISO 8601 date or date-time')
  .transform((t) => new Date(t).toISOString());

/** A KQL value, quoted when it has spaces or quotes of its own. */
const kql = (value: string) => `"${value.replaceAll('"', '')}"`;

const listMessagesInput = z.object({
  folder_id: folderId
    .default('inbox')
    .describe(
      `\`id\` from list_mail_folders, a well-known name (${WELL_KNOWN}), or "${ALL_MAIL}" for every folder`,
    ),
  search: z
    .string()
    .min(1)
    .max(500)
    .optional()
    .describe(
      'full-text search (KQL, as in Outlook\'s search box): words, "exact phrase", from:, to:, subject:, ' +
        'hasattachments:yes. Results come by relevance, not date',
    ),
  from: z.string().min(1).max(320).optional().describe('only mail from this address'),
  unread_only: z.boolean().default(false).describe('only unread mail'),
  since: isoTime.optional().describe('only mail received at or after this time (ISO 8601)'),
  until: isoTime.optional().describe('only mail received before this time (ISO 8601)'),
  limit: limit(25, 100),
  cursor,
});

async function listMessages(graph: GraphClient, input: z.output<typeof listMessagesInput>) {
  const query: Record<string, string | number> = { $select: SUMMARY_FIELDS, $top: input.limit };
  if (input.search !== undefined) {
    // Graph refuses $filter and $orderby together with $search, so the other criteria become KQL.
    if (input.unread_only) throw new ToolError('unread_only cannot be combined with search; leave one out.');
    const terms = [input.search];
    if (input.from) terms.push(`from:${kql(input.from)}`);
    if (input.since) terms.push(`received>=${input.since.slice(0, 10)}`);
    if (input.until) terms.push(`received<=${input.until.slice(0, 10)}`);
    query.$search = `"${terms.join(' ').replaceAll('"', '\\"')}"`;
  } else {
    // Graph wants the $orderby property first in $filter ("InefficientFilter" otherwise), so the date always leads.
    const filters = [`receivedDateTime ge ${input.since ?? '1900-01-01T00:00:00Z'}`];
    if (input.until) filters.push(`receivedDateTime lt ${input.until}`);
    if (input.unread_only) filters.push('isRead eq false');
    if (input.from) filters.push(`from/emailAddress/address eq ${odataString(input.from)}`);
    query.$filter = filters.join(' and ');
    query.$orderby = 'receivedDateTime desc';
  }
  const result = await fetchPage<GraphMessage>(
    graph,
    MESSAGE_LISTS,
    messagesPath(input.folder_id),
    query,
    input.cursor,
  );
  const messages = result.value.map(summarize);
  return compact({
    total: messages.length,
    count: messages.length,
    messages,
    next_cursor: nextCursor(result),
  });
}

interface GraphFolder {
  id: string;
  displayName?: string;
  parentFolderId?: string;
  childFolderCount?: number;
  unreadItemCount?: number;
  totalItemCount?: number;
}

interface GraphAttachment {
  '@odata.type'?: string;
  id: string;
  name?: string;
  contentType?: string | null;
  size?: number;
  isInline?: boolean;
  contentBytes?: string;
  item?: GraphMessage;
}

const attachmentKind = (type: string | undefined) =>
  type?.endsWith('itemAttachment') ? 'item' : type?.endsWith('referenceAttachment') ? 'link' : 'file';

/** Text-like files returned as text by read_attachment; the rest as an image or an embedded file. */
const TEXT_TYPES = /^(?:text\/|application\/(?:json|xml|csv|javascript|x-yaml|ics)|message\/rfc822)/;
const IMAGE_TYPES = /^image\/(?:png|jpeg|gif|webp)$/;
const MAX_ATTACHMENT_BYTES = 10 * 1024 * 1024;

const EXTENSION_TYPES: Record<string, string> = {
  txt: 'text/plain',
  csv: 'text/csv',
  md: 'text/markdown',
  json: 'application/json',
  xml: 'application/xml',
  html: 'text/html',
  htm: 'text/html',
  ics: 'text/calendar',
  eml: 'message/rfc822',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  pdf: 'application/pdf',
};

/** The type to go by: Graph's, unless it only says octet-stream and the name says more. */
function typeOf(name: string, declared: string | null | undefined): string {
  const type = mediaType(declared);
  if (type && type !== 'application/octet-stream') return type;
  const extension = /\.([a-z0-9]+)$/i.exec(name)?.[1]?.toLowerCase() ?? '';
  return EXTENSION_TYPES[extension] ?? (type || 'application/octet-stream');
}

/** `Uint8Array.prototype.toBase64` (ES2026), native in Workers and Node 25+, not in TypeScript's lib yet. */
const toBase64 = (bytes: Uint8Array): string => (bytes as Uint8Array & { toBase64(): string }).toBase64();

const messageBodyInput = {
  subject: z.string().max(998).describe('subject line'),
  body: z.string().max(200_000).describe('message body'),
  body_type: bodyType,
  to: recipients('recipients: "address" or "Name <address>"'),
  cc: recipients('carbon-copy recipients').optional(),
  bcc: recipients('blind-copy recipients').optional(),
  importance: z.enum(['low', 'normal', 'high']).optional().describe('importance flag'),
};

const newMessage = (input: {
  subject?: string | undefined;
  body?: string | undefined;
  body_type: 'text' | 'html';
  to?: string[] | undefined;
  cc?: string[] | undefined;
  bcc?: string[] | undefined;
  importance?: string | undefined;
}) => ({
  ...compact({
    subject: input.subject,
    body: input.body === undefined ? undefined : graphBody(input.body, input.body_type),
    importance: input.importance,
  }),
  ...keptLists({
    toRecipients: toRecipients(input.to),
    ccRecipients: toRecipients(input.cc),
    bccRecipients: toRecipients(input.bcc),
  }),
});

const MESSAGE_FROM = 'list_messages';
const DRAFT_FROM =
  'create_draft, create_reply_draft or create_forward_draft (or list_messages in folder drafts)';

export const MAIL_TOOLS = [
  defineTool({
    name: ToolName.ListMailFolders,
    effect: Effect.Read,
    description:
      'List mail folders with their unread and total counts. Without `parent_id`, the top-level folders ' +
      '(Inbox, Drafts, Sent Items, Archive, and the user’s own); pass a folder’s `id` as `parent_id` to see its ' +
      'subfolders (`child_folder_count` says which have any). The ids go to list_messages and move_message.',
    input: z.object({
      parent_id: folderId
        .optional()
        .describe('`id` of a folder from an earlier call, to list its subfolders'),
    }),
    async run({ graph }, { parent_id }) {
      const path =
        parent_id === undefined ? '/me/mailFolders' : `/me/mailFolders/${seg(parent_id)}/childFolders`;
      const result = await graph.get<GraphPage<GraphFolder>>(path, {
        $top: 250,
        $select: 'id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount',
      });
      const folders = result.value.map((f) =>
        compact({
          id: f.id,
          name: f.displayName,
          unread: f.unreadItemCount,
          total: f.totalItemCount,
          child_folder_count: f.childFolderCount === 0 ? undefined : f.childFolderCount,
        }),
      );
      return { total: folders.length, count: folders.length, folders };
    },
  }),
  defineTool({
    name: ToolName.ListMessages,
    effect: Effect.Read,
    description:
      'List or search messages, newest first: id, subject, sender, recipients, time, a short preview and flags ' +
      '(unread, attachments, importance). Reads the Inbox by default; pick a folder with `folder_id`, or "all". ' +
      'Use `search` to find mail by words, sender or subject anywhere in it, or the filters (`from`, ' +
      '`unread_only`, `since`, `until`) to narrow a folder. Reading a list does not mark anything as read. ' +
      'Pass an `id` to get_message for the full text; `next_cursor` gets the next page.',
    input: listMessagesInput,
    run: ({ graph }, input) => listMessages(graph, input),
  }),
  defineTool({
    name: ToolName.GetMessage,
    effect: Effect.Read,
    description:
      'Read one message: headers (from, to, cc, reply-to, times), flags, categories, its attachments (with ' +
      'the `id` read_attachment takes) and the body, as plain text by default. Does not mark it as read (use ' +
      'update_message for that). Long bodies are paged with `offset` and `next_offset`.',
    input: z.object({
      message_id: itemId(MESSAGE_FROM),
      format: z
        .enum(['text', 'html'])
        .default('text')
        .describe('body as text (default, converted by Outlook) or as the original html'),
      offset: z
        .number()
        .int()
        .min(0)
        .default(0)
        .describe('character of the body to start from (`next_offset`)'),
      max_chars: z
        .number()
        .int()
        .min(500)
        .max(MAX_CHARS)
        .default(DEFAULT_CHARS)
        .describe(`most characters of the body to return (default ${DEFAULT_CHARS})`),
    }),
    async run({ graph }, input) {
      const path = `/me/messages/${seg(input.message_id)}`;
      const m = await graph.get<GraphMessage>(
        path,
        {
          $select:
            'id,subject,from,sender,toRecipients,ccRecipients,bccRecipients,replyTo,receivedDateTime,sentDateTime,' +
            'isRead,isDraft,hasAttachments,importance,flag,categories,conversationId,parentFolderId,webLink,body',
        },
        textPrefer(input.format),
      );
      const attachments = m.hasAttachments
        ? (
            await graph.get<GraphPage<GraphAttachment>>(`${path}/attachments`, {
              $select: 'id,name,contentType,size,isInline',
            })
          ).value.map((a) =>
            compact({
              id: a.id,
              name: a.name,
              kind: attachmentKind(a['@odata.type']),
              content_type: a.contentType ?? undefined,
              size_bytes: a.size,
              inline: a.isInline ? true : undefined,
            }),
          )
        : undefined;
      const content = m.body?.content ?? '';
      const body = page(input.format === 'text' ? tidyText(content) : content, input.offset, input.max_chars);
      const sender = person(m.sender);
      return compact({
        id: m.id,
        subject: m.subject ?? '(no subject)',
        from: person(m.from),
        // Set only when someone sent on behalf of `from`.
        sender: sender !== person(m.from) ? sender : undefined,
        to: people(m.toRecipients),
        cc: people(m.ccRecipients),
        bcc: people(m.bccRecipients),
        reply_to: people(m.replyTo),
        received: m.receivedDateTime,
        sent: m.sentDateTime,
        unread: m.isRead === false ? true : undefined,
        draft: m.isDraft ? true : undefined,
        importance: m.importance && m.importance !== 'normal' ? m.importance : undefined,
        flag: m.flag?.flagStatus && m.flag.flagStatus !== 'notFlagged' ? m.flag.flagStatus : undefined,
        categories: m.categories,
        conversation_id: m.conversationId,
        folder_id: m.parentFolderId,
        web_link: m.webLink,
        attachments,
        body_format: input.format,
        body: body.text,
        body_chars: body.total_chars,
        next_offset: body.next_offset,
      });
    },
  }),
  defineTool({
    name: ToolName.ReadAttachment,
    effect: Effect.Read,
    description:
      'Read an attachment of a message. Text files (txt, csv, json, xml, html, ics) come back as text, paged ' +
      'with `offset`; images as images; an attached email as its headers and text; other files (PDF, Office ' +
      'documents) as an embedded file the client may be able to open. Files up to 10 MB.',
    input: z.object({
      message_id: itemId(MESSAGE_FROM),
      attachment_id: itemId('the `attachments` of get_message'),
      offset: z
        .number()
        .int()
        .min(0)
        .default(0)
        .describe('character to start from, for text (`next_offset`)'),
      max_chars: z
        .number()
        .int()
        .min(500)
        .max(MAX_CHARS)
        .default(DEFAULT_CHARS)
        .describe(`most characters of text to return (default ${DEFAULT_CHARS})`),
    }),
    async run({ graph, logger }, input) {
      const path = `/me/messages/${seg(input.message_id)}/attachments/${seg(input.attachment_id)}`;
      const meta = await graph.get<GraphAttachment>(path, { $select: 'id,name,contentType,size,isInline' });
      const name = meta.name ?? 'attachment';
      const kind = attachmentKind(meta['@odata.type']);
      if (kind === 'link')
        return {
          name,
          kind,
          note: 'This is a link to a file in OneDrive or SharePoint, not a file in the message.',
        };
      if (kind === 'item') {
        const expanded = await graph.get<GraphAttachment>(path, {
          $expand: 'microsoft.graph.itemattachment/item',
        });
        const item = expanded.item ?? { id: '' };
        const content = item.body?.content ?? '';
        const text =
          item.body?.contentType?.toLowerCase() === 'html' ? htmlToText(content) : tidyText(content);
        const body = page(text, input.offset, input.max_chars);
        return compact({
          name,
          kind,
          subject: item.subject ?? undefined,
          from: person(item.from),
          to: people(item.toRecipients),
          sent: item.sentDateTime,
          body: body.text,
          body_chars: body.total_chars,
          next_offset: body.next_offset,
        });
      }
      if ((meta.size ?? 0) > MAX_ATTACHMENT_BYTES)
        throw new ToolError(
          `The attachment is ${meta.size} bytes; files over ${MAX_ATTACHMENT_BYTES} are not read.`,
        );
      const file = await graph.bytes(`${path}/$value`, MAX_ATTACHMENT_BYTES);
      const type = typeOf(name, meta.contentType ?? file.contentType);
      logger.info('attachment read', { mime: type, bytes: file.bytes.byteLength });
      const info = { name, content_type: type, size_bytes: file.bytes.byteLength };
      if (IMAGE_TYPES.test(type))
        return [
          { type: 'image' as const, data: toBase64(file.bytes), mimeType: type },
          { type: 'text' as const, text: JSON.stringify({ ...info, note: 'The image is attached above.' }) },
        ];
      if (TEXT_TYPES.test(type)) {
        const raw = new TextDecoder().decode(file.bytes);
        const text = type === 'text/html' ? htmlToText(raw) : raw;
        const body = page(text, input.offset, input.max_chars);
        return compact({
          ...info,
          text: body.text,
          total_chars: body.total_chars,
          next_offset: body.next_offset,
        });
      }
      return [
        {
          type: 'resource' as const,
          resource: {
            uri: `outlook-attachment:///${encodeURIComponent(name)}`,
            mimeType: type,
            blob: toBase64(file.bytes),
          },
        },
        {
          type: 'text' as const,
          text: JSON.stringify({
            ...info,
            note: 'The file is embedded above. If you cannot open it, tell the user to open it in Outlook.',
          }),
        },
      ];
    },
  }),
  defineTool({
    name: ToolName.CreateDraft,
    effect: Effect.Write,
    description:
      'Write a new email and save it in Drafts without sending. Prefer this over send_message: the user can ' +
      'review and send it in Outlook (`web_link`), or ask you to send it with send_draft. Returns the draft `id`.',
    input: z.object({ ...messageBodyInput, to: messageBodyInput.to.optional() }),
    async run({ graph }, input) {
      return written(
        await graph.request<GraphMessage>('/me/messages', { method: 'POST', body: newMessage(input) }),
        DRAFT_NOTE,
      );
    },
  }),
  defineTool({
    name: ToolName.CreateReplyDraft,
    effect: Effect.Write,
    description:
      'Draft a reply to a message, saved in Drafts and not sent. Outlook fills in the recipients, the "RE:" ' +
      'subject and the quoted original; `comment` is written above the quote. Set `reply_all` to include ' +
      'everyone. Change it with update_draft (setting `body` there replaces the quote too), send it with send_draft.',
    input: z.object({
      message_id: itemId(MESSAGE_FROM),
      comment: z.string().max(200_000).describe('the reply text, placed above the quoted message'),
      reply_all: z.boolean().default(false).describe('reply to the sender and every other recipient'),
    }),
    async run({ graph }, input) {
      const action = input.reply_all ? 'createReplyAll' : 'createReply';
      const draft = await graph.request<GraphMessage>(`/me/messages/${seg(input.message_id)}/${action}`, {
        method: 'POST',
        body: { comment: input.comment },
      });
      return written(draft, DRAFT_NOTE);
    },
  }),
  defineTool({
    name: ToolName.CreateForwardDraft,
    effect: Effect.Write,
    description:
      'Draft a forward of a message, with its attachments, saved in Drafts and not sent. `comment` is written ' +
      'above the forwarded message. Send it with send_draft once the user agrees.',
    input: z.object({
      message_id: itemId(MESSAGE_FROM),
      to: z.array(recipient).min(1).max(500).describe('who to forward to: "address" or "Name <address>"'),
      comment: z.string().max(200_000).default('').describe('text placed above the forwarded message'),
    }),
    async run({ graph }, input) {
      const draft = await graph.request<GraphMessage>(`/me/messages/${seg(input.message_id)}/createForward`, {
        method: 'POST',
        body: { comment: input.comment, toRecipients: toRecipients(input.to) },
      });
      return written(draft, DRAFT_NOTE);
    },
  }),
  defineTool({
    name: ToolName.UpdateDraft,
    effect: Effect.Write,
    description:
      'Change a draft: its subject, body or recipients. Only the fields given change; a list given replaces the ' +
      'old list. Setting `body` replaces the whole body, including any quoted message of a reply.',
    input: z.object({
      draft_id: itemId(DRAFT_FROM),
      subject: messageBodyInput.subject.optional(),
      body: messageBodyInput.body.optional(),
      body_type: bodyType,
      to: messageBodyInput.to.optional(),
      cc: messageBodyInput.cc,
      bcc: messageBodyInput.bcc,
      importance: messageBodyInput.importance,
    }),
    async run({ graph }, { draft_id, ...input }) {
      const changes = newMessage(input);
      if (Object.keys(changes).length === 0)
        throw new ToolError('Nothing to change: give at least one field.');
      const draft = await graph.request<GraphMessage>(`/me/messages/${seg(draft_id)}`, {
        method: 'PATCH',
        body: changes,
      });
      return written(draft, 'Draft updated, not sent.');
    },
  }),
  defineTool({
    name: ToolName.SendDraft,
    effect: Effect.Destructive,
    description:
      'Send a draft. This cannot be undone: only call it when the user has asked to send this message. The ' +
      'draft moves to Sent Items.',
    input: z.object({ draft_id: itemId(DRAFT_FROM) }),
    async run({ graph }, { draft_id }) {
      await graph.request(`/me/messages/${seg(draft_id)}/send`, { method: 'POST' });
      return { sent: true, note: 'The message was sent.' };
    },
  }),
  defineTool({
    name: ToolName.SendMessage,
    effect: Effect.Destructive,
    description:
      'Write and send an email at once. This cannot be undone: only use it when the user clearly asked to send ' +
      'without reviewing; otherwise use create_draft. A copy is kept in Sent Items.',
    input: z.object({
      ...messageBodyInput,
      to: z.array(recipient).min(1).max(500).describe('recipients: "address" or "Name <address>"'),
    }),
    async run({ graph }, input) {
      await graph.request('/me/sendMail', {
        method: 'POST',
        body: { message: newMessage(input), saveToSentItems: true },
      });
      return { sent: true, note: 'The message was sent.' };
    },
  }),
  defineTool({
    name: ToolName.UpdateMessage,
    effect: Effect.Write,
    description:
      'Mark a message read or unread, flag it (or mark the flag complete), set its categories or importance. ' +
      'Only the fields given change.',
    input: z.object({
      message_id: itemId(MESSAGE_FROM),
      is_read: z.boolean().optional().describe('true marks it read, false unread'),
      flag: z.enum(['flagged', 'complete', 'notFlagged']).optional().describe('follow-up flag'),
      categories: z.array(z.string().min(1).max(255)).max(50).optional().describe('replaces the categories'),
      importance: messageBodyInput.importance,
    }),
    async run({ graph }, { message_id, ...input }) {
      const changes = {
        ...compact({
          isRead: input.is_read,
          flag: input.flag && { flagStatus: input.flag },
          importance: input.importance,
        }),
        ...keptLists({ categories: input.categories }),
      };
      if (Object.keys(changes).length === 0)
        throw new ToolError('Nothing to change: give at least one field.');
      const m = await graph.request<GraphMessage>(`/me/messages/${seg(message_id)}`, {
        method: 'PATCH',
        body: changes,
      });
      return summarize(m);
    },
  }),
  defineTool({
    name: ToolName.MoveMessage,
    effect: Effect.Write,
    description:
      'Move a message to another folder, such as archive or a folder from list_mail_folders. The message gets ' +
      'a new `id` in its new folder, which this returns.',
    input: z.object({
      message_id: itemId(MESSAGE_FROM),
      destination_id: folderId.describe(
        `\`id\` from list_mail_folders, or a well-known name (${WELL_KNOWN})`,
      ),
    }),
    async run({ graph }, input) {
      const m = await graph.request<GraphMessage>(`/me/messages/${seg(input.message_id)}/move`, {
        method: 'POST',
        body: { destinationId: input.destination_id },
      });
      return { id: m.id, folder_id: m.parentFolderId };
    },
  }),
  defineTool({
    name: ToolName.DeleteMessage,
    effect: Effect.Destructive,
    description:
      'Delete a message or draft by moving it to Deleted Items, where the user can still restore it. Only ' +
      'delete what the user asked to delete.',
    input: z.object({ message_id: itemId(MESSAGE_FROM) }),
    async run({ graph }, { message_id }) {
      const m = await graph.request<GraphMessage>(`/me/messages/${seg(message_id)}/move`, {
        method: 'POST',
        body: { destinationId: 'deleteditems' },
      });
      return { deleted: true, id: m.id, note: 'Moved to Deleted Items.' };
    },
  }),
];

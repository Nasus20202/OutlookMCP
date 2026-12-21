/** Shared types for the mock Microsoft Graph server. */

export interface MockUser {
  name: string;
  email: string;
}

export interface Attachment {
  id: string;
  name: string;
  contentType: string;
  content: string;
}

export interface Message {
  id: string;
  folder: string;
  subject: string;
  from: string;
  to: string[];
  cc: string[];
  body: string;
  bodyType: 'Text' | 'HTML';
  received: string;
  isRead: boolean;
  isDraft: boolean;
  importance: string;
  categories: string[];
  attachments: Attachment[];
}

export interface CalendarEvent {
  id: string;
  subject: string;
  start: string;
  end: string;
  location: string;
  attendees: string[];
  organizer: string;
  response: string;
}

export interface Mailbox {
  messages: Message[];
  events: CalendarEvent[];
  sent: Message[];
}

export interface PendingCode {
  user: MockUser;
  challenge: string;
  redirect: string;
  clientId: string;
}

export interface GraphRequest {
  method: string;
  headers: Headers;
}

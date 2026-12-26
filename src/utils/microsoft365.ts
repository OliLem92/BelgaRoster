export interface Microsoft365Status {
  configured: boolean;
  connected: boolean;
  userEmail: string;
  userName: string;
  redirectUri: string;
}

export interface Microsoft365SendPayload {
  to: string;
  bccEmails?: string[];
  subject: string;
  body: string;
  bandIds: string[];
}

export interface MatchedReplyPayload {
  id: string;
  name: string;
  email: string;
  messageId: string;
  subject: string;
  snippet: string;
  date: string;
  receivedAt: string;
}

export interface ReplyNotification {
  key: string;
  bandId: string;
  bandName: string;
  bandEmail: string;
  subject: string;
  snippet: string;
  date: string;
  receivedAt: string;
  read: boolean;
}

export function isTrustedOAuthOrigin(origin: string): boolean {
  return origin === window.location.origin;
}


export interface ExtractedLink {
  url: string;
  text: string;
  contentType?: string;
}

export interface TeamsSearchResult {
  id: string;
  type: 'message' | 'file' | 'person';
  content: string;
  sender?: string;
  timestamp?: string;
  channelName?: string;
  teamName?: string;
  conversationId?: string;
  messageId?: string;
  messageLink?: string;
  links?: ExtractedLink[];
}

export interface SearchPaginationResult {
  returned: number;
  from: number;
  size: number;
  total?: number;
  hasMore: boolean;
}

export type EmailType = 'email' | 'calendar-response' | 'notification';

export interface EmailSearchResult {
  id: string;
  emailType: EmailType;
  subject: string;
  sender: string;
  senderEmail?: string;
  preview: string;
  receivedAt?: string;
  hasAttachments?: boolean;
  importance?: string;
  isRead?: boolean;
  toRecipients?: string[];
  ccRecipients?: string[];
  webLink?: string;
  conversationId?: string;
  links?: ExtractedLink[];
}


import type { TeamsSearchResult, EmailSearchResult, EmailType } from '../types/teams.js';
import { MIN_CONTENT_LENGTH } from '../constants.js';
import { extractLinks, stripHtml } from './parsers-html.js';
import { extractMessageTimestamp, buildMessageLink, type LinkContext } from './parsers-identifiers.js';

export function parseV2Result(item: Record<string, unknown>, linkContext?: LinkContext): TeamsSearchResult | null {
  const content = item.HitHighlightedSummary as string || 
                  item.Summary as string || 
                  '';
  
  if (content.length < MIN_CONTENT_LENGTH) return null;

  const id = item.Id as string || 
             item.ReferenceId as string || 
             `v2-${crypto.randomUUID()}`;

  const links = extractLinks(content);
  const cleanContent = stripHtml(content);

  const source = item.Source as Record<string, unknown> | undefined;

  let conversationId: string | undefined;
  if (source) {
    const clientThreadId = source.ClientThreadId;
    if (typeof clientThreadId === 'string' && clientThreadId.length > 0) {
      conversationId = clientThreadId;
    }
    
    if (!conversationId) {
      const extensions = source.Extensions as Record<string, unknown> | undefined;
      if (extensions) {
        const extId = extensions.SkypeSpaces_ConversationPost_Extension_SkypeGroupId;
        if (typeof extId === 'string' && extId.length > 0) {
          conversationId = extId;
        }
      }
    }
    
    if (!conversationId) {
      const clientConvId = source.ClientConversationId;
      if (typeof clientConvId === 'string' && clientConvId.length > 0) {
        conversationId = clientConvId.split(';')[0];
      }
    }
  }

  const timestamp = source?.DateTimeReceived as string || 
                    source?.DateTimeSent as string || 
                    source?.DateTimeCreated as string ||
                    source?.ReceivedTime as string ||
                    source?.CreatedDateTime as string;
  
  const messageTimestamp = extractMessageTimestamp(source, timestamp);
  
  let parentMessageId: string | undefined;
  if (source) {
    const clientConvId = source.ClientConversationId as string | undefined;
    if (clientConvId?.includes(';messageid=')) {
      const match = clientConvId.match(/;messageid=(\d+)/);
      if (match) {
        parentMessageId = match[1];
      }
    }
  }
  
  let messageLink: string | undefined;
  if (conversationId && messageTimestamp) {
    messageLink = buildMessageLink({
      conversationId,
      messageId: messageTimestamp,
      tenantId: linkContext?.tenantId,
      parentMessageId,
      teamsBaseUrl: linkContext?.teamsBaseUrl,
    });
  }

  return {
    id,
    type: 'message',
    content: cleanContent,
    sender: source?.From as string || source?.Sender as string,
    timestamp,
    channelName: source?.ChannelName as string || source?.Topic as string,
    teamName: source?.TeamName as string || source?.GroupName as string,
    conversationId,
    messageId: messageTimestamp || item.ReferenceId as string,
    messageLink,
    links: links.length > 0 ? links : undefined,
  };
}

export function parseSearchResults(
  entitySets: unknown[] | undefined,
  linkContext?: LinkContext
): { results: TeamsSearchResult[]; total?: number } {
  const results: TeamsSearchResult[] = [];
  let total: number | undefined;

  if (!Array.isArray(entitySets)) {
    return { results, total };
  }

  for (const entitySet of entitySets) {
    const es = entitySet as Record<string, unknown>;
    const resultSets = es.ResultSets as unknown[] | undefined;
    
    if (Array.isArray(resultSets)) {
      for (const resultSet of resultSets) {
        const rs = resultSet as Record<string, unknown>;
        
        const rsTotal = rs.Total ?? rs.TotalCount ?? rs.TotalEstimate;
        if (typeof rsTotal === 'number') {
          total = rsTotal;
        }
        
        const items = rs.Results as unknown[] | undefined;
        if (Array.isArray(items)) {
          for (const item of items) {
            const parsed = parseV2Result(item as Record<string, unknown>, linkContext);
            if (parsed) results.push(parsed);
          }
        }
      }
    }
  }

  return { results, total };
}


const CALENDAR_RESPONSE_PREFIXES = [
  'accepted:',
  'declined:',
  'tentative:',
  'canceled:',
  'cancelled:',
];

const NOTIFICATION_PREFIXES = [
  'automatic reply:',
  'auto-reply:',
  'out of office:',
];

export function classifyEmailType(subject: string): EmailType {
  const lower = subject.toLowerCase().trimStart();
  for (const prefix of CALENDAR_RESPONSE_PREFIXES) {
    if (lower.startsWith(prefix)) return 'calendar-response';
  }
  for (const prefix of NOTIFICATION_PREFIXES) {
    if (lower.startsWith(prefix)) return 'notification';
  }
  return 'email';
}

export function parseEmailResult(item: Record<string, unknown>): EmailSearchResult | null {
  const source = item.Source as Record<string, unknown> | undefined;

  const subject = item.Subject as string
    || source?.Subject as string
    || '';

  const rawPreview = item.HitHighlightedSummary as string
    || item.Summary as string
    || source?.Preview as string
    || '';

  const links = extractLinks(rawPreview);
  const preview = stripHtml(rawPreview);

  if (!subject && preview.length < MIN_CONTENT_LENGTH) return null;

  const id = item.Id as string
    || item.ReferenceId as string
    || `email-${Date.now()}`;

  // Sender info — Substrate returns From as a structured object or string
  let sender = '';
  let senderEmail: string | undefined;
  const from = source?.From as Record<string, unknown> | string | undefined;
  if (typeof from === 'string') {
    sender = from;
  } else if (from) {
    const emailAddress = from.EmailAddress as Record<string, unknown> | undefined;
    if (emailAddress) {
      sender = emailAddress.Name as string || '';
      senderEmail = emailAddress.Address as string | undefined;
    } else {
      sender = from.Name as string || from.DisplayName as string || '';
      senderEmail = from.Address as string || from.EmailAddress as string | undefined;
    }
  }
  if (!sender) {
    sender = source?.FromName as string || source?.Sender as string || '';
  }
  if (!senderEmail) {
    senderEmail = source?.FromAddress as string || source?.SenderSmtpAddress as string || undefined;
  }

  const receivedAt = source?.DateTimeReceived as string
    || source?.DateTimeSent as string
    || source?.ReceivedTime as string
    || undefined;

  let hasAttachments: boolean | undefined;
  if (typeof source?.HasAttachments === 'boolean') {
    hasAttachments = source.HasAttachments;
  } else if (typeof source?.HasAttachment === 'boolean') {
    hasAttachments = source.HasAttachment;
  }

  const importance = source?.Importance as string || undefined;

  const isRead = typeof source?.IsRead === 'boolean' ? source.IsRead as boolean : undefined;

  const toRecipients = parseRecipients(source?.ToRecipients ?? source?.DisplayTo);
  const ccRecipients = parseRecipients(source?.CcRecipients ?? source?.DisplayCc);

  const webLink = source?.WebLink as string
    || source?.OwaLink as string
    || undefined;

  let conversationId: string | undefined;
  const rawConvId = source?.ConversationId;
  if (typeof rawConvId === 'string') {
    conversationId = rawConvId;
  } else if (rawConvId && typeof rawConvId === 'object') {
    conversationId = (rawConvId as Record<string, unknown>).Id as string | undefined;
  }
  if (!conversationId) {
    conversationId = source?.InternetMessageId as string || undefined;
  }

  return {
    id,
    emailType: classifyEmailType(subject),
    subject,
    sender,
    senderEmail,
    preview,
    receivedAt,
    hasAttachments,
    importance,
    isRead,
    toRecipients,
    ccRecipients,
    webLink,
    conversationId,
    links: links.length > 0 ? links : undefined,
  };
}

function parseRecipients(recipients: unknown): string[] | undefined {
  if (!recipients) return undefined;

  if (typeof recipients === 'string') {
    const parsed = recipients.split(';').map(r => r.trim()).filter(Boolean);
    return parsed.length > 0 ? parsed : undefined;
  }

  if (Array.isArray(recipients)) {
    const parsed: string[] = [];
    for (const r of recipients) {
      const recipient = r as Record<string, unknown>;
      const emailAddress = recipient.EmailAddress as Record<string, unknown> | undefined;
      if (emailAddress) {
        const name = emailAddress.Name as string;
        const address = emailAddress.Address as string;
        const display = name || address;
        if (display) parsed.push(display);
      } else {
        const name = recipient.Name as string || recipient.DisplayName as string;
        const address = recipient.Address as string || recipient.EmailAddress as string;
        const display = name || address;
        if (display) parsed.push(display);
      }
    }
    return parsed.length > 0 ? parsed : undefined;
  }

  return undefined;
}

export function parseEmailSearchResults(
  entitySets: unknown[] | undefined,
  options: { excludeCalendarResponses?: boolean } = {},
): { results: EmailSearchResult[]; total?: number; filteredCount?: number } {
  const excludeCalendar = options.excludeCalendarResponses ?? true;
  const results: EmailSearchResult[] = [];
  let total: number | undefined;
  let filteredCount = 0;

  if (!Array.isArray(entitySets)) {
    return { results, total };
  }

  for (const entitySet of entitySets) {
    const es = entitySet as Record<string, unknown>;
    const resultSets = es.ResultSets as unknown[] | undefined;

    if (Array.isArray(resultSets)) {
      for (const resultSet of resultSets) {
        const rs = resultSet as Record<string, unknown>;

        const rsTotal = rs.Total ?? rs.TotalCount ?? rs.TotalEstimate;
        if (typeof rsTotal === 'number') {
          total = rsTotal;
        }

        const items = rs.Results as unknown[] | undefined;
        if (Array.isArray(items)) {
          for (const item of items) {
            const parsed = parseEmailResult(item as Record<string, unknown>);
            if (parsed) {
              if (excludeCalendar && parsed.emailType === 'calendar-response') {
                filteredCount++;
              } else {
                results.push(parsed);
              }
            }
          }
        }
      }
    }
  }

  return { results, total, filteredCount: filteredCount > 0 ? filteredCount : undefined };
}

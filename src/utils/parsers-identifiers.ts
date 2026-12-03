

export function getConversationType(conversationId: string): 'channel' | 'meeting' | 'chat' {
  if (conversationId.includes('@thread.tacv2')) {
    return 'channel';
  }
  if (conversationId.includes('meeting_')) {
    return 'meeting';
  }
  return 'chat';
}


const DEFAULT_TEAMS_LINK_BASE = 'https://teams.microsoft.com';

export interface MessageLinkOptions {
  conversationId: string;
  messageId: string | number;
  tenantId?: string;
  groupId?: string;
  parentMessageId?: string;
  teamsBaseUrl?: string;
}

export interface LinkContext {
  tenantId?: string;
  teamsBaseUrl?: string;
}

/**
 * Builds a deep link to open a message in Teams.
 * 
 * Uses Microsoft's documented deep link formats:
 * - Channels: /l/message/{channelId}/{msgId}?tenantId=...&groupId=...&parentMessageId=...
 * - Chats/Meetings: /l/message/{chatId}/{msgId}?tenantId=...&context={"contextType":"chat"}
 * 
 * @see https://learn.microsoft.com/en-us/microsoftteams/platform/concepts/build-and-test/deep-link-teams
 */
export function buildMessageLink(opts: MessageLinkOptions): string {
  const base = opts.teamsBaseUrl ?? DEFAULT_TEAMS_LINK_BASE;
  const msgId = typeof opts.messageId === 'string' ? opts.messageId : String(opts.messageId);
  const convType = getConversationType(opts.conversationId);

  const linkUrl = `${base}/l/message/${encodeURIComponent(opts.conversationId)}/${msgId}`;

  const params = new URLSearchParams();

  if (convType === 'channel') {
    if (opts.tenantId) params.set('tenantId', opts.tenantId);
    if (opts.groupId) params.set('groupId', opts.groupId);
    params.set('parentMessageId', opts.parentMessageId ?? msgId);
    params.set('createdTime', msgId);
  } else {
    if (opts.tenantId) params.set('tenantId', opts.tenantId);
    params.set('context', '{"contextType":"chat"}');
  }

  const qs = params.toString();
  return qs ? `${linkUrl}?${qs}` : linkUrl;
}

export interface ParsedMessageUrl {
  conversationId: string;
  messageId?: string;
  threadRootId?: string;
}

export function parseTeamsMessageUrl(url: string): ParsedMessageUrl | null {
  const marker = '/l/message/';
  const markerIndex = url.indexOf(marker);
  if (markerIndex === -1) return null;

  const rest = url.slice(markerIndex + marker.length);
  const queryStart = rest.indexOf('?');
  const path = queryStart === -1 ? rest : rest.slice(0, queryStart);
  const query = queryStart === -1 ? '' : rest.slice(queryStart + 1);

  const [rawConversationId = '', rawMessageId = ''] = path.split('/');
  const conversationId = safeDecode(rawConversationId);
  if (!conversationId) return null;

  const messageId = safeDecode(rawMessageId) || undefined;

  const parentMessageId = new URLSearchParams(query).get('parentMessageId');
  const threadRootId = parentMessageId ? safeDecode(parentMessageId) : undefined;

  return { conversationId, messageId, threadRootId: threadRootId || undefined };
}

function safeDecode(component: string): string {
  try {
    return decodeURIComponent(component);
  } catch {
    return component;
  }
}


export function extractMessageTimestamp(
  source: Record<string, unknown> | undefined,
  timestamp?: string
): string | undefined {
  if (timestamp) {
    try {
      const date = new Date(timestamp);
      if (!isNaN(date.getTime())) {
        return String(date.getTime());
      }
    } catch {
      // Ignore parsing errors
    }
  }
  
  if (source) {
    const messageId = source.MessageId ?? source.OriginalMessageId ?? source.ReferenceObjectId;
    if (typeof messageId === 'string' && /^\d{13}$/.test(messageId)) {
      return messageId;
    }
    
    const clientConvId = source.ClientConversationId as string | undefined;
    if (clientConvId && clientConvId.includes(';messageid=')) {
      const match = clientConvId.match(/;messageid=(\d+)/);
      if (match) {
        return match[1];
      }
    }
  }
  
  return undefined;
}

export function extractActivityTimestamp(msg: Record<string, unknown>): string | null {
  const arrivalTime = msg.originalarrivaltime as string;
  const composeTime = msg.composetime as string;
  
  if (arrivalTime) return arrivalTime;
  if (composeTime) return composeTime;

  const id = msg.id as string;
  if (id) {
    const numericId = parseInt(id, 10);
    if (!isNaN(numericId) && numericId > 0) {
      return new Date(numericId).toISOString();
    }
  }
  
  return null;
}


/**
 * Decodes a base64-encoded GUID to its standard string representation.
 * 
 * Microsoft encodes GUIDs as 16 bytes with little-endian ordering for the
 * first three groups (Data1, Data2, Data3).
 * 
 * @param base64 - Base64-encoded GUID (typically 24 chars with == padding)
 * @returns The GUID string in standard format, or null if invalid
 */
export function decodeBase64Guid(base64: string): string | null {
  try {
    const bytes = Buffer.from(base64, 'base64');
    
    if (bytes.length !== 16) {
      return null;
    }
    
    const hex = bytes.toString('hex');
    
    const guid = [
      hex.slice(6, 8) + hex.slice(4, 6) + hex.slice(2, 4) + hex.slice(0, 2),
      hex.slice(10, 12) + hex.slice(8, 10),
      hex.slice(14, 16) + hex.slice(12, 14),
      hex.slice(16, 20),
      hex.slice(20, 32),
    ].join('-');
    
    return guid.toLowerCase();
  } catch {
    return null;
  }
}

function isLikelyBase64Guid(str: string): boolean {
  if (str.length < 22 || str.length > 24) {
    return false;
  }
  
  if (!/^[A-Za-z0-9+/]+=*$/.test(str)) {
    return false;
  }
  
  return true;
}

export function extractObjectId(identifier: string): string | null {
  if (!identifier) return null;

  const guidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

  const resolveIdPart = (idPart: string): string | null => {
    if (guidPattern.test(idPart)) return idPart.toLowerCase();
    if (isLikelyBase64Guid(idPart)) return decodeBase64Guid(idPart);
    return null;
  };

  if (identifier.startsWith('8:orgid:')) {
    return resolveIdPart(identifier.substring(8));
  }

  if (identifier.startsWith('orgid:')) {
    return resolveIdPart(identifier.substring(6));
  }

  if (identifier.includes('@')) {
    return resolveIdPart(identifier.split('@')[0]);
  }

  return resolveIdPart(identifier);
}

export function buildOneOnOneConversationId(
  userId1: string,
  userId2: string
): string | null {
  const id1 = extractObjectId(userId1);
  const id2 = extractObjectId(userId2);

  if (!id1 || !id2) {
    return null;
  }

  const sorted = [id1, id2].sort();

  return `19:${sorted[0]}_${sorted[1]}@unq.gbl.spaces`;
}

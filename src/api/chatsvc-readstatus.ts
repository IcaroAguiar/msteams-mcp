
import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { type Result, ok } from '../types/result.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import type { RawConsumptionHorizonsResponse } from '../types/api-responses.js';


export interface ConsumptionHorizonInfo {
  conversationId: string;
  version?: string;
  lastReadMessageId?: string;
  lastReadTimestamp?: number;
  consumptionHorizons: Array<{
    id: string;
    consumptionHorizon: string;
  }>;
}

export interface MarkAsReadResult {
  conversationId: string;
  markedUpTo: string;
}


export async function getConsumptionHorizon(
  conversationId: string
): Promise<Result<ConsumptionHorizonInfo>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const url = CHATSVC_API.consumptionHorizons(region, conversationId, baseUrl);

  const response = await httpRequest<RawConsumptionHorizonsResponse>(
    url,
    {
      method: 'GET',
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
    }
  );

  if (!response.ok) {
    return response;
  }

  const data = response.value.data;
  const horizons = data.consumptionhorizons || [];

  let lastReadMessageId: string | undefined;
  let lastReadTimestamp: number | undefined;

  for (const h of horizons) {
    if (h.id === auth.userMri || h.id.includes(auth.userMri)) {
      const parts = h.consumptionhorizon.split(';');
      if (parts.length >= 3) {
        lastReadMessageId = parts[2];
        lastReadTimestamp = parseInt(parts[0], 10);
      }
      break;
    }
  }

  return ok({
    conversationId,
    version: data.version,
    lastReadMessageId,
    lastReadTimestamp,
    consumptionHorizons: horizons.map(h => ({
      id: h.id,
      consumptionHorizon: h.consumptionhorizon,
    })),
  });
}

export async function markAsRead(
  conversationId: string,
  messageId: string
): Promise<Result<MarkAsReadResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const url = CHATSVC_API.updateConsumptionHorizon(region, conversationId, baseUrl);

  const consumptionHorizon = `${messageId};${messageId};${messageId}`;

  const response = await httpRequest<unknown>(
    url,
    {
      method: 'PUT',
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
      body: JSON.stringify({
        consumptionhorizon: consumptionHorizon,
      }),
    }
  );

  if (!response.ok) {
    return response;
  }

  return ok({
    conversationId,
    markedUpTo: messageId,
  });
}

export async function getUnreadStatus(
  conversationId: string
): Promise<Result<{
  conversationId: string;
  unreadCount: number;
  lastReadMessageId?: string;
  latestMessageId?: string;
}>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;

  const [horizonResult, messagesResponse] = await Promise.all([
    getConsumptionHorizon(conversationId),
    httpRequest<{ messages?: Array<{ id?: string; from?: string; messagetype?: string; properties?: Record<string, unknown> }> }>(
      CHATSVC_API.messages(region, conversationId, undefined, baseUrl)
        + '?view=msnp24Equivalent&pageSize=50',
      {
        method: 'GET',
        headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
      }
    ),
  ]);

  const lastReadId = horizonResult.ok ? horizonResult.value.lastReadMessageId : undefined;

  if (!messagesResponse.ok) {
    return messagesResponse;
  }

  const rawMessages = messagesResponse.value.data.messages || [];

  let unreadCount = 0;
  let latestMessageId: string | undefined;

  for (const msg of rawMessages) {
    const msgType = msg.messagetype;
    if (!msgType || msgType.startsWith('Control/') || msgType === 'ThreadActivity/AddMember') {
      continue;
    }
    if (msg.properties?.deletetime) continue;

    const id = msg.id;
    if (!id) continue;

    const isFromMe = msg.from === auth.userMri || (msg.from?.includes(auth.userMri) ?? false);

    if (!latestMessageId && !isFromMe) {
      latestMessageId = id;
    }

    if (lastReadId && id === lastReadId) {
      break;
    }

    if (!isFromMe) {
      unreadCount++;
    }
  }

  return ok({
    conversationId,
    unreadCount,
    lastReadMessageId: lastReadId,
    latestMessageId,
  });
}


interface UnreadConversation {
  conversationId: string;
  displayName?: string;
  isChannel: boolean;
  lastMessageFrom?: string;
  lastMessageTime: number;
  readUpTo: number;
}

export interface UnreadConversationsResult {
  unreadChats: UnreadConversation[];
  unreadChannels: UnreadConversation[];
  totalChecked: number;
}

export async function getUnreadConversations(): Promise<Result<UnreadConversationsResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;

  const url = CHATSVC_API.conversations(region, baseUrl);
  const response = await httpRequest<Record<string, unknown>>(
    url,
    {
      method: 'GET',
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
    }
  );

  if (!response.ok) {
    return response;
  }

  const data = response.value.data as Record<string, unknown> | undefined;
  const convs = (data?.conversations as unknown[]) || [];

  const unreadChats: UnreadConversation[] = [];
  const unreadChannels: UnreadConversation[] = [];

  for (const raw of convs) {
    const c = raw as Record<string, unknown>;
    const props = (c.properties || {}) as Record<string, string>;
    const tp = (c.threadProperties || {}) as Record<string, string>;
    const lastMsg = c.lastMessage as Record<string, string> | undefined;

    if (!lastMsg?.id) continue;

    const lastMsgTime = parseInt(lastMsg.id, 10);
    if (isNaN(lastMsgTime)) continue;
    const fromMe = lastMsg.from?.includes(auth.userMri);
    const isChannel = tp.threadType === 'channel' || (c.id as string).includes('@thread.tacv2');
    const displayName = tp.topic || lastMsg.imdisplayname;

    const horizon = props.consumptionhorizon;

    if (!horizon) {
      if (fromMe || isChannel) continue;
      unreadChats.push({
        conversationId: c.id as string,
        displayName,
        isChannel: false,
        lastMessageFrom: lastMsg.imdisplayname,
        lastMessageTime: lastMsgTime,
        readUpTo: 0,
      });
      continue;
    }

    const readUpTo = parseInt(horizon.split(';')[0], 10);
    if (isNaN(readUpTo)) continue;
    if (lastMsgTime <= readUpTo) continue;

    const SELF_REPLY_READ_WINDOW_MS = 2000;
    if (fromMe && (isChannel || (lastMsgTime - readUpTo) < SELF_REPLY_READ_WINDOW_MS)) continue;

    const entry: UnreadConversation = {
      conversationId: c.id as string,
      displayName,
      isChannel,
      lastMessageFrom: lastMsg.imdisplayname,
      lastMessageTime: lastMsgTime,
      readUpTo,
    };

    if (isChannel) {
      unreadChannels.push(entry);
    } else {
      unreadChats.push(entry);
    }
  }

  return ok({
    unreadChats,
    unreadChannels,
    totalChecked: convs.length,
  });
}

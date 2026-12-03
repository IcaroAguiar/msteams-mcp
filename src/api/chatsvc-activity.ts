
import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { type Result, ok } from '../types/result.js';
import { requireMessageAuthWithConfig, getTeamsBaseUrl, getTenantId } from '../utils/auth-guards.js';
import { stripHtml, extractLinks, buildMessageLink, extractActivityTimestamp, type ExtractedLink } from '../utils/parsers.js';
import { DEFAULT_ACTIVITY_LIMIT, VIRTUAL_CONVERSATION_PREFIX } from '../constants.js';
import type { RawChatsvcMessage } from '../types/api-responses.js';
import { splitReplyQuote, type ReplyQuote } from '../utils/parsers-message-parts.js';


type ActivityType = 'mention' | 'reaction' | 'reply' | 'message' | 'unknown';

interface ActivityItem {
  id: string;
  type: ActivityType;
  content: string;
  contentType: string;
  sender: {
    mri: string;
    displayName?: string;
  };
  timestamp: string;
  conversationId?: string;
  topic?: string;
  activityLink?: string;
  links?: ExtractedLink[];
  replyTo?: ReplyQuote;
}

export interface GetActivityResult {
  activities: ActivityItem[];
  syncState?: string;
}


function detectActivityType(msg: Record<string, unknown>): ActivityType {
  const content = msg.content as string || '';
  const messageType = msg.messagetype as string || '';
  
  if (content.includes('itemtype="http://schema.skype.com/Mention"') ||
      content.includes('itemscope itemtype="http://schema.skype.com/Mention"')) {
    return 'mention';
  }
  
  if (messageType.toLowerCase().includes('reaction')) {
    return 'reaction';
  }
  
  if (msg.threadtopic || msg.parentMessageId) {
    return 'reply';
  }
  
  if (messageType.includes('RichText') || messageType.includes('Text')) {
    return 'message';
  }
  
  return 'unknown';
}


export async function getActivityFeed(
  options: { limit?: number; syncState?: string } = {}
): Promise<Result<GetActivityResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const limit = options.limit ?? DEFAULT_ACTIVITY_LIMIT;

  let url = CHATSVC_API.activityFeed(region, baseUrl);
  url += `?view=msnp24Equivalent&pageSize=${limit}`;
  if (options.syncState) {
    url += `&syncState=${encodeURIComponent(options.syncState)}`;
  }

  const response = await httpRequest<{
    messages?: unknown[];
    syncState?: string;
    _metadata?: { syncState?: string };
  }>(
    url,
    {
      method: 'GET',
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
    }
  );

  if (!response.ok) {
    return response;
  }

  const rawMessages = response.value.data.messages;
  const metadata = response.value.data._metadata;
  let syncState: string | undefined;
  if (metadata?.syncState) {
    try {
      syncState = new URL(metadata.syncState).searchParams.get('syncState') ?? undefined;
    } catch {
      syncState = metadata.syncState;
    }
  }
  
  if (!Array.isArray(rawMessages)) {
    return ok({
      activities: [],
      syncState,
    });
  }

  const activities: ActivityItem[] = [];

  for (const raw of rawMessages) {
    const msg = raw as RawChatsvcMessage;

    const messageType = msg.messagetype;
    if (!messageType || 
        messageType.startsWith('Control/') || 
        messageType === 'ThreadActivity/AddMember' ||
        messageType === 'ThreadActivity/DeleteMember') {
      continue;
    }

    const id = msg.id || msg.originalarrivaltime;
    if (!id) continue;

    const content = msg.content || '';
    const contentType = msg.messagetype || 'Text';

    const fromMri = msg.from || '';
    const displayName = msg.imdisplayname || msg.displayName;

    const timestamp = extractActivityTimestamp(msg);
    if (!timestamp) continue;

    const rawConversationId = msg.conversationid || msg.conversationId;
    const clumpId = msg.clumpId;
    
    const isVirtualConversation = rawConversationId?.startsWith(VIRTUAL_CONVERSATION_PREFIX);
    const conversationId = (isVirtualConversation && clumpId) ? clumpId : rawConversationId;
    
    const topic = msg.threadtopic || msg.topic;

    let activityLink: string | undefined;
    if (conversationId && !conversationId.startsWith(VIRTUAL_CONVERSATION_PREFIX) && /^\d+$/.test(id)) {
      activityLink = buildMessageLink({
        conversationId,
        messageId: id,
        tenantId: getTenantId() ?? undefined,
        teamsBaseUrl: getTeamsBaseUrl(),
      });
    }

    const activityType = detectActivityType(msg);

    const reply = splitReplyQuote(content);

    const links = extractLinks(reply.content);

    activities.push({
      id,
      type: activityType,
      content: stripHtml(reply.content),
      replyTo: reply.quote,
      contentType,
      sender: {
        mri: fromMri,
        displayName,
      },
      timestamp,
      conversationId,
      topic,
      activityLink,
      links: links.length > 0 ? links : undefined,
    });
  }

  activities.sort((a, b) => new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime());

  return ok({
    activities,
    syncState,
  });
}

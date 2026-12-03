
import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { requireMessageAuthWithConfig, getTeamsBaseUrl, getTenantId } from '../utils/auth-guards.js';
import { parseVirtualConversationMessage, type ExtractedLink } from '../utils/parsers.js';
import { SAVED_MESSAGES_ID, FOLLOWED_THREADS_ID } from '../constants.js';


export interface SaveMessageResult {
  conversationId: string;
  messageId: string;
  saved: boolean;
}

interface SavedMessage {
  id: string;
  content: string;
  contentType: string;
  sender: {
    mri: string;
    displayName?: string;
  };
  timestamp: string;
  sourceConversationId: string;
  sourceMessageId?: string;
  messageLink?: string;
  links?: ExtractedLink[];
}

export interface GetSavedMessagesResult {
  messages: SavedMessage[];
}

interface FollowedThread {
  id: string;
  content: string;
  contentType: string;
  sender: {
    mri: string;
    displayName?: string;
  };
  timestamp: string;
  sourceConversationId: string;
  sourcePostId?: string;
  messageLink?: string;
  links?: ExtractedLink[];
}

export interface GetFollowedThreadsResult {
  threads: FollowedThread[];
}


const SAVED_MESSAGE_PATTERN = /_M_(\d+)$/;

const FOLLOWED_THREAD_PATTERN = /_P_(\d+)_Threads$/;

interface VirtualConversationItem {
  id: string;
  content: string;
  contentType: string;
  sender: { mri: string; displayName?: string };
  timestamp: string;
  sourceConversationId: string;
  sourceReferenceId?: string;
  messageLink?: string;
}


async function fetchVirtualConversation(
  virtualConversationId: string,
  referencePattern: RegExp,
  options: { limit?: number } = {}
): Promise<Result<VirtualConversationItem[]>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const limit = options.limit ?? 50;

  let url = CHATSVC_API.messages(region, virtualConversationId, undefined, baseUrl);
  url += `?view=msnp24Equivalent|supportsMessageProperties&pageSize=${limit}&startTime=1`;

  const response = await httpRequest<{ messages?: unknown[] }>(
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
  if (!Array.isArray(rawMessages)) {
    return ok([]);
  }

  const linkContext = { tenantId: getTenantId() ?? undefined, teamsBaseUrl: getTeamsBaseUrl() };
  const items: VirtualConversationItem[] = [];

  for (const raw of rawMessages) {
    const parsed = parseVirtualConversationMessage(
      raw as Record<string, unknown>,
      referencePattern,
      linkContext
    );
    if (!parsed) continue;

    items.push({
      id: parsed.id,
      content: parsed.content,
      contentType: parsed.contentType,
      sender: parsed.sender,
      timestamp: parsed.timestamp,
      sourceConversationId: parsed.sourceConversationId,
      sourceReferenceId: parsed.sourceReferenceId,
      messageLink: parsed.messageLink,
    });
  }

  items.sort((a, b) => new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime());

  return ok(items);
}


export async function getSavedMessages(
  options: { limit?: number } = {}
): Promise<Result<GetSavedMessagesResult>> {
  const result = await fetchVirtualConversation(SAVED_MESSAGES_ID, SAVED_MESSAGE_PATTERN, options);
  if (!result.ok) return result;

  return ok({
    messages: result.value.map(item => ({
      ...item,
      sourceMessageId: item.sourceReferenceId,
    })),
  });
}

export async function getFollowedThreads(
  options: { limit?: number } = {}
): Promise<Result<GetFollowedThreadsResult>> {
  const result = await fetchVirtualConversation(FOLLOWED_THREADS_ID, FOLLOWED_THREAD_PATTERN, options);
  if (!result.ok) return result;

  return ok({
    threads: result.value.map(item => ({
      ...item,
      sourcePostId: item.sourceReferenceId,
    })),
  });
}

export async function saveMessage(
  conversationId: string,
  messageId: string,
  rootMessageId?: string
): Promise<Result<SaveMessageResult>> {
  return setMessageSavedState(conversationId, messageId, true, rootMessageId);
}

export async function unsaveMessage(
  conversationId: string,
  messageId: string,
  rootMessageId?: string
): Promise<Result<SaveMessageResult>> {
  return setMessageSavedState(conversationId, messageId, false, rootMessageId);
}

async function setMessageSavedState(
  conversationId: string,
  messageId: string,
  saved: boolean,
  rootMessageId: string | undefined
): Promise<Result<SaveMessageResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;

  const parsedId = parseInt(messageId, 10);
  if (isNaN(parsedId)) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      `Invalid message ID: ${messageId}. Expected a numeric message ID.`
    ));
  }

  const urlMessageId = rootMessageId ?? messageId;
  const url = CHATSVC_API.messageMetadata(region, conversationId, urlMessageId, baseUrl);

  const response = await httpRequest<unknown>(
    url,
    {
      method: 'PUT',
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
      body: JSON.stringify({
        s: saved ? 1 : 0,
        mid: parsedId,
      }),
    }
  );

  if (!response.ok) {
    return response;
  }

  return ok({
    conversationId,
    messageId,
    saved,
  });
}

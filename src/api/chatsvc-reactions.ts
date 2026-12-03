
import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { type Result, ok } from '../types/result.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';


export interface ReactionResult {
  conversationId: string;
  messageId: string;
  emoji: string;
}


async function setReaction(
  conversationId: string,
  messageId: string,
  emojiKey: string,
  method: 'PUT' | 'DELETE'
): Promise<Result<ReactionResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const url = CHATSVC_API.messageEmotions(region, conversationId, messageId, baseUrl);

  const emotions: Record<string, unknown> = { key: emojiKey };
  if (method === 'PUT') {
    emotions.value = Date.now();
  }

  const response = await httpRequest<unknown>(
    url,
    {
      method,
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
      body: JSON.stringify({ emotions }),
    }
  );

  if (!response.ok) {
    return response;
  }

  return ok({
    conversationId,
    messageId,
    emoji: emojiKey,
  });
}

export async function addReaction(
  conversationId: string,
  messageId: string,
  emojiKey: string
): Promise<Result<ReactionResult>> {
  return setReaction(conversationId, messageId, emojiKey, 'PUT');
}

export async function removeReaction(
  conversationId: string,
  messageId: string,
  emojiKey: string
): Promise<Result<ReactionResult>> {
  return setReaction(conversationId, messageId, emojiKey, 'DELETE');
}

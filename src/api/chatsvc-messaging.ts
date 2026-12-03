import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getMessagingHeaders, getSkypeAuthHeaders } from '../utils/api-config.js';
import { ErrorCode, createError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';
import { getUserDisplayName } from '../auth/token-extractor.js';
import { requireMessageAuth, requireMessageAuthWithConfig, getTeamsBaseUrl, getTenantId } from '../utils/auth-guards.js';
import { stripHtml, extractLinks, buildMessageLink, buildOneOnOneConversationId, extractObjectId, markdownToTeamsHtml, hasMarkdownFormatting, escapeHtmlChars, sanitizeLinkUrl, parseReactions, type ExtractedLink, type Reaction, type ReactionSummary } from '../utils/parsers.js';
import { resolveNames } from './profile-api.js';
import { MRI_ORGID_PREFIX, DEFAULT_WAIT_SECONDS, DEFAULT_WAIT_INTERVAL_SECONDS, MAX_WAIT_SECONDS } from '../constants.js';
import { formatHumanReadableDate } from './chatsvc-common.js';
import { extractAttachments, parseSystemEvent, splitReplyQuote, type MessageAttachment, type ReplyQuote } from '../utils/parsers-message-parts.js';
import type { OutgoingAttachments } from './upload-api.js';
import type { RawChatsvcMessage, RawConversationResponse, RawCreateThreadResponse } from '../types/api-responses.js';

export interface SendMessageResult {
  messageId: string;
  timestamp?: number;
  scheduledFor?: string;
}

export interface ThreadMessage {
  id: string;
  content: string;
  contentType: string;
  sender: {
    mri: string;
    displayName?: string;
  };
  timestamp: string;
  when?: string;
  conversationId: string;
  clientMessageId?: string;
  isFromMe?: boolean;
  messageLink?: string;
  links?: ExtractedLink[];
  attachments?: MessageAttachment[];
  systemEvent?: string;
  replyTo?: ReplyQuote;
  threadRootId?: string;
  isThreadReply?: boolean;
  reactions?: Reaction[];
  reactionSummary?: ReactionSummary;
}

export interface GetThreadResult {
  conversationId: string;
  messages: ThreadMessage[];
  olderCursor?: string;
}

export interface EditMessageResult {
  messageId: string;
  conversationId: string;
}

export interface DeleteMessageResult {
  messageId: string;
  conversationId: string;
}

export interface Mention {
  mri: string;
  displayName: string;
}

function isTagMention(mri: string): boolean {
  return mri.startsWith('tag:');
}

function getActualMri(mri: string): string {
  return isTagMention(mri) ? mri.substring(4) : mri;
}

export interface SendMessageOptions {
  replyToMessageId?: string;
  contentType?: ContentType;
  subject?: string;
  scheduleAt?: string;
  attachments?: OutgoingAttachments;
}

export interface GetOneOnOneChatResult {
  conversationId: string;
  otherUserId: string;
  currentUserId: string;
}

export interface CreateGroupChatResult {
  conversationId: string;
  members: string[];
  topic?: string;
  note?: string;
}

/**
 * Generates a Teams client message ID.
 *
 * Teams requires this to be "a number in string format" — a UUID is rejected
 * with `StoreInvalidInput - ClientMessageId must be a number in string format`.
 * This mirrors the Teams web client's large random integer: current time in
 * milliseconds plus 6 random digits, keeping IDs numeric and unique even for
 * rapid successive sends.
 */
export function generateClientMessageId(): string {
  const random = Math.floor(Math.random() * 1_000_000).toString().padStart(6, '0');
  return `${Date.now()}${random}`;
}

export async function sendMessage(
  conversationId: string,
  content: string,
  options: SendMessageOptions = {}
): Promise<Result<SendMessageResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;

  const { replyToMessageId, contentType = 'markdown', subject, scheduleAt } = options;
  const displayName = getUserDisplayName() || 'User';

  const clientMessageId = generateClientMessageId();

  const resolved = resolveMessageContent(content, contentType);

  if (scheduleAt) {
    if (resolved.mentions.length > 0 || replyToMessageId) {
      return err(createError(
        ErrorCode.INVALID_INPUT,
        'Scheduled messages cannot include @mentions or be thread replies. Remove scheduleAt, or the mention/replyToMessageId.'
      ));
    }
    const parsedTime = parseScheduleTime(scheduleAt);
    if (!parsedTime.ok) {
      return parsedTime;
    }
    const draftBody = buildScheduledDraftBody({
      conversationId,
      content: resolved.content,
      messagetype: resolved.messagetype,
      epochMs: parsedTime.value.epochMs,
      userMri: auth.userMri,
      isoNow: new Date().toISOString(),
      conversationLink: CHATSVC_API.conversation(region, conversationId, baseUrl),
      clientMessageId,
    });
    const draftResponse = await httpRequest<unknown>(
      CHATSVC_API.drafts(region, baseUrl),
      {
        method: 'POST',
        headers: getMessagingHeaders(auth.skypeToken, auth.authToken, baseUrl),
        body: JSON.stringify(draftBody),
      }
    );
    if (!draftResponse.ok) {
      return draftResponse;
    }
    return ok({ messageId: clientMessageId, scheduledFor: parsedTime.value.iso });
  }

  if (options.attachments) {
    const html = resolved.messagetype === 'Text' ? resolved.content.split('\n').map(escapeHtmlChars).join('<br>') : resolved.content;
    resolved.content = html + options.attachments.imagesHtml;
    resolved.messagetype = 'RichText/Html';
  }

  const body: Record<string, unknown> = {
    content: resolved.content,
    messagetype: resolved.messagetype,
    contenttype: 'text',
    imdisplayname: displayName,
    clientmessageid: clientMessageId,
  };

  const properties: Record<string, unknown> = {};
  if (resolved.mentions.length > 0) {
    properties.mentions = buildMentionsProperty(resolved.mentions);
  }
  if (subject && subject.trim()) {
    properties.subject = subject.trim();
  }
  if (options.attachments?.filesProperty) {
    properties.files = options.attachments.filesProperty;
  }
  if (Object.keys(properties).length > 0) {
    body.properties = properties;
  }

  const url = CHATSVC_API.messages(region, conversationId, replyToMessageId, baseUrl);
  const requestInit = {
    method: 'POST' as const,
    headers: getMessagingHeaders(auth.skypeToken, auth.authToken, baseUrl),
    body: JSON.stringify(body),
  };

  let response = await httpRequest<{ OriginalArrivalTime?: number }>(url, requestInit);

  // Teams creates the thread on the first message, so a 404 on a 1:1 chat triggers creation and one retry.
  if (!response.ok && response.error.code === ErrorCode.NOT_FOUND) {
    const memberIds = extractOneOnOneMemberIds(conversationId);
    if (memberIds) {
      const created = await createOneOnOneThread(region, baseUrl, auth.skypeToken, auth.authToken, memberIds);
      if (created.ok) {
        response = await httpRequest<{ OriginalArrivalTime?: number }>(url, requestInit);
      }
    }
  }

  if (!response.ok) {
    return response;
  }

  return ok({
    messageId: clientMessageId,
    timestamp: response.value.data.OriginalArrivalTime,
  });
}

async function createOneOnOneThread(
  region: string,
  baseUrl: string,
  skypeToken: string,
  authToken: string,
  memberIds: string[]
): Promise<Result<void>> {
  const response = await httpRequest<unknown>(
    CHATSVC_API.createThread(region, baseUrl),
    {
      method: 'POST',
      headers: {
        ...getMessagingHeaders(skypeToken, authToken, baseUrl),
        'Accept': 'application/json',
      },
      body: JSON.stringify(buildOneOnOneThreadBody(memberIds)),
    }
  );
  if (!response.ok) {
    return response;
  }
  return ok(undefined);
}

export async function getMessage(
  conversationId: string,
  messageId: string
): Promise<Result<ThreadMessage>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;

  const url = CHATSVC_API.singleMessage(region, conversationId, messageId, baseUrl);

  const response = await httpRequest<RawChatsvcMessage>(
    url,
    {
      method: 'GET',
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
    }
  );

  if (!response.ok) {
    return response;
  }

  const message = toThreadMessage(response.value.data, conversationId, auth.userMri);
  if (!message) {
    return err(createError(
      ErrorCode.API_ERROR,
      'Message response missing ID'
    ));
  }

  await enrichReactionNamesFromProfiles(message.reactions);

  return ok(message);
}

export function toThreadMessage(msg: RawChatsvcMessage, conversationId: string, userMri: string): ThreadMessage | null {
  const id = msg.id || msg.originalarrivaltime;
  if (!id) return null;

  const content = msg.content || '';
  const contentType = msg.messagetype || 'Text';
  const fromMri = msg.from || '';
  const displayName = msg.imdisplayname || msg.displayName;

  const timestamp = msg.originalarrivaltime ||
    msg.composetime ||
    timestampFromIdOrNow(id);

  const rootMessageId = msg.rootMessageId;
  const isThreadReply = !!rootMessageId && rootMessageId !== id;

  const messageLink = /^\d+$/.test(id)
    ? buildMessageLink({
        conversationId,
        messageId: id,
        tenantId: getTenantId() ?? undefined,
        parentMessageId: isThreadReply ? rootMessageId : undefined,
        teamsBaseUrl: getTeamsBaseUrl(),
      })
    : undefined;

  const systemEvent = parseSystemEvent(contentType, content);
  const reply = systemEvent ? { content } : splitReplyQuote(content);
  const keepsLinks = !systemEvent || systemEvent.type === 'call_recording' || systemEvent.type === 'call_transcript';
  const links = keepsLinks ? extractLinks(reply.content) : [];
  const attachments = systemEvent ? [] : extractAttachments(msg);

  const when = formatHumanReadableDate(timestamp);
  const { reactions, reactionSummary } = parseReactions(msg);

  return {
    id,
    content: systemEvent ? systemEvent.summary : stripHtml(reply.content),
    contentType,
    systemEvent: systemEvent?.type,
    replyTo: reply.quote,
    sender: {
      mri: fromMri,
      displayName,
    },
    timestamp,
    when: when || undefined,
    conversationId,
    clientMessageId: msg.clientmessageid,
    isFromMe: fromMri === userMri,
    messageLink,
    links: links.length > 0 ? links : undefined,
    attachments: attachments.length > 0 ? attachments : undefined,
    threadRootId: isThreadReply ? rootMessageId : undefined,
    isThreadReply: isThreadReply || undefined,
    reactions,
    reactionSummary,
  };
}

export async function getThreadMessages(
  conversationId: string,
  options: { limit?: number; startTime?: number; order?: 'asc' | 'desc'; replyToMessageId?: string; cursor?: string } = {}
): Promise<Result<GetThreadResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const limit = options.limit ?? 50;

  const url = buildThreadMessagesUrl(
    CHATSVC_API.messages(region, conversationId, options.replyToMessageId, baseUrl),
    { limit, startTime: options.startTime, cursor: options.cursor }
  );

  const response = await httpRequest<{ messages?: unknown[]; _metadata?: { backwardLink?: string } }>(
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
  if (!Array.isArray(rawMessages) || rawMessages.length === 0) {
    return ok({
      conversationId,
      messages: [],
    });
  }
  const olderCursor = cursorFromBackwardLink(response.value.data._metadata?.backwardLink);

  const messages: ThreadMessage[] = [];

  for (const raw of rawMessages) {
    const msg = raw as RawChatsvcMessage;

    const messageType = msg.messagetype;
    if (!messageType || messageType.startsWith('Control/') || messageType === 'ThreadActivity/AddMember') {
      continue;
    }

    if (msg.properties?.deletetime) {
      continue;
    }

    const message = toThreadMessage(msg, conversationId, auth.userMri);
    if (message) messages.push(message);
  }

  const allReactions = messages.flatMap(m => m.reactions ?? []);
  await enrichReactionNamesFromProfiles(allReactions);

  const order = options.order ?? 'desc';
  if (order === 'asc') {
    messages.sort((a, b) => new Date(a.timestamp).getTime() - new Date(b.timestamp).getTime());
  } else {
    messages.sort((a, b) => new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime());
  }

  return ok({
    conversationId,
    messages,
    olderCursor,
  });
}

export function buildThreadMessagesUrl(
  baseUrl: string,
  options: { limit: number; startTime?: number; cursor?: string }
): string {
  const params = new URLSearchParams(options.cursor ?? '');
  params.delete('view');
  params.set('pageSize', String(options.limit));
  if (!options.cursor && options.startTime) {
    params.set('startTime', String(options.startTime));
  }
  return `${baseUrl}?view=msnp24Equivalent|supportsMessageProperties&${params}`;
}

export function cursorFromBackwardLink(backwardLink: string | undefined): string | undefined {
  if (!backwardLink) return undefined;
  try {
    const params = new URL(backwardLink).searchParams;
    params.delete('view');
    params.delete('pageSize');
    return params.toString() || undefined;
  } catch {
    return undefined;
  }
}

export async function editMessage(
  conversationId: string,
  messageId: string,
  newContent: string,
  contentType: ContentType = 'markdown'
): Promise<Result<EditMessageResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const displayName = getUserDisplayName() || 'User';

  const resolved = resolveMessageContent(newContent, contentType);

  const body: Record<string, unknown> = {
    id: messageId,
    type: 'Message',
    conversationid: conversationId,
    content: resolved.content,
    messagetype: resolved.messagetype,
    contenttype: 'text',
    imdisplayname: displayName,
  };

  if (resolved.mentions.length > 0) {
    body.properties = {
      mentions: buildMentionsProperty(resolved.mentions),
    };
  }

  const url = CHATSVC_API.editMessage(region, conversationId, messageId, baseUrl);

  const response = await httpRequest<unknown>(
    url,
    {
      method: 'PUT',
      headers: getMessagingHeaders(auth.skypeToken, auth.authToken, baseUrl),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return response;
  }

  return ok({
    messageId,
    conversationId,
  });
}

export async function deleteMessage(
  conversationId: string,
  messageId: string
): Promise<Result<DeleteMessageResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const url = CHATSVC_API.deleteMessage(region, conversationId, messageId, baseUrl);

  const response = await httpRequest<unknown>(
    url,
    {
      method: 'DELETE',
      headers: getMessagingHeaders(auth.skypeToken, auth.authToken, baseUrl),
    }
  );

  if (!response.ok) {
    return response;
  }

  return ok({
    messageId,
    conversationId,
  });
}

export async function getConversationProperties(
  conversationId: string
): Promise<Result<{ displayName?: string; conversationType?: string; groupId?: string }>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const url = CHATSVC_API.conversation(region, conversationId, baseUrl) + '?view=msnp24Equivalent';

  const response = await httpRequest<RawConversationResponse>(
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
  const threadProps = data.threadProperties;
  const productType = threadProps?.productThreadType;

  let displayName: string | undefined;

  if (threadProps?.topicThreadTopic) {
    displayName = threadProps.topicThreadTopic as string;
  }

  if (!displayName && threadProps?.topic) {
    displayName = threadProps.topic as string;
  }

  if (!displayName && threadProps?.spaceThreadTopic) {
    displayName = threadProps.spaceThreadTopic as string;
  }

  if (!displayName && threadProps?.threadtopic) {
    displayName = threadProps.threadtopic as string;
  }

  if (!displayName) {
    const members = data.members as Array<Record<string, unknown>> | undefined;
    if (members && members.length > 0) {
      const otherMembers = members
        .filter(m => m.mri !== auth.userMri && m.id !== auth.userMri)
        .map(m => (m.friendlyName || m.displayName || m.name) as string | undefined)
        .filter((name): name is string => !!name);

      if (otherMembers.length > 0) {
        displayName = otherMembers.length <= 3
          ? otherMembers.join(', ')
          : `${otherMembers.slice(0, 3).join(', ')} + ${otherMembers.length - 3} more`;
      }
    }
  }

  let conversationType: string | undefined;

  if (productType) {
    if (productType === 'Meeting') {
      conversationType = 'Meeting';
    } else if (productType.includes('Channel') || productType === 'TeamsTeam') {
      conversationType = 'Channel';
    } else if (productType === 'Chat' || productType === 'OneOnOne') {
      conversationType = 'Chat';
    }
  }

  if (!conversationType) {
    if (conversationId.includes('meeting_')) {
      conversationType = 'Meeting';
    } else if (threadProps?.groupId) {
      conversationType = 'Channel';
    } else if (conversationId.includes('@thread.tacv2') || conversationId.includes('@thread.v2')) {
      conversationType = 'Chat';
    } else if (conversationId.startsWith('8:')) {
      conversationType = 'Chat';
    }
  }

  return ok({ displayName, conversationType, groupId: threadProps?.groupId });
}

export async function extractParticipantNames(
  conversationId: string
): Promise<Result<string | undefined>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return ok(undefined);
  }
  const { auth, region, baseUrl } = authResult.value;
  let url = CHATSVC_API.messages(region, conversationId, undefined, baseUrl);
  url += '?view=msnp24Equivalent&pageSize=10';

  const response = await httpRequest<{ messages?: unknown[] }>(
    url,
    {
      method: 'GET',
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
    }
  );

  if (!response.ok) {
    return ok(undefined);
  }

  const messages = response.value.data.messages;
  if (!messages || messages.length === 0) {
    return ok(undefined);
  }

  const senderNames = new Set<string>();
  for (const msg of messages) {
    const m = msg as RawChatsvcMessage;
    const fromMri = m.from || '';
    const displayName = m.imdisplayname;

    if (fromMri === auth.userMri || !displayName) {
      continue;
    }

    senderNames.add(displayName);
  }

  if (senderNames.size === 0) {
    return ok(undefined);
  }

  const names = Array.from(senderNames);
  const result = names.length <= 3
    ? names.join(', ')
    : `${names.slice(0, 3).join(', ')} + ${names.length - 3} more`;

  return ok(result);
}

export function getOneOnOneChatId(
  otherUserIdentifier: string
): Result<GetOneOnOneChatResult> {
  const authResult = requireMessageAuth();
  if (!authResult.ok) {
    return authResult;
  }
  const auth = authResult.value;

  const currentUserId = extractObjectId(auth.userMri);
  if (!currentUserId) {
    return err(createError(
      ErrorCode.AUTH_REQUIRED,
      'Could not extract user ID from session. Please try logging in again.'
    ));
  }

  const otherUserId = extractObjectId(otherUserIdentifier);
  if (!otherUserId) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      `Invalid user identifier: ${otherUserIdentifier}. Expected MRI (8:orgid:guid), ID with tenant (guid@tenant), or raw GUID.`
    ));
  }

  const conversationId = buildOneOnOneConversationId(currentUserId, otherUserId);

  if (!conversationId) {
    return err(createError(
      ErrorCode.UNKNOWN,
      'Failed to construct conversation ID.'
    ));
  }

  return ok({
    conversationId,
    otherUserId,
    currentUserId,
  });
}

export async function createGroupChat(
  memberIdentifiers: string[],
  topic?: string
): Promise<Result<CreateGroupChatResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;

  if (!memberIdentifiers || memberIdentifiers.length < 2) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      'Group chat requires at least 2 other members. For 1:1 chats, use teams_get_chat instead.'
    ));
  }

  const uniqueIdentifiers = new Set(memberIdentifiers);
  if (uniqueIdentifiers.size !== memberIdentifiers.length) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      'Duplicate members detected in group chat request.'
    ));
  }

  if (memberIdentifiers.length > 250) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      'Group chat cannot have more than 250 members.'
    ));
  }

  const memberMris: string[] = [auth.userMri];

  for (const identifier of memberIdentifiers) {
    const objectId = extractObjectId(identifier);
    if (!objectId) {
      return err(createError(
        ErrorCode.INVALID_INPUT,
        `Invalid user identifier: ${identifier}. Expected MRI (8:orgid:guid), ID with tenant (guid@tenant), or raw GUID.`
      ));
    }
    
    const mri = identifier.startsWith(MRI_ORGID_PREFIX) 
      ? identifier 
      : `${MRI_ORGID_PREFIX}${objectId}`;
    memberMris.push(mri);
  }

  const body: Record<string, unknown> = {
    members: memberMris.map(mri => ({
      id: mri,
      role: 'Admin',
    })),
    properties: {
      threadType: 'chat',
    },
  };

  if (topic) {
    (body.properties as Record<string, unknown>).topic = topic;
  }

  const url = CHATSVC_API.createThread(region, baseUrl);

  const response = await httpRequest<RawCreateThreadResponse>(
    url,
    {
      method: 'POST',
      headers: {
        ...getMessagingHeaders(auth.skypeToken, auth.authToken, baseUrl),
        'Accept': 'application/json',
      },
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return response;
  }

  // Note: Sometimes the API returns an empty body {} but includes the ID in the Location header
  const responseData = response.value.data;
  let conversationId = responseData.threadResource?.id
    || responseData.id
    || responseData.threadId;
  
  if (!conversationId) {
    const locationHeader = response.value.headers.get('location');
    if (locationHeader) {
      const match = locationHeader.match(/threads\/(19:[^/]+)/);
      if (match) {
        conversationId = match[1];
      }
    }
  }
  
  if (!conversationId) {
    return ok({
      conversationId: '(created - check Teams for conversation ID)',
      members: memberMris,
      topic,
      note: 'Group chat created successfully but API did not return the conversation ID. Check Teams to find the new chat.',
    });
  }

  return ok({
    conversationId,
    members: memberMris,
    topic,
  });
}

function timestampFromIdOrNow(id: string): string {
  const parsed = parseInt(id, 10);
  return !isNaN(parsed) && parsed > 0 ? new Date(parsed).toISOString() : new Date().toISOString();
}

/**
 * Builds the HTML for a single mention.
 * 
 * Tag mentions use a span-only format; person mentions include a readonly wrapper.
 */
export function buildMentionHtml(displayName: string, itemId: number, mri: string): string {
  const spanHtml = `<span itemtype="http://schema.skype.com/Mention" itemscope itemid="${itemId}">${escapeHtmlChars(displayName)}</span>`;
  if (isTagMention(mri)) {
    return spanHtml;
  }
  return `<readonly class="skipProofing" itemtype="http://schema.skype.com/Mention" contenteditable="false" spellcheck="false">${spanHtml}</readonly>`;
}

export function buildMentionsProperty(mentions: Mention[]): string {
  const mentionObjects = mentions.map((mention, index) => ({
    '@type': 'http://schema.skype.com/Mention',
    'itemid': String(index),
    'mri': getActualMri(mention.mri),
    'mentionType': isTagMention(mention.mri) ? 'tag' : 'person',
    'displayName': mention.displayName,
  }));
  return JSON.stringify(mentionObjects);
}

export function parseContentWithMentionsAndLinks(content: string): { html: string; mentions: Mention[] } {
  const mentionPattern = /@\[([^\]]+)\]\(([^)]+)\)/g;
  const linkPattern = /(?<!@)\[([^\]]+)\]\((https?:\/\/[^)\s]+|mailto:[^)\s]+)\)/g;
  
  interface Match {
    index: number;
    length: number;
    type: 'mention' | 'link';
    text: string;
    target: string;
  }
  
  const findAll = (pattern: RegExp, type: 'mention' | 'link'): Match[] => {
    const results: Match[] = [];
    let match;
    while ((match = pattern.exec(content)) !== null) {
      results.push({
        index: match.index,
        length: match[0].length,
        type,
        text: match[1],
        target: match[2],
      });
    }
    return results;
  };
  
  const matches = [
    ...findAll(mentionPattern, 'mention'),
    ...findAll(linkPattern, 'link'),
  ].sort((a, b) => a.index - b.index);
  
  if (matches.length === 0) {
    return { html: markdownToTeamsHtml(content), mentions: [] };
  }
  
  const mentions: Mention[] = [];
  const placeholders: Map<string, string> = new Map();
  let mentionId = 0;
  
  let placeholderContent = content;
  for (let i = matches.length - 1; i >= 0; i--) {
    const m = matches[i];
    const placeholder = `\uE000MCP_PH_${i}\uE001`;
    
    let html: string;
    if (m.type === 'mention') {
      mentions.push({ mri: m.target, displayName: m.text });
      html = buildMentionHtml(m.text, mentionId, m.target);
      mentionId++;
    } else {
      const safeText = escapeHtmlChars(m.text);
      const safeUrl = sanitizeLinkUrl(m.target).replace(/"/g, '&quot;');
      html = `<a href="${safeUrl}">${safeText}</a>`;
    }
    placeholders.set(placeholder, html);
    
    placeholderContent = placeholderContent.substring(0, m.index) + placeholder + placeholderContent.substring(m.index + m.length);
  }
  
  mentions.reverse();
  
  let result = markdownToTeamsHtml(placeholderContent);
  
  for (const [placeholder, html] of placeholders) {
    result = result.replace(placeholder, html);
  }
  
  return { html: result, mentions };
}

export type ContentType = 'auto' | 'text' | 'html' | 'markdown';

export interface ResolvedContent {
  content: string;
  messagetype: 'Text' | 'RichText/Html';
  mentions: Mention[];
}

function hasMentionOrLink(content: string): boolean {
  return (
    /@\[[^\]]+\]\([^)]+\)/.test(content) ||
    /(?<!@)\[[^\]]+\]\((?:https?:\/\/|mailto:)[^)\s]+\)/.test(content)
  );
}

export function resolveMessageContent(
  content: string,
  contentType: ContentType = 'markdown'
): ResolvedContent {
  switch (contentType) {
    case 'text':
      return { content, messagetype: 'Text', mentions: [] };
    case 'html':
      return { content, messagetype: 'RichText/Html', mentions: [] };
    case 'auto':
      if (!hasMarkdownFormatting(content) && !hasMentionOrLink(content)) {
        return { content, messagetype: 'Text', mentions: [] };
      }
    // eslint-disable-next-line no-fallthrough
    case 'markdown':
    default: {
      const parsed = parseContentWithMentionsAndLinks(content);
      return { content: parsed.html, messagetype: 'RichText/Html', mentions: parsed.mentions };
    }
  }
}

export function parseScheduleTime(
  input: string,
  now: number = Date.now()
): Result<{ iso: string; epochMs: number }> {
  const trimmed = input.trim();
  if (!trimmed) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      'Schedule time cannot be empty. Use ISO 8601, e.g. "2026-04-11T09:00:00Z".'
    ));
  }
  let normalized = trimmed.replace(' ', 'T');
  const hasTimezone = /(?:Z|[+-]\d{2}:?\d{2})$/.test(normalized);
  if (!hasTimezone) normalized += 'Z';

  const epochMs = Date.parse(normalized);
  if (Number.isNaN(epochMs)) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      `Invalid schedule time: "${input}". Use ISO 8601, e.g. "2026-04-11T09:00:00Z".`
    ));
  }
  if (epochMs <= now) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      `Schedule time "${input}" is in the past.`
    ));
  }
  return ok({ iso: new Date(epochMs).toISOString(), epochMs });
}

/**
 * Builds the chatsvc `/drafts` request body for a scheduled message — the same
 * mechanism the Teams web client uses. `sendAt` must be epoch milliseconds.
 */
export function buildScheduledDraftBody(opts: {
  conversationId: string;
  content: string;
  messagetype: 'Text' | 'RichText/Html';
  epochMs: number;
  userMri: string;
  isoNow: string;
  conversationLink: string;
  clientMessageId: string;
}): Record<string, unknown> {
  return {
    draftDetails: { sendAt: opts.epochMs },
    draftType: 'ScheduledDraft',
    innerThreadId: opts.conversationId,
    message: {
      id: '-1',
      type: 'Message',
      conversationid: opts.conversationId,
      conversationLink: opts.conversationLink,
      from: opts.userMri,
      fromUserId: opts.userMri,
      composetime: opts.isoNow,
      originalarrivaltime: opts.isoNow,
      content: opts.content,
      messagetype: opts.messagetype,
      contenttype: 'Text',
      imdisplayname: '',
      clientmessageid: opts.clientMessageId,
      properties: {
        importance: '',
        subject: '',
        title: '',
        cards: '[]',
        links: '[]',
        mentions: '[]',
        onbehalfof: null,
        files: '[]',
        policyViolation: null,
        draftId: opts.clientMessageId,
      },
      draftDetails: { sendAt: opts.epochMs },
      threadtype: 'streamofdrafts',
      innerThreadId: opts.conversationId,
    },
  };
}

export function extractOneOnOneMemberIds(conversationId: string): string[] | null {
  const match = /^19:(.+)@unq\.gbl\.spaces$/.exec(conversationId);
  if (!match) return null;
  const parts = match[1].split('_');
  if (parts.length !== 2 || parts.some(p => p.length === 0)) return null;
  return parts;
}

export function buildOneOnOneThreadBody(memberIds: string[]): Record<string, unknown> {
  return {
    members: memberIds.map(id => ({ id: `${MRI_ORGID_PREFIX}${id}`, role: 'Admin' })),
    properties: {
      threadType: 'chat',
      fixedRoster: 'true',
      uniquerosterthread: 'true',
    },
  };
}

export interface WaitForReplyResult {
  timedOut: boolean;
  after: string;
  nextAfter: string;
  newMessages: ThreadMessage[];
  polls: number;
  waitedSeconds: number;
}

export interface WaitForReplyOptions {
  after?: string;
  maxWaitSeconds?: number;
  intervalSeconds?: number;
  includeSelf?: boolean;
  limit?: number;
}

export function clampWaitParams(
  maxWaitSeconds: number,
  intervalSeconds: number
): { maxWait: number; interval: number } {
  const maxWait = Math.min(Math.max(Math.floor(maxWaitSeconds), 1), MAX_WAIT_SECONDS);
  const interval = Math.min(Math.max(Math.floor(intervalSeconds), 1), maxWait);
  return { maxWait, interval };
}

function parseMessageId(id: string): number | null {
  const n = Number(id);
  return Number.isFinite(n) ? n : null;
}

export function selectNewMessages<T extends { id: string; isFromMe?: boolean }>(
  messages: readonly T[],
  afterId: number,
  includeSelf: boolean
): T[] {
  return messages
    .filter(m => {
      const id = parseMessageId(m.id);
      if (id === null || id <= afterId) return false;
      if (!includeSelf && m.isFromMe) return false;
      return true;
    })
    .sort((a, b) => (parseMessageId(a.id) ?? 0) - (parseMessageId(b.id) ?? 0));
}

export function resolveWaitBaseline(
  messages: readonly { id: string; isFromMe?: boolean }[]
): number {
  let ownMax = 0;
  let anyMax = 0;
  for (const m of messages) {
    const id = parseMessageId(m.id);
    if (id === null) continue;
    anyMax = Math.max(anyMax, id);
    if (m.isFromMe) ownMax = Math.max(ownMax, id);
  }
  return ownMax > 0 ? ownMax : anyMax;
}

const sleep = (ms: number): Promise<void> => new Promise(resolve => setTimeout(resolve, ms));

export async function waitForReply(
  conversationId: string,
  options: WaitForReplyOptions = {}
): Promise<Result<WaitForReplyResult>> {
  const { after, includeSelf = false, limit = 50 } = options;
  const { maxWait, interval } = clampWaitParams(
    options.maxWaitSeconds ?? DEFAULT_WAIT_SECONDS,
    options.intervalSeconds ?? DEFAULT_WAIT_INTERVAL_SECONDS
  );

  let afterId: number;
  if (after !== undefined) {
    const parsed = parseMessageId(after);
    if (parsed === null) {
      return err(createError(
        ErrorCode.INVALID_INPUT,
        `'after' must be a numeric Teams message ID (got "${after}"). Use the id of a message from teams_get_thread.`
      ));
    }
    afterId = parsed;
  } else {
    const initial = await getThreadMessages(conversationId, { limit, order: 'desc' });
    if (!initial.ok) return initial;
    afterId = resolveWaitBaseline(initial.value.messages);
  }

  const start = Date.now();
  const deadline = start + maxWait * 1000;
  let polls = 0;
  let newMessages: ThreadMessage[] = [];

  for (;;) {
    polls++;
    const page = await getThreadMessages(conversationId, { limit, order: 'asc' });
    if (!page.ok) return page;
    newMessages = selectNewMessages(page.value.messages, afterId, includeSelf);
    if (newMessages.length > 0) break;
    const remaining = deadline - Date.now();
    if (remaining <= 0) break;
    await sleep(Math.min(interval * 1000, remaining));
  }

  const nextAfter = newMessages.length > 0
    ? newMessages[newMessages.length - 1].id
    : String(afterId);
  const waitedSeconds = Math.round((Date.now() - start) / 1000);

  return ok({
    timedOut: newMessages.length === 0,
    after: String(afterId),
    nextAfter,
    newMessages,
    polls,
    waitedSeconds,
  });
}

async function enrichReactionNamesFromProfiles(reactions?: Reaction[]): Promise<void> {
  if (!reactions || reactions.length === 0) return;

  const unresolvedMris = reactions
    .filter(r => !r.user.displayName && r.user.mri)
    .map(r => r.user.mri);

  if (unresolvedMris.length === 0) return;

  const uniqueMris = [...new Set(unresolvedMris)];
  const nameMap = await resolveNames(uniqueMris);

  if (nameMap.size === 0) return;

  for (const reaction of reactions) {
    if (!reaction.user.displayName) {
      const name = nameMap.get(reaction.user.mri);
      if (name) reaction.user.displayName = name;
    }
  }
}

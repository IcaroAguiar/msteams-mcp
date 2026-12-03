
import type { ExtractedLink } from '../types/teams.js';
import { extractLinks, stripHtml } from './parsers-html.js';
import { extractActivityTimestamp, buildMessageLink, type LinkContext } from './parsers-identifiers.js';


export interface VirtualConversationItem {
  id: string;
  content: string;
  contentType: string;
  sender: {
    mri: string;
    displayName?: string;
  };
  timestamp: string;
  sourceConversationId: string;
  sourceReferenceId?: string;
  messageLink?: string;
  links?: ExtractedLink[];
}

/**
 * Parses a raw message from a virtual conversation (48:saved, 48:threads, etc).
 * 
 * Virtual conversations contain references to messages in other conversations.
 * The clumpId field contains the source conversation ID, and secondaryReferenceId
 * contains a composite key with the source message/post ID.
 * 
 * @param msg - Raw message object from virtual conversation API
 * @param referencePattern - Regex to extract source ID from secondaryReferenceId
 * @returns Parsed virtual conversation item, or null if message should be skipped
 */
export function parseVirtualConversationMessage(
  msg: Record<string, unknown>,
  referencePattern: RegExp,
  linkContext?: LinkContext
): VirtualConversationItem | null {
  const messageType = msg.messagetype as string || msg.type as string;
  if (!messageType || messageType.startsWith('Control/')) {
    return null;
  }

  const id = msg.id as string;
  if (!id) return null;

  const content = msg.content as string || '';
  const contentType = messageType || 'Text';

  const fromMri = msg.from as string || '';
  const displayName = msg.imdisplayname as string || msg.displayName as string;

  const timestamp = extractActivityTimestamp(msg);
  if (!timestamp) return null;

  const sourceConversationId = msg.clumpId as string || '';
  
  let sourceReferenceId: string | undefined;
  const secondaryRef = msg.secondaryReferenceId as string;
  if (secondaryRef) {
    const match = secondaryRef.match(referencePattern);
    if (match) {
      sourceReferenceId = match[1];
    }
  }

  const messageLink = sourceConversationId && sourceReferenceId
    ? buildMessageLink({
        conversationId: sourceConversationId,
        messageId: sourceReferenceId,
        tenantId: linkContext?.tenantId,
        teamsBaseUrl: linkContext?.teamsBaseUrl,
      })
    : undefined;

  const links = extractLinks(content);

  return {
    id,
    content: stripHtml(content),
    contentType,
    sender: {
      mri: fromMri,
      displayName,
    },
    timestamp,
    sourceConversationId,
    sourceReferenceId,
    messageLink,
    links: links.length > 0 ? links : undefined,
  };
}


export interface TranscriptEntry {
  startTime: string;
  endTime: string;
  speaker: string;
  text: string;
}

export function formatTranscriptText(entries: TranscriptEntry[]): string {
  if (entries.length === 0) return '';
  
  const blocks: string[] = [];
  let currentSpeaker: string | null = null;
  let currentTexts: string[] = [];
  let blockStartTime = '';
  
  for (const entry of entries) {
    if (entry.speaker !== currentSpeaker) {
      if (currentTexts.length > 0) {
        const prefix = currentSpeaker
          ? `[${blockStartTime}] ${currentSpeaker}:`
          : `[${blockStartTime}]`;
        blocks.push(`${prefix}\n${currentTexts.join(' ')}`);
      }
      currentSpeaker = entry.speaker;
      currentTexts = [entry.text];
      blockStartTime = entry.startTime;
    } else {
      currentTexts.push(entry.text);
    }
  }
  
  if (currentTexts.length > 0) {
    const prefix = currentSpeaker
      ? `[${blockStartTime}] ${currentSpeaker}:`
      : `[${blockStartTime}]`;
    blocks.push(`${prefix}\n${currentTexts.join(' ')}`);
  }
  
  return blocks.join('\n\n');
}

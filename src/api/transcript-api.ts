
import { httpRequest } from '../utils/http.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { requireSubstrateTokenAsync } from '../utils/auth-guards.js';
import { formatTranscriptText, type TranscriptEntry } from '../utils/parsers.js';


export interface TranscriptResult {
  meetingTitle?: string;
  threadId: string;
  recordingStartTime?: string;
  recordingEndTime?: string;
  entries: TranscriptEntry[];
  formattedText: string;
  entryCount: number;
  speakers: string[];
}


const WORKING_SET_FILES_URL = 'https://substrate.office.com/api/beta/me/WorkingSetFiles/';

const WORKING_SET_SELECT = [
  'SharePointItem',
  'Visualization',
  'ItemProperties/Default/MeetingCallId',
  'ItemProperties/Default/DriveId',
  'ItemProperties/Default/RecordingStartDateTime',
  'ItemProperties/Default/RecordingEndDateTime',
  'ItemProperties/Default/TranscriptJson',
  'ItemProperties/Default/DocumentLink',
].join(',');


export async function getTranscriptContent(
  threadId: string,
  meetingDate?: string
): Promise<Result<TranscriptResult>> {
  const authResult = await requireSubstrateTokenAsync();
  if (!authResult.ok) return authResult;
  const token = authResult.value;

  let dateFilter = '';
  if (meetingDate) {
    const date = new Date(meetingDate);
    const dayBefore = new Date(date);
    dayBefore.setDate(dayBefore.getDate() - 1);
    const dayAfter = new Date(date);
    dayAfter.setDate(dayAfter.getDate() + 1);
    dateFilter = ` AND FileCreatedTime gt ${dayBefore.toISOString()} AND FileCreatedTime lt ${dayAfter.toISOString()}`;
  }

  const filter = `ItemProperties/Default/MeetingThreadId eq '${threadId}'${dateFilter}`;
  const url = `${WORKING_SET_FILES_URL}?$filter=${encodeURIComponent(filter)}&$orderby=${encodeURIComponent('FileCreatedTime desc')}&$select=${encodeURIComponent(WORKING_SET_SELECT)}`;

  const response = await httpRequest<Record<string, unknown>>(
    url,
    {
      method: 'GET',
      headers: {
        'Authorization': `Bearer ${token}`,
        'Accept': 'application/json',
        'Content-Type': 'application/json',
        'Prefer': 'substrate.flexibleschema,outlook.data-source="Substrate",exchange.behavior="SubstrateFiles"',
      },
    }
  );

  if (!response.ok) {
    return response;
  }

  const data = response.value.data;
  const items = data.value as Array<Record<string, unknown>> | undefined;

  if (!items || items.length === 0) {
    return err(createError(
      ErrorCode.NOT_FOUND,
      'No recording found for this meeting. Transcription may not have been enabled, or the recording has not finished processing.',
      { suggestions: [
        'Check that transcription/recording was enabled during the meeting',
        'Wait a few minutes if the meeting just ended',
        'The meeting organiser must have recording enabled',
      ] }
    ));
  }

  const item = items[0];
  const props = (item.ItemProperties as Record<string, unknown>)?.Default as Record<string, unknown> | undefined;
  const viz = item.Visualization as Record<string, unknown> | undefined;

  const transcriptJsonStr = props?.TranscriptJson as string | undefined;
  if (!transcriptJsonStr) {
    return err(createError(
      ErrorCode.NOT_FOUND,
      'Recording found but no transcript available. Transcription may not have been enabled for this meeting.',
      { suggestions: ['Check that transcription was enabled during the meeting'] }
    ));
  }

  let transcriptData: { entries?: Array<Record<string, unknown>> };
  try {
    transcriptData = JSON.parse(transcriptJsonStr);
  } catch (parseError) {
    return err(createError(
      ErrorCode.UNKNOWN,
      `Failed to parse transcript data: ${parseError instanceof Error ? parseError.message : 'unknown error'}`,
    ));
  }

  const rawEntries = transcriptData.entries || [];
  if (rawEntries.length === 0) {
    return err(createError(
      ErrorCode.NOT_FOUND,
      'Transcript is empty — no speech was detected during the meeting.',
    ));
  }

  // Substrate returns timestamps with microsecond precision (extra 4 trailing zeros) — normalise to milliseconds
  const entries: TranscriptEntry[] = rawEntries.map(e => ({
    startTime: (e.startOffset as string || '').replace(/0{4}$/, ''),
    endTime: (e.endOffset as string || '').replace(/0{4}$/, ''),
    speaker: e.speakerDisplayName as string || '',
    text: e.text as string || '',
  }));

  const formattedText = formatTranscriptText(entries);
  const speakers = [...new Set(entries.map(e => e.speaker).filter(s => s.length > 0))];

  return ok({
    meetingTitle: viz?.Title as string | undefined,
    threadId,
    recordingStartTime: props?.RecordingStartDateTime as string | undefined,
    recordingEndTime: props?.RecordingEndDateTime as string | undefined,
    entries,
    formattedText,
    entryCount: entries.length,
    speakers,
  });
}


import { httpRequest } from '../utils/http.js';
import { CALENDAR_API, getTeamsHeaders } from '../utils/api-config.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { requireSkypeSpacesAuth, getRegionConfig } from '../utils/auth-guards.js';
import {
  DEFAULT_MEETING_LIMIT,
  DEFAULT_MEETING_DAYS_AHEAD,
} from '../constants.js';


interface MeetingOrganizer {
  name: string;
  email: string;
}

interface Meeting {
  id: string;
  subject: string;
  startTime: string;
  endTime: string;
  organizer: MeetingOrganizer;
  location?: string;
  isOnlineMeeting: boolean;
  joinUrl?: string;
  threadId?: string;
  myResponse: 'None' | 'Accepted' | 'Tentative' | 'Declined';
  showAs: 'Free' | 'Busy' | 'Tentative' | 'OutOfOffice' | 'Unknown';
  isOrganizer: boolean;
  eventType: string;
}

export interface CalendarViewOptions {
  startDate?: string;
  endDate?: string;
  limit?: number;
}

export interface CalendarViewResult {
  count: number;
  meetings: Meeting[];
}


function parseMeeting(raw: Record<string, unknown>): Meeting {
  let threadId: string | undefined;
  const skypeTeamsData = raw.skypeTeamsData as string | undefined;
  if (skypeTeamsData) {
    try {
      const parsed = JSON.parse(skypeTeamsData) as Record<string, unknown>;
      threadId = parsed.cid as string | undefined;
    } catch {
      // Ignore parsing errors
    }
  }

  const rawResponse = raw.myResponseType as string | undefined;
  let myResponse: Meeting['myResponse'] = 'None';
  if (rawResponse === 'Accepted' || rawResponse === 'Organizer') {
    myResponse = 'Accepted';
  } else if (rawResponse === 'Tentative' || rawResponse === 'TentativelyAccepted') {
    myResponse = 'Tentative';
  } else if (rawResponse === 'Declined') {
    myResponse = 'Declined';
  }

  const rawShowAs = raw.showAs as string | undefined;
  let showAs: Meeting['showAs'] = 'Unknown';
  if (rawShowAs === 'Free') {
    showAs = 'Free';
  } else if (rawShowAs === 'Busy') {
    showAs = 'Busy';
  } else if (rawShowAs === 'Tentative') {
    showAs = 'Tentative';
  } else if (rawShowAs === 'Oof' || rawShowAs === 'OutOfOffice') {
    showAs = 'OutOfOffice';
  }

  return {
    id: raw.objectId as string,
    subject: (raw.subject as string) || '(No subject)',
    startTime: raw.startTime as string,
    endTime: raw.endTime as string,
    organizer: {
      name: (raw.organizerName as string) || 'Unknown',
      email: (raw.organizerAddress as string) || '',
    },
    location: raw.location as string | undefined,
    isOnlineMeeting: raw.isOnlineMeeting === true,
    joinUrl: raw.skypeTeamsMeetingUrl as string | undefined,
    threadId,
    myResponse,
    showAs,
    isOrganizer: raw.isOrganizer === true,
    eventType: (raw.eventType as string) || 'Single',
  };
}

function getSelectFields(): string {
  return [
    'cleanGlobalObjectId',
    'endTime',
    'eventTimeZone',
    'eventType',
    'hasAttachments',
    'iCalUid',
    'isAllDayEvent',
    'isAppointment',
    'isCancelled',
    'isOnlineMeeting',
    'isOrganizer',
    'isPrivate',
    'lastModifiedTime',
    'location',
    'myResponseType',
    'objectId',
    'organizerAddress',
    'organizerName',
    'schedulingServiceUpdateUrl',
    'showAs',
    'skypeTeamsData',
    'skypeTeamsMeetingUrl',
    'startTime',
    'subject',
  ].join(',');
}


export async function getCalendarView(
  options: CalendarViewOptions = {}
): Promise<Result<CalendarViewResult>> {
  const authResult = requireSkypeSpacesAuth();
  if (!authResult.ok) {
    return authResult;
  }
  const { skypeToken, spacesToken } = authResult.value;

  const regionConfig = getRegionConfig();
  if (!regionConfig) {
    return err(createError(
      ErrorCode.AUTH_REQUIRED,
      'Could not determine region. Please run teams_login to authenticate.',
      { suggestions: ['Call teams_login to authenticate'] }
    ));
  }

  const now = new Date();
  const defaultEnd = new Date(now);
  defaultEnd.setDate(defaultEnd.getDate() + DEFAULT_MEETING_DAYS_AHEAD);

  const startDate = options.startDate || now.toISOString();
  const endDate = options.endDate || defaultEnd.toISOString();
  const limit = options.limit ?? DEFAULT_MEETING_LIMIT;

  const params = new URLSearchParams({
    startDate,
    endDate,
    '$top': limit.toString(),
    '$count': 'true',
    '$skip': '0',
    '$orderby': 'startTime asc',
    '$filter': 'isAppointment eq false and isAllDayEvent eq false and isCancelled eq false',
    '$select': getSelectFields(),
  });

  const calendarUrl = CALENDAR_API.calendarView(regionConfig.regionPartition, regionConfig.hasPartition, regionConfig.teamsBaseUrl);
  const url = `${calendarUrl}?${params.toString()}`;

  const response = await httpRequest<Record<string, unknown>>(
    url,
    {
      method: 'GET',
      headers: {
        ...getTeamsHeaders(regionConfig.teamsBaseUrl),
        'Authentication': `skypetoken=${skypeToken}`,
        'Authorization': `Bearer ${spacesToken}`,
      },
    }
  );

  if (!response.ok) {
    return response;
  }

  const data = response.value.data;
  const rawMeetings = data.value as Array<Record<string, unknown>> | undefined;

  if (!rawMeetings || !Array.isArray(rawMeetings)) {
    return ok({
      count: 0,
      meetings: [],
    });
  }

  const meetings = rawMeetings.map(parseMeeting);

  return ok({
    count: meetings.length,
    meetings,
  });
}

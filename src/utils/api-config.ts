
import { NOTIFICATIONS_ID } from '../constants.js';


export const DEFAULT_TEAMS_BASE_URL = 'https://teams.microsoft.com';

export const DEFAULT_SUBSTRATE_BASE_URL = 'https://substrate.office.com';

const DEFAULT_ASSIGNMENTS_BASE_URL = 'https://assignments.edu.cloud.microsoft';


export const SUBSTRATE_API = {
  search: `${DEFAULT_SUBSTRATE_BASE_URL}/searchservice/api/v2/query`,
  
  suggestions: `${DEFAULT_SUBSTRATE_BASE_URL}/search/api/v1/suggestions`,
  
  frequentContacts: `${DEFAULT_SUBSTRATE_BASE_URL}/search/api/v1/suggestions?scenario=peoplecache`,
  
  peopleSearch: `${DEFAULT_SUBSTRATE_BASE_URL}/search/api/v1/suggestions?scenario=powerbar`,
  
  channelSearch: `${DEFAULT_SUBSTRATE_BASE_URL}/search/api/v1/suggestions?scenario=powerbar&setflight=TurnOffMPLSuppressionTeams,EnableTeamsChannelDomainPowerbar&domain=TeamsChannel`,
} as const;


export const CHATSVC_API = {
  messages: (region: string, conversationId: string, replyToMessageId?: string, baseUrl = DEFAULT_TEAMS_BASE_URL) => {
    const conversationPath = replyToMessageId
      ? `${conversationId};messageid=${replyToMessageId}`
      : conversationId;
    return `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationPath)}/messages`;
  },
  
  conversation: (region: string, conversationId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}`,
  
  messageMetadata: (region: string, conversationId: string, messageId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/rcmetadata/${messageId}`,
  
  editMessage: (region: string, conversationId: string, messageId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/messages/${messageId}`,
  
  deleteMessage: (region: string, conversationId: string, messageId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/messages/${messageId}?behavior=softDelete`,
  
  consumptionHorizons: (region: string, threadId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/threads/${encodeURIComponent(threadId)}/consumptionhorizons`,
  
  updateConsumptionHorizon: (region: string, conversationId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/properties?name=consumptionhorizon`,
  
  activityFeed: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(NOTIFICATIONS_ID)}/messages`,
  
  messageEmotions: (region: string, conversationId: string, messageId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/messages/${messageId}/properties?name=emotions`,
  
  createThread: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/threads`,
  
  singleMessage: (region: string, conversationId: string, messageId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/messages/${messageId}`,

  conversations: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations?view=msnp24Equivalent&pageSize=200`,

  drafts: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/drafts`,
} as const;


export const CALENDAR_API = {
  calendarView: (regionPartition: string, hasPartition: boolean, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    hasPartition
      ? `${baseUrl}/api/mt/part/${regionPartition}/v2.1/me/calendars/calendarView`
      : `${baseUrl}/api/mt/${regionPartition}/v2.1/me/calendars/calendarView`,
} as const;


export const MT_API = {
  fetchShortProfile: (regionPartition: string, hasPartition: boolean, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    hasPartition
      ? `${baseUrl}/api/mt/part/${regionPartition}/beta/users/fetchShortProfile?isMailAddress=false&enableGuest=true&skypeTeamsInfo=true`
      : `${baseUrl}/api/mt/${regionPartition}/beta/users/fetchShortProfile?isMailAddress=false&enableGuest=true&skypeTeamsInfo=true`,
} as const;


export const TAGS_API = {
  teamTags: (regionPartition: string, hasPartition: boolean, teamId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    hasPartition
      ? `${baseUrl}/api/mt/part/${regionPartition}/beta/teams/${encodeURIComponent(teamId)}/tags`
      : `${baseUrl}/api/mt/${regionPartition}/beta/teams/${encodeURIComponent(teamId)}/tags`,
} as const;


export const CSA_API = {
  conversationFolders: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/csa/${region}/api/v1/teams/users/me/conversationFolders?supportsAdditionalSystemGeneratedFolders=true&supportsSliceItems=true`,
  
  teamsList: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/csa/${region}/api/v3/teams/users/me?isPrefetch=false&enableMembershipSummary=true`,
  
  customEmojis: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/csa/${region}/api/v1/customemoji/metadata`,
} as const;


export const ASSIGNMENTS_API = {
  myWork: (baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/me/work`,

  assignment: (classId: string, assignmentId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}`,

  submissions: (classId: string, assignmentId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/submissions`,

  submission: (classId: string, assignmentId: string, submissionId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/submissions/${encodeURIComponent(submissionId)}`,

  submissionView: (classId: string, assignmentId: string, submissionId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/submissions/${encodeURIComponent(submissionId)}/view`,

  submissionSubmit: (classId: string, assignmentId: string, submissionId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/submissions/${encodeURIComponent(submissionId)}/submit`,

  submissionUnsubmit: (classId: string, assignmentId: string, submissionId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/submissions/${encodeURIComponent(submissionId)}/unsubmit`,
} as const;


export function getTeamsHeaders(baseUrl = DEFAULT_TEAMS_BASE_URL): Record<string, string> {
  return {
    'Content-Type': 'application/json',
    'Accept': 'application/json',
    'Origin': baseUrl,
    'Referer': `${baseUrl}/`,
  };
}

export function getBearerHeaders(token: string, baseUrl = DEFAULT_TEAMS_BASE_URL): Record<string, string> {
  return {
    ...getTeamsHeaders(baseUrl),
    'Authorization': `Bearer ${token}`,
  };
}

export function getAssignmentsHeaders(token: string): Record<string, string> {
  return {
    'Authorization': `Bearer ${token}`,
    'Accept': 'application/json',
    'Content-Type': 'application/json',
    'MS-Int-AppID': 'assignments-ui',
  };
}

export function getSkypeAuthHeaders(skypeToken: string, authToken: string, baseUrl = DEFAULT_TEAMS_BASE_URL): Record<string, string> {
  return {
    ...getTeamsHeaders(baseUrl),
    'Authentication': `skypetoken=${skypeToken}`,
    'Authorization': `Bearer ${authToken}`,
  };
}

export function getCsaHeaders(skypeToken: string, csaToken: string, baseUrl = DEFAULT_TEAMS_BASE_URL): Record<string, string> {
  return {
    ...getTeamsHeaders(baseUrl),
    'Authentication': `skypetoken=${skypeToken}`,
    'Authorization': `Bearer ${csaToken}`,
  };
}

export function getMessagingHeaders(skypeToken: string, authToken: string, baseUrl = DEFAULT_TEAMS_BASE_URL): Record<string, string> {
  return {
    ...getSkypeAuthHeaders(skypeToken, authToken, baseUrl),
    'X-Ms-Client-Version': '1415/1.0.0.2025010401',
  };
}

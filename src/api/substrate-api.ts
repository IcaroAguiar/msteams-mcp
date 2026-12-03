
import { httpRequest } from '../utils/http.js';
import { SUBSTRATE_API, getBearerHeaders } from '../utils/api-config.js';
import { type Result, ok } from '../types/result.js';
import { requireSubstrateTokenAsync, getTenantId, getTeamsBaseUrl, handleSubstrateError } from '../utils/auth-guards.js';
import {
  parseSearchResults,
  parseEmailSearchResults,
  parsePeopleResults,
  parseChannelResults,
  filterChannelsByName,
  type PersonSearchResult,
  type ChannelSearchResult,
  type LinkContext,
} from '../utils/parsers.js';
import { getMyTeamsAndChannels } from './csa-api.js';
import type { TeamsSearchResult, SearchPaginationResult, EmailSearchResult } from '../types/teams.js';

export interface SearchResult {
  results: TeamsSearchResult[];
  pagination: SearchPaginationResult;
}

export interface EmailSearchResultSet {
  results: EmailSearchResult[];
  pagination: SearchPaginationResult;
  filteredCount?: number;
}

export interface PeopleSearchResult {
  results: PersonSearchResult[];
  returned: number;
}

export async function searchMessages(
  query: string,
  options: { from?: number; size?: number; maxResults?: number } = {}
): Promise<Result<SearchResult>> {
  const tokenResult = await requireSubstrateTokenAsync();
  if (!tokenResult.ok) {
    return tokenResult;
  }
  const token = tokenResult.value;

  const from = options.from ?? 0;
  const size = options.size ?? 25;

  const cvid = crypto.randomUUID();
  const logicalId = crypto.randomUUID();

  const body = {
    entityRequests: [{
      entityType: 'Message',
      contentSources: ['Teams'],
      propertySet: 'Optimized',
      fields: [
        'Extension_SkypeSpaces_ConversationPost_Extension_FromSkypeInternalId_String',
        'Extension_SkypeSpaces_ConversationPost_Extension_ThreadType_String',
        'Extension_SkypeSpaces_ConversationPost_Extension_SkypeGroupId_String',
      ],
      query: {
        queryString: `${query} AND NOT (isClientSoftDeleted:TRUE)`,
        displayQueryString: query,
      },
      from,
      size,
      topResultsCount: 5,
    }],
    QueryAlterationOptions: {
      EnableAlteration: true,
      EnableSuggestion: true,
      SupportedRecourseDisplayTypes: ['Suggestion'],
    },
    cvid,
    logicalId,
    scenario: {
      Dimensions: [
        { DimensionName: 'QueryType', DimensionValue: 'Messages' },
        { DimensionName: 'FormFactor', DimensionValue: 'general.web.reactSearch' },
      ],
      Name: 'powerbar',
    },
    timezone: Intl.DateTimeFormat().resolvedOptions().timeZone,
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.search,
    {
      method: 'POST',
      idempotent: true,
      headers: getBearerHeaders(token),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const data = response.value.data;
  const linkContext: LinkContext = {
    tenantId: getTenantId() ?? undefined,
    teamsBaseUrl: getTeamsBaseUrl(),
  };
  const { results, total } = parseSearchResults(
    data.EntitySets as unknown[] | undefined,
    linkContext
  );

  const maxResults = options.maxResults ?? size;
  const limitedResults = results.slice(0, maxResults);

  return ok({
    results: limitedResults,
    pagination: {
      from,
      size,
      returned: limitedResults.length,
      total,
      hasMore: total !== undefined
        ? from + results.length < total
        : results.length >= size,
    },
  });
}

export async function searchEmails(
  query: string,
  options: { from?: number; size?: number; maxResults?: number } = {}
): Promise<Result<EmailSearchResultSet>> {
  const tokenResult = await requireSubstrateTokenAsync();
  if (!tokenResult.ok) {
    return tokenResult;
  }
  const token = tokenResult.value;

  const from = options.from ?? 0;
  const size = options.size ?? 25;

  const cvid = crypto.randomUUID();
  const logicalId = crypto.randomUUID();

  const body = {
    entityRequests: [{
      entityType: 'Message',
      contentSources: ['Exchange'],
      propertySet: 'Optimized',
      fields: [
        'Subject',
        'From',
        'ToRecipients',
        'CcRecipients',
        'DisplayTo',
        'DisplayCc',
        'DateTimeReceived',
        'DateTimeSent',
        'HasAttachments',
        'Importance',
        'IsRead',
        'Preview',
        'WebLink',
        'ConversationId',
        'FromAddress',
        'SenderSmtpAddress',
      ],
      query: {
        queryString: query,
        displayQueryString: query,
      },
      from,
      size,
      topResultsCount: 5,
    }],
    QueryAlterationOptions: {
      EnableAlteration: true,
      EnableSuggestion: true,
      SupportedRecourseDisplayTypes: ['Suggestion'],
    },
    cvid,
    logicalId,
    scenario: {
      Dimensions: [
        { DimensionName: 'QueryType', DimensionValue: 'Mail' },
        { DimensionName: 'FormFactor', DimensionValue: 'general.web.reactSearch' },
      ],
      Name: 'powerbar',
    },
    timezone: Intl.DateTimeFormat().resolvedOptions().timeZone,
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.search,
    {
      method: 'POST',
      idempotent: true,
      headers: getBearerHeaders(token),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const data = response.value.data;
  const entitySets = Array.isArray(data.EntitySets) ? data.EntitySets : undefined;
  const { results, total, filteredCount } = parseEmailSearchResults(entitySets);

  const maxResults = options.maxResults ?? size;
  const limitedResults = results.slice(0, maxResults);

  return ok({
    results: limitedResults,
    filteredCount,
    pagination: {
      from,
      size,
      returned: limitedResults.length,
      total,
      hasMore: total !== undefined
        ? from + size < total
        : results.length >= size,
    },
  });
}

export async function searchPeople(
  query: string,
  limit: number = 10
): Promise<Result<PeopleSearchResult>> {
  const tokenResult = await requireSubstrateTokenAsync();
  if (!tokenResult.ok) {
    return tokenResult;
  }
  const token = tokenResult.value;

  const cvid = crypto.randomUUID();
  const logicalId = crypto.randomUUID();

  const body = {
    EntityRequests: [{
      Query: {
        QueryString: query,
        DisplayQueryString: query,
      },
      EntityType: 'People',
      Size: limit,
      Fields: [
        'Id',
        'MRI',
        'DisplayName',
        'EmailAddresses',
        'GivenName',
        'Surname',
        'JobTitle',
        'Department',
        'CompanyName',
      ],
    }],
    cvid,
    logicalId,
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.peopleSearch,
    {
      method: 'POST',
      idempotent: true,
      headers: getBearerHeaders(token),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const results = parsePeopleResults(response.value.data.Groups as unknown[] | undefined);

  return ok({
    results,
    returned: results.length,
  });
}

export async function getFrequentContacts(
  limit: number = 50
): Promise<Result<PeopleSearchResult>> {
  const tokenResult = await requireSubstrateTokenAsync();
  if (!tokenResult.ok) {
    return tokenResult;
  }
  const token = tokenResult.value;

  const cvid = crypto.randomUUID();
  const logicalId = crypto.randomUUID();

  const body = {
    EntityRequests: [{
      Query: {
        QueryString: '',
        DisplayQueryString: '',
      },
      EntityType: 'People',
      Size: limit,
      Fields: [
        'Id',
        'MRI',
        'DisplayName',
        'EmailAddresses',
        'GivenName',
        'Surname',
        'JobTitle',
        'Department',
        'CompanyName',
      ],
    }],
    cvid,
    logicalId,
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.frequentContacts,
    {
      method: 'POST',
      idempotent: true,
      headers: getBearerHeaders(token),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const contacts = parsePeopleResults(response.value.data.Groups as unknown[] | undefined);

  return ok({
    results: contacts,
    returned: contacts.length,
  });
}

export interface ChannelSearchResultSet {
  results: ChannelSearchResult[];
  returned: number;
}

export async function searchChannels(
  query: string,
  limit: number = 10
): Promise<Result<ChannelSearchResultSet>> {
  const tokenResult = await requireSubstrateTokenAsync();
  if (!tokenResult.ok) {
    return tokenResult;
  }
  const token = tokenResult.value;

  const [orgSearchResult, myTeamsResult] = await Promise.all([
    searchChannelsOrgWide(query, limit, token),
    getMyTeamsAndChannels(),
  ]);

  const memberChannelIds = new Set<string>();
  const myChannelsMatching: ChannelSearchResult[] = [];

  if (myTeamsResult.ok) {
    const matching = filterChannelsByName(myTeamsResult.value.teams, query);
    for (const channel of matching) {
      memberChannelIds.add(channel.channelId);
      myChannelsMatching.push(channel);
    }
    
    for (const team of myTeamsResult.value.teams) {
      for (const channel of team.channels) {
        memberChannelIds.add(channel.channelId);
      }
    }
  }

  const orgChannels: ChannelSearchResult[] = [];
  if (orgSearchResult.ok) {
    for (const channel of orgSearchResult.value) {
      channel.isMember = memberChannelIds.has(channel.channelId);
      orgChannels.push(channel);
    }
  }

  const seenIds = new Set<string>();
  const merged: ChannelSearchResult[] = [];

  for (const channel of myChannelsMatching) {
    if (!seenIds.has(channel.channelId)) {
      seenIds.add(channel.channelId);
      merged.push(channel);
    }
  }

  for (const channel of orgChannels) {
    if (!seenIds.has(channel.channelId)) {
      seenIds.add(channel.channelId);
      merged.push(channel);
    }
  }

  const limited = merged.slice(0, limit);

  return ok({
    results: limited,
    returned: limited.length,
  });
}

async function searchChannelsOrgWide(
  query: string,
  limit: number,
  token: string
): Promise<Result<ChannelSearchResult[]>> {
  const cvid = crypto.randomUUID();
  const logicalId = crypto.randomUUID();

  const body = {
    EntityRequests: [{
      Query: {
        QueryString: query,
        DisplayQueryString: query,
      },
      EntityType: 'TeamsChannel',
      Size: Math.min(limit, 50),
    }],
    cvid,
    logicalId,
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.channelSearch,
    {
      method: 'POST',
      idempotent: true,
      headers: getBearerHeaders(token),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const data = response.value.data as Record<string, unknown> | undefined;
  const results = parseChannelResults(data?.Groups as unknown[] | undefined);

  for (const result of results) {
    result.isMember = false;
  }

  return ok(results);
}


import { httpRequest } from '../utils/http.js';
import { TAGS_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { requireSkypeSpacesAuth, getRegionConfig } from '../utils/auth-guards.js';


interface TeamTag {
  id: string;
  displayName: string;
  memberCount: number;
  tagType: string;
}

export interface ListTagsResult {
  count: number;
  tags: TeamTag[];
}


export async function listTeamTags(
  teamId: string
): Promise<Result<ListTagsResult>> {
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

  const url = TAGS_API.teamTags(regionConfig.regionPartition, regionConfig.hasPartition, teamId, regionConfig.teamsBaseUrl);

  const response = await httpRequest<Record<string, unknown>>(
    url,
    {
      method: 'GET',
      headers: getSkypeAuthHeaders(skypeToken, spacesToken, regionConfig.teamsBaseUrl),
    }
  );

  if (!response.ok) {
    return response;
  }

  const data = response.value.data;

  const rawTags = (Array.isArray(data) ? data : (data.value as unknown[]) ?? []) as Record<string, unknown>[];

  const tags: TeamTag[] = rawTags.map(tag => ({
    id: (tag.id as string) || '',
    displayName: (tag.displayName as string) || '',
    memberCount: (tag.memberCount as number) || 0,
    tagType: (tag.tagType as string) || 'standard',
  }));

  return ok({
    count: tags.length,
    tags,
  });
}


export interface ChannelSearchResult {
  channelId: string;
  channelName: string;
  teamName: string;
  teamId: string;
  channelType: string;
  description?: string;
  isMember?: boolean;
}

export function parseChannelSuggestion(
  suggestion: Record<string, unknown>
): ChannelSearchResult | null {
  const name = suggestion.Name as string | undefined;
  const threadId = suggestion.ThreadId as string | undefined;
  const teamName = suggestion.TeamName as string | undefined;
  const groupId = suggestion.GroupId as string | undefined;
  
  if (!name || !threadId || !teamName || !groupId) {
    return null;
  }

  return {
    channelId: threadId,
    channelName: name,
    teamName,
    teamId: groupId,
    channelType: (suggestion.ChannelType as string) || 'Standard',
    description: suggestion.Description as string | undefined,
  };
}

export function parseChannelResults(groups: unknown[] | undefined): ChannelSearchResult[] {
  const results: ChannelSearchResult[] = [];
  
  if (!Array.isArray(groups)) {
    return results;
  }

  for (const group of groups) {
    const g = group as Record<string, unknown>;
    const suggestions = g.Suggestions as unknown[] | undefined;
    
    if (Array.isArray(suggestions)) {
      for (const suggestion of suggestions) {
        const s = suggestion as Record<string, unknown>;
        if (s.EntityType === 'ChannelSuggestion') {
          const parsed = parseChannelSuggestion(s);
          if (parsed) results.push(parsed);
        }
      }
    }
  }

  return results;
}

export interface TeamWithChannels {
  teamId: string;
  teamName: string;
  threadId: string;
  description?: string;
  channels: ChannelSearchResult[];
}

export function parseTeamsList(data: Record<string, unknown> | undefined): TeamWithChannels[] {
  const results: TeamWithChannels[] = [];
  
  if (!data) return results;
  
  const teams = data.teams as unknown[] | undefined;
  if (!Array.isArray(teams)) return results;
  
  for (const team of teams) {
    const t = team as Record<string, unknown>;
    const threadId = t.id as string | undefined;
    const displayName = t.displayName as string | undefined;
    
    if (!threadId || !displayName) continue;
    
    const channels: ChannelSearchResult[] = [];
    const channelList = t.channels as unknown[] | undefined;
    
    if (Array.isArray(channelList)) {
      for (const channel of channelList) {
        const c = channel as Record<string, unknown>;
        const channelId = c.id as string | undefined;
        const channelName = c.displayName as string | undefined;
        
        if (!channelId || !channelName) continue;
        
        const groupId = (c.groupId as string) || '';
        const channelTypeNum = c.channelType as number | undefined;
        const channelType = channelTypeNum === 1 ? 'Private' 
          : channelTypeNum === 2 ? 'Shared' 
          : 'Standard';
        
        channels.push({
          channelId,
          channelName,
          teamName: displayName,
          teamId: groupId,
          channelType,
          description: c.description as string | undefined,
          isMember: true,
        });
      }
    }
    
    results.push({
      teamId: threadId,
      teamName: displayName,
      threadId,
      description: t.description as string | undefined,
      channels,
    });
  }
  
  return results;
}

export function filterChannelsByName(
  teams: TeamWithChannels[],
  query: string
): ChannelSearchResult[] {
  const lowerQuery = query.toLowerCase();
  const results: ChannelSearchResult[] = [];
  
  for (const team of teams) {
    for (const channel of team.channels) {
      if (channel.channelName.toLowerCase().includes(lowerQuery)) {
        results.push(channel);
      }
    }
  }
  
  return results;
}

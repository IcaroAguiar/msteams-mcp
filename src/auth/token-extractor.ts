import {
  readSessionState,
  writeSessionState,
  readTokenCache,
  writeTokenCache,
  getTeamsOrigin,
  type SessionState,
} from './session-store.js';
import { parseJwtProfile, type UserProfile } from '../utils/parsers.js';
import { decodeMsalCache } from './msal-cache.js';
import { MRI_TYPE_PREFIX, ORGID_PREFIX, MRI_ORGID_PREFIX, ASSIGNMENTS_APP_ID, GRAPH_AUDIENCES } from '../constants.js';

// Decoding reads JWT claims without verifying the signature.
export function decodeJwtPayload(token: string): Record<string, unknown> | null {
  try {
    const parts = token.split('.');
    if (parts.length < 2) return null;
    return JSON.parse(Buffer.from(parts[1], 'base64url').toString());
  } catch {
    return null;
  }
}

function getJwtExpiry(token: string): Date | null {
  const payload = decodeJwtPayload(token);
  if (!payload?.exp || typeof payload.exp !== 'number') return null;
  return new Date(payload.exp * 1000);
}

function isJwtToken(value: unknown): value is string {
  return typeof value === 'string' && value.startsWith('ey');
}

type LocalStorageEntry = { name: string; value: string };

function teamsLocalStorage(state?: SessionState): LocalStorageEntry[] {
  const sessionState = state ?? readSessionState();
  if (!sessionState) return [];
  return getTeamsOrigin(decodeMsalCache(sessionState))?.localStorage ?? [];
}

export interface SubstrateTokenInfo {
  token: string;
  expiry: Date;
}

export interface MessageAuthInfo {
  skypeToken: string;
  authToken: string;
  userMri: string;
}

function bestJwt(
  state: SessionState | undefined,
  match: (entry: { credentialType?: string; target?: string }, payload: Record<string, unknown>) => boolean,
): SubstrateTokenInfo | null {
  let best: SubstrateTokenInfo | null = null;
  for (const item of teamsLocalStorage(state)) {
    try {
      const entry = JSON.parse(item.value);
      if (!isJwtToken(entry.secret)) continue;
      const payload = decodeJwtPayload(entry.secret);
      if (!payload || typeof payload.exp !== 'number' || !match(entry, payload)) continue;
      const expiry = new Date(payload.exp * 1000);
      if (expiry.getTime() <= Date.now()) continue;
      if (!best || expiry > best.expiry) best = { token: entry.secret, expiry };
    } catch {
      continue;
    }
  }
  return best;
}

export function extractSubstrateToken(state?: SessionState): SubstrateTokenInfo | null {
  return bestJwt(state, entry => entry.target?.includes('SubstrateSearch') ?? false);
}

export function getValidSubstrateToken(): string | null {
  const cache = readTokenCache();
  if (cache && cache.substrateTokenExpiry > Date.now()) {
    return cache.substrateToken;
  }

  const extracted = extractSubstrateToken();
  if (!extracted) return null;

  writeTokenCache({
    substrateToken: extracted.token,
    substrateTokenExpiry: extracted.expiry.getTime(),
    extractedAt: Date.now(),
  });
  return extracted.token;
}

export function getSubstrateTokenStatus(): {
  hasToken: boolean;
  expiresAt?: string;
  minutesRemaining?: number;
} {
  const extracted = extractSubstrateToken();
  if (!extracted) return { hasToken: false };
  return {
    hasToken: true,
    expiresAt: extracted.expiry.toISOString(),
    minutesRemaining: Math.round((extracted.expiry.getTime() - Date.now()) / 60000),
  };
}

export function extractAssignmentsToken(state?: SessionState): SubstrateTokenInfo | null {
  return extractTokenByAudience([ASSIGNMENTS_APP_ID], state);
}

export function extractGraphToken(state?: SessionState): SubstrateTokenInfo | null {
  return extractTokenByAudience(GRAPH_AUDIENCES, state);
}

function extractTokenByAudience(audiences: readonly string[], state?: SessionState): SubstrateTokenInfo | null {
  return bestJwt(state, (entry, payload) =>
    entry.credentialType === 'AccessToken' && audiences.includes(String(payload.aud)));
}

export function invalidateAccessToken(token: string): void {
  const savedState = readSessionState();
  const state = savedState ? decodeMsalCache(savedState) : null;
  if (!state) return;
  const origin = getTeamsOrigin(state);
  if (!origin) return;
  origin.localStorage = origin.localStorage.filter(item => {
    try {
      return JSON.parse(item.value).secret !== token;
    } catch {
      return true;
    }
  });
  writeSessionState(state);
}

export function getValidAssignmentsToken(): string | null {
  return extractAssignmentsToken()?.token ?? null;
}

export function getValidGraphToken(): string | null {
  return extractGraphToken()?.token ?? null;
}

/**
 * Extracts the Skype Spaces API token from session state.
 *
 * This token is required for the calendar/meetings API (mt/part endpoints).
 * It has scope: https://api.spaces.skype.com/Authorization.ReadWrite
 */
export function extractSkypeSpacesToken(state?: SessionState): string | null {
  return bestJwt(state, entry => entry.target?.includes('api.spaces.skype.com') ?? false)?.token ?? null;
}

export interface RegionConfig {
  region: string;
  partition: string;
  regionPartition: string;
  hasPartition: boolean;
  
  middleTierUrl: string;
  chatServiceUrl: string;
  csaServiceUrl: string;
  
  teamsBaseUrl: string;
  amsUrl?: string;
}

/**
 * Extracts the user's region and partition from the Teams discovery config.
 * 
 * Teams stores a DISCOVER-REGION-GTM config in localStorage that contains
 * region-specific URLs for all APIs. There are two formats:
 * 
 * **Partitioned (most Enterprise tenants):**
 * - middleTier: "https://teams.microsoft.com/api/mt/part/amer-02"
 * - chatServiceAfd: "https://teams.microsoft.com/api/chatsvc/amer"
 * 
 * **Non-partitioned (some tenants, e.g., UK):**
 * - middleTier: "https://teams.microsoft.com/api/mt/emea"
 * - chatServiceAfd: "https://teams.microsoft.com/api/chatsvc/uk"
 * 
 * We use the full URLs directly from config rather than reconstructing them,
 * which ensures compatibility with GCC/GCC-High tenants that may use different
 * base URLs (e.g., teams.microsoft.us).
 */
export function extractRegionConfig(state?: SessionState): RegionConfig | null {
  for (const item of teamsLocalStorage(state)) {
    if (!item.name.includes('DISCOVER-REGION-GTM')) continue;

    try {
      const data = JSON.parse(item.value) as { item?: Record<string, string> };
      const middleTierUrl = data.item?.middleTier;
      const chatServiceUrl = data.item?.chatServiceAfd;
      const csaServiceUrl = data.item?.chatSvcAggAfd;
      
      if (!chatServiceUrl) continue;

      let teamsBaseUrl = 'https://teams.microsoft.com';
      try {
        const url = new URL(chatServiceUrl);
        teamsBaseUrl = `${url.protocol}//${url.host}`;
      } catch {
        // Use fallback
      }

      const chatMatch = chatServiceUrl.match(/\/api\/chatsvc\/([a-z]+)$/);
      if (!chatMatch) continue;
      const region = chatMatch[1];

      let partition: string | undefined;
      let regionPartition: string | undefined;
      let hasPartition = false;
      
      if (middleTierUrl) {
        const partitionMatch = middleTierUrl.match(/\/api\/mt\/part\/([a-z]+)-(\d+)$/);
        if (partitionMatch) {
          hasPartition = true;
          partition = partitionMatch[2];
          regionPartition = `${partitionMatch[1]}-${partition}`;
        } else {
          const simpleMatch = middleTierUrl.match(/\/api\/mt\/([a-z]+)$/);
          if (simpleMatch) {
            regionPartition = simpleMatch[1];
          }
        }
      }

      return {
        region,
        partition: partition ?? '',
        regionPartition: regionPartition ?? region,
        hasPartition,
        middleTierUrl: middleTierUrl ?? '',
        chatServiceUrl,
        csaServiceUrl: csaServiceUrl ?? `${teamsBaseUrl}/api/csa/${region}`,
        teamsBaseUrl,
        amsUrl: data.item?.ams?.replace(/\/+$/, '') || undefined,
      };
    } catch {
      continue;
    }
  }

  return null;
}

export function extractMessageAuth(state?: SessionState): MessageAuthInfo | null {
  const sessionState = state ?? readSessionState();
  if (!sessionState) return null;

  const cookies = sessionState.cookies ?? [];
  const teamsCookies = cookies.filter(c => c.domain?.includes('teams.microsoft.com'));

  const skypeToken = teamsCookies.find(c => c.name === 'skypetoken_asm')?.value ?? null;
  const rawAuthToken = teamsCookies.find(c => c.name === 'authtoken')?.value ?? null;
  
  if (!skypeToken || !rawAuthToken) return null;

  let authToken = decodeURIComponent(rawAuthToken);
  if (authToken.startsWith('Bearer=')) {
    authToken = authToken.substring(7);
  }

  const userMri = extractMriFromSkypeToken(skypeToken) 
    ?? extractMriFromAuthToken(authToken);

  if (!userMri) return null;

  return { skypeToken, authToken, userMri };
}

export function getMessageAuthStatus(): {
  hasToken: boolean;
  expiresAt?: string;
  minutesRemaining?: number;
} {
  const sessionState = readSessionState();
  if (!sessionState) {
    return { hasToken: false };
  }

  const cookies = sessionState.cookies ?? [];
  const skypeToken = cookies.find(
    c => c.domain?.includes('teams.microsoft.com') && c.name === 'skypetoken_asm'
  )?.value;

  if (!skypeToken) {
    return { hasToken: false };
  }

  const expiry = getJwtExpiry(skypeToken);
  if (!expiry) {
    // For diagnostics, report a token with unknown expiry as present.
    return { hasToken: true };
  }

  const now = Date.now();
  const expiryMs = expiry.getTime();

  return {
    hasToken: expiryMs > now,
    expiresAt: expiry.toISOString(),
    minutesRemaining: Math.max(0, Math.round((expiryMs - now) / 1000 / 60)),
  };
}

function extractMriFromSkypeToken(token: string): string | null {
  const payload = decodeJwtPayload(token);
  if (typeof payload?.skypeid !== 'string') return null;
  
  // The skypeid claim may be 'orgid:guid' without the '8:' prefix
  const skypeid = payload.skypeid;
  if (skypeid.startsWith(MRI_TYPE_PREFIX)) {
    return skypeid;
  } else if (skypeid.startsWith(ORGID_PREFIX)) {
    return `${MRI_TYPE_PREFIX}${skypeid}`;
  }
  return skypeid;
}

function extractMriFromAuthToken(token: string): string | null {
  const payload = decodeJwtPayload(token);
  return typeof payload?.oid === 'string' ? `${MRI_ORGID_PREFIX}${payload.oid}` : null;
}

export function extractCsaToken(state?: SessionState): string | null {
  const savedState = state ?? readSessionState();
  if (!savedState) return null;
  const sessionState = decodeMsalCache(savedState);

  for (const origin of sessionState.origins ?? []) {
    for (const item of origin.localStorage ?? []) {
      if (item.name.startsWith('tmp.')) continue;
      if (!item.name.includes('chatsvcagg.teams.microsoft.com')) continue;

      try {
        const entry = JSON.parse(item.value) as { secret?: string };
        if (entry.secret) return entry.secret;
      } catch {
        // Ignore parse errors
      }
    }
  }

  return null;
}

export function getUserProfile(state?: SessionState): UserProfile | null {
  for (const item of teamsLocalStorage(state)) {
    try {
      const entry = JSON.parse(item.value);
      if (!isJwtToken(entry.secret)) continue;
      const payload = decodeJwtPayload(entry.secret);
      const profile = payload && parseJwtProfile(payload);
      if (profile) return profile;
    } catch {
      continue;
    }
  }
  return null;
}

export function getSessionIdentities(state?: SessionState): Set<string> {
  const identities = new Set<string>();
  for (const item of teamsLocalStorage(state)) {
    try {
      const entry = JSON.parse(item.value);
      if (!isJwtToken(entry.secret)) continue;
      const payload = decodeJwtPayload(entry.secret);
      if (typeof payload?.oid === 'string') identities.add(`${typeof payload.tid === 'string' ? payload.tid : ''}/${payload.oid}`);
    } catch {
      continue;
    }
  }
  return identities;
}

export function getUserDisplayName(state?: SessionState): string | null {
  for (const item of teamsLocalStorage(state)) {
    if (!item.value?.includes('displayName') && !item.value?.includes('givenName')) continue;
    try {
      const entry = JSON.parse(item.value);
      if (entry.displayName) return entry.displayName;
      if (entry.name?.displayName) return entry.name.displayName;
    } catch {
      continue;
    }
  }
  return getUserProfile(state)?.displayName ?? null;
}

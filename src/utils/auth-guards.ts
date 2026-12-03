import { ErrorCode, createError, type McpError } from '../types/errors.js';
import { type Result, err, ok } from '../types/result.js';
import {
  getValidSubstrateToken,
  extractMessageAuth,
  extractCsaToken,
  extractSubstrateToken,
  extractAssignmentsToken,
  extractGraphToken,
  extractSkypeSpacesToken,
  extractRegionConfig,
  getUserProfile,
  type MessageAuthInfo,
  type RegionConfig,
} from '../auth/token-extractor.js';
import { clearTokenCache } from '../auth/session-store.js';
import { DEFAULT_TEAMS_BASE_URL } from './api-config.js';
import { TOKEN_REFRESH_THRESHOLD_MS, ASSIGNMENTS_UNAVAILABLE_TTL_MS } from '../constants.js';
import { refreshTokensViaBrowser, refreshAssignmentsToken, refreshGraphToken } from '../auth/token-refresh.js';

export interface CsaAuthInfo {
  auth: MessageAuthInfo;
  csaToken: string;
}

export async function requireSubstrateTokenAsync(): Promise<Result<string, McpError>> {
  const substrate = extractSubstrateToken();
  if (!substrate || substrate.expiry.getTime() - Date.now() < TOKEN_REFRESH_THRESHOLD_MS) {
    await refreshTokensViaBrowser();
  }

  // A failed refresh can still leave a cached token valid until its original expiry.
  const token = getValidSubstrateToken();
  if (!token) {
    return err(createError(
      ErrorCode.AUTH_EXPIRED,
      'ACTION REQUIRED: Teams token expired and automatic refresh failed. You MUST call teams_login to re-authenticate before retrying.',
    ));
  }
  return ok(token);
}

function onDemandTokenGuard(
  extract: () => { token: string; expiry: Date } | null,
  refresh: () => Promise<Result<string>>,
) {
  let unavailable: { until: number; error: McpError } | undefined;
  let pending: Promise<Result<string>> | undefined;
  return {
    reset(): void { unavailable = undefined; },
    async require(): Promise<Result<string, McpError>> {
      const current = extract();
      if (current && current.expiry.getTime() - Date.now() >= TOKEN_REFRESH_THRESHOLD_MS) {
        return ok(current.token);
      }
      if (unavailable && Date.now() < unavailable.until) {
        return current ? ok(current.token) : err(unavailable.error);
      }
      // Share one refresh so concurrent callers do not request the same credential repeatedly.
      if (!pending) {
        pending = refresh().then(result => {
          if (!result.ok && result.error.code === ErrorCode.ACCESS_DENIED) {
            unavailable = { until: Date.now() + ASSIGNMENTS_UNAVAILABLE_TTL_MS, error: result.error };
          }
          return result;
        }).finally(() => { pending = undefined; });
      }
      const result = await pending;
      if (!result.ok && current && current.expiry.getTime() > Date.now()) return ok(current.token);
      return result;
    },
  };
}

const assignmentsGuard = onDemandTokenGuard(extractAssignmentsToken, refreshAssignmentsToken);
const graphGuard = onDemandTokenGuard(extractGraphToken, refreshGraphToken);

export function resetAssignmentsAvailability(): void {
  assignmentsGuard.reset();
  graphGuard.reset();
}

export function requireAssignmentsTokenAsync(): Promise<Result<string, McpError>> {
  return assignmentsGuard.require();
}

export function requireGraphTokenAsync(): Promise<Result<string, McpError>> {
  return graphGuard.require();
}

export function requireMessageAuth(): Result<MessageAuthInfo, McpError> {
  const auth = extractMessageAuth();
  if (!auth) {
    return err(createError(ErrorCode.AUTH_REQUIRED, 'ACTION REQUIRED: No valid Teams authentication. You MUST call teams_login to authenticate before retrying.'));
  }
  return ok(auth);
}

export function requireCsaAuth(): Result<CsaAuthInfo, McpError> {
  const auth = extractMessageAuth();
  const csaToken = extractCsaToken();

  if (!auth?.skypeToken || !csaToken) {
    return err(createError(ErrorCode.AUTH_REQUIRED, 'ACTION REQUIRED: No valid authentication for favourites. You MUST call teams_login to authenticate before retrying.'));
  }

  return ok({ auth, csaToken });
}

export interface SkypeSpacesAuthInfo {
  skypeToken: string;
  spacesToken: string;
}

export function requireSkypeSpacesAuth(): Result<SkypeSpacesAuthInfo, McpError> {
  const auth = extractMessageAuth();
  const spacesToken = extractSkypeSpacesToken();

  if (!auth?.skypeToken || !spacesToken) {
    return err(createError(
      ErrorCode.AUTH_REQUIRED,
      'API access requires authentication. Please run teams_login.',
      { suggestions: ['Call teams_login to authenticate'] }
    ));
  }

  return ok({ skypeToken: auth.skypeToken, spacesToken });
}

export interface SkypeSpacesAuthWithConfig {
  skypeToken: string;
  spacesToken: string;
  regionConfig: RegionConfig;
}

export function requireSkypeSpacesAuthWithConfig(): Result<SkypeSpacesAuthWithConfig, McpError> {
  const authResult = requireSkypeSpacesAuth();
  if (!authResult.ok) {
    return authResult;
  }
  const regionConfig = getRegionConfig();
  if (!regionConfig) {
    return err(createError(
      ErrorCode.AUTH_REQUIRED,
      'Could not determine region. Please run teams_login to authenticate.',
      { suggestions: ['Call teams_login to authenticate'] }
    ));
  }
  return ok({ ...authResult.value, regionConfig });
}

export function handleSubstrateError<T>(response: Result<T, McpError>): Result<T, McpError> {
  if (!response.ok && response.error.code === ErrorCode.AUTH_EXPIRED) {
    clearTokenCache();
  }
  return response;
}

const DEFAULT_REGION = 'amer';

let cachedRegionConfig: RegionConfig | null | undefined = undefined;

export function getRegionConfig(): RegionConfig | null {
  if (cachedRegionConfig === undefined) {
    cachedRegionConfig = extractRegionConfig();
  }
  return cachedRegionConfig;
}

function getRegion(): string {
  return getRegionConfig()?.region ?? DEFAULT_REGION;
}

export function getTeamsBaseUrl(): string {
  return getRegionConfig()?.teamsBaseUrl ?? DEFAULT_TEAMS_BASE_URL;
}

export function getAmsBaseUrl(): string | null {
  return getRegionConfig()?.amsUrl ?? null;
}

export function getCsaRegion(): string {
  const match = getRegionConfig()?.csaServiceUrl.match(/\/api\/csa\/([a-z]+)$/);
  return match?.[1] ?? getRegion();
}

export interface ApiConfig {
  region: string;
  csaRegion: string;
  baseUrl: string;
}

export interface MessageAuthWithConfig {
  auth: MessageAuthInfo;
  region: string;
  baseUrl: string;
}

export function requireMessageAuthWithConfig(): Result<MessageAuthWithConfig, McpError> {
  const authResult = requireMessageAuth();
  if (!authResult.ok) {
    return authResult;
  }
  const { region, baseUrl } = getApiConfig();
  return ok({ auth: authResult.value, region, baseUrl });
}

export function getApiConfig(): ApiConfig {
  return {
    region: getRegion(),
    csaRegion: getCsaRegion(),
    baseUrl: getTeamsBaseUrl(),
  };
}

export function clearRegionCache(): void {
  cachedRegionConfig = undefined;
  cachedTenantId = undefined;
}

let cachedTenantId: string | null | undefined = undefined;

export function getTenantId(): string | null {
  if (cachedTenantId !== undefined) {
    return cachedTenantId;
  }
  const profile = getUserProfile();
  const tid = profile?.tenantId ?? null;
  cachedTenantId = tid;
  return tid;
}

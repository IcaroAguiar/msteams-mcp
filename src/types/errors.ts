
export enum ErrorCode {
  AUTH_REQUIRED = 'AUTH_REQUIRED',
  AUTH_EXPIRED = 'AUTH_EXPIRED',
  AUTH_INTERACTION_REQUIRED = 'AUTH_INTERACTION_REQUIRED',
  ACCESS_DENIED = 'ACCESS_DENIED',
  RATE_LIMITED = 'RATE_LIMITED',
  NOT_FOUND = 'NOT_FOUND',
  INVALID_INPUT = 'INVALID_INPUT',
  API_ERROR = 'API_ERROR',
  BROWSER_ERROR = 'BROWSER_ERROR',
  NETWORK_ERROR = 'NETWORK_ERROR',
  TIMEOUT = 'TIMEOUT',
  UNKNOWN = 'UNKNOWN',
}

export interface McpError {
  code: ErrorCode;
  message: string;
  retryable: boolean;
  retryAfterMs?: number;
  suggestions: string[];
}

export function createError(
  code: ErrorCode,
  message: string,
  options: {
    retryable?: boolean;
    retryAfterMs?: number;
    suggestions?: string[];
  } = {}
): McpError {
  const defaultSuggestions = getDefaultSuggestions(code);
  
  return {
    code,
    message,
    retryable: options.retryable ?? isRetryableByDefault(code),
    retryAfterMs: options.retryAfterMs,
    suggestions: options.suggestions ?? defaultSuggestions,
  };
}

function getDefaultSuggestions(code: ErrorCode): string[] {
  switch (code) {
    case ErrorCode.AUTH_REQUIRED:
      return [
        'Call teams_login to authenticate',
        'After login succeeds, retry the original request',
      ];
    case ErrorCode.AUTH_EXPIRED:
      return [
        'Call teams_login to refresh authentication',
        'After login succeeds, retry the original request',
      ];
    case ErrorCode.RATE_LIMITED:
      return ['Wait before retrying', 'Reduce request frequency'];
    case ErrorCode.AUTH_INTERACTION_REQUIRED:
      return [
        'Assignments is optional (education tenants only); all other Teams tools are unaffected',
        'On an education account, open Assignments in Teams and complete any sign-in or consent prompt, then use teams_login to capture the updated session',
      ];
    case ErrorCode.ACCESS_DENIED:
      return ['Check your access and required consent with the tenant administrator'];
    case ErrorCode.NOT_FOUND:
      return ['Check the ID/query is correct', 'Verify the resource exists'];
    case ErrorCode.INVALID_INPUT:
      return ['Check the input parameters', 'Review the tool documentation'];
    case ErrorCode.API_ERROR:
      return ['Retry the request', 'Check teams_status for system health'];
    case ErrorCode.BROWSER_ERROR:
      return ['Call teams_login to restart browser session'];
    case ErrorCode.NETWORK_ERROR:
      return ['Check network connectivity', 'Retry the request'];
    case ErrorCode.TIMEOUT:
      return ['Retry the request', 'Use smaller page sizes'];
    case ErrorCode.UNKNOWN:
      return ['Check teams_status', 'Try teams_login if authentication issues'];
  }
}

function isRetryableByDefault(code: ErrorCode): boolean {
  switch (code) {
    case ErrorCode.RATE_LIMITED:
    case ErrorCode.NETWORK_ERROR:
    case ErrorCode.TIMEOUT:
    case ErrorCode.API_ERROR:
      return true;
    default:
      return false;
  }
}

export function classifyHttpError(status: number, message?: string): ErrorCode {
  switch (status) {
    case 401:
      return ErrorCode.AUTH_EXPIRED;
    case 403:
      return ErrorCode.AUTH_REQUIRED;
    case 404:
      return ErrorCode.NOT_FOUND;
    case 429:
      return ErrorCode.RATE_LIMITED;
    case 400:
    case 422:
      return ErrorCode.INVALID_INPUT;
    default:
      if (status >= 500) return ErrorCode.API_ERROR;
      if (message?.includes('timeout')) return ErrorCode.TIMEOUT;
      if (message?.includes('network') || message?.includes('ECONNRESET')) {
        return ErrorCode.NETWORK_ERROR;
      }
      return ErrorCode.UNKNOWN;
  }
}

export function extractRetryAfter(headers: Headers): number | undefined {
  const retryAfter = headers.get('Retry-After');
  if (!retryAfter) return undefined;
  
  const seconds = parseInt(retryAfter, 10);
  if (!isNaN(seconds)) {
    return seconds * 1000;
  }
  
  const date = new Date(retryAfter);
  if (isNaN(date.getTime())) return undefined;
  return Math.max(0, date.getTime() - Date.now());
}

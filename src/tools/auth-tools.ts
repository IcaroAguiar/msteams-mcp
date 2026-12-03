
import { createRequire } from 'module';
import { z } from 'zod';
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { RegisteredTool, ToolResult } from './index.js';

const require = createRequire(import.meta.url);
const pkg = require('../../package.json') as { version: string };
import {
  hasSessionState,
  isSessionLikelyExpired,
  clearAllLocalData,
} from '../auth/session-store.js';
import {
  getSubstrateTokenStatus,
  getMessageAuthStatus,
  extractMessageAuth,
  extractCsaToken,
  extractSubstrateToken,
  extractSkypeSpacesToken,
} from '../auth/token-extractor.js';
import { refreshTokensViaHttp } from '../auth/token-refresh-http.js';
import { resetChromeRefreshCooldown } from '../auth/token-refresh.js';
import { createBrowserContext, closeBrowser } from '../browser/context.js';
import { existingChromeRequested } from '../browser/existing-chrome.js';
import * as log from '../utils/logger.js';
import { resetAssignmentsAvailability, clearRegionCache } from '../utils/auth-guards.js';
import { ensureAuthenticated } from '../browser/auth.js';


export const LoginInputSchema = z.object({
  forceNew: z.boolean().optional().default(false),
  refresh: z.boolean().optional(),
});


const loginToolDefinition: Tool = {
  name: 'teams_login',
  description: 'Trigger manual login flow for Microsoft Teams. Use this if the session has expired or you need to switch accounts.',
  inputSchema: {
    type: 'object',
    properties: {
      refresh: {
        type: 'boolean',
        description: 'Recheck authentication in the existing browser profile even when cached tokens look valid. Does not delete local data.',
      },
      forceNew: {
        type: 'boolean',
        description: 'Delete all previous login data (browser profile, cookies, saved session, every previously signed-in account) and sign in from scratch in a visible browser. Use to switch accounts or recover a broken session (default: false)',
      },
    },
  },
};

const statusToolDefinition: Tool = {
  name: 'teams_status',
  description: 'Check the current authentication status and session state.',
  inputSchema: {
    type: 'object',
    properties: {},
  },
};


const TOKEN_VALID_THRESHOLD_MINUTES = 10;

function coreCredentialsComplete(): boolean {
  return extractSubstrateToken() !== null
    && extractSkypeSpacesToken() !== null
    && extractCsaToken() !== null
    && extractMessageAuth() !== null;
}

async function fillCoreCredentialGaps(): Promise<void> {
  if (coreCredentialsComplete()) return;

  const result = await refreshTokensViaHttp();
  if (!result.ok) {
    log.warn('login', `Could not top up core credentials: ${result.error.message}`);
  }
}

async function handleLogin(
  input: z.infer<typeof LoginInputSchema>,
): Promise<ToolResult> {
  resetAssignmentsAvailability();
  resetChromeRefreshCooldown();

  if (input.forceNew && existingChromeRequested()) {
    throw new Error('forceNew is unavailable with an existing Chrome profile. Switch accounts in Teams and use refresh: true.');
  }

  if (input.forceNew) {
    clearAllLocalData();
    clearRegionCache();
    return loginInVisibleBrowser();
  }

  const tokenStatus = getSubstrateTokenStatus();
  if (!input.refresh && tokenStatus.hasToken && tokenStatus.minutesRemaining! >= TOKEN_VALID_THRESHOLD_MINUTES) {
    await fillCoreCredentialGaps();
    return {
      success: true,
      data: {
        message: `Already authenticated. Token valid for ${tokenStatus.minutesRemaining} more minutes.`,
        tokenStatus: {
          expiresAt: tokenStatus.expiresAt,
          minutesRemaining: tokenStatus.minutesRemaining,
        },
      },
    };
  }

  if (existingChromeRequested()) return loginInVisibleBrowser();

  const headless = await createBrowserContext({ headless: true });
  try {
    await ensureAuthenticated(
      headless.page,
      headless.context,
      (msg) => log.info('login:headless', msg),
      false,
      true
    );
    await closeBrowser(headless, true);
    await fillCoreCredentialGaps();

    return {
      success: true,
      data: {
        message: 'Login completed silently via SSO. Session has been saved.',
      },
    };
  } catch (error) {
    log.warn('login:headless', `Headless SSO failed, falling back to visible browser: ${error instanceof Error ? error.message : String(error)}`);
    await closeBrowser(headless, false).catch(() => {});
  }

  return loginInVisibleBrowser();
}

async function loginInVisibleBrowser(): Promise<ToolResult> {
  const visible = await createBrowserContext({ headless: false });
  let authenticated = false;
  try {
    await ensureAuthenticated(visible.page, visible.context, (msg) => log.info('login', msg), visible.kind === 'owned');
    authenticated = true;
  } finally {
    await closeBrowser(visible, authenticated || visible.kind === 'owned');
  }

  await fillCoreCredentialGaps();

  return {
    success: true,
    data: {
      message: 'Login completed successfully. Session has been saved.',
    },
  };
}

async function handleStatus(): Promise<ToolResult> {
  const tokenStatus = getSubstrateTokenStatus();
  const messageAuthStatus = getMessageAuthStatus();

  return {
    success: true,
    data: {
      version: pkg.version,
      directApi: {
        available: tokenStatus.hasToken,
        expiresAt: tokenStatus.expiresAt,
        minutesRemaining: tokenStatus.minutesRemaining,
      },
      messaging: {
        available: messageAuthStatus.hasToken,
        expiresAt: messageAuthStatus.expiresAt,
        minutesRemaining: messageAuthStatus.minutesRemaining,
      },
      favorites: {
        available: extractMessageAuth() !== null && extractCsaToken() !== null,
      },
      session: {
        exists: hasSessionState(),
        likelyExpired: isSessionLikelyExpired(),
      },
    },
  };
}


export const loginTool: RegisteredTool<typeof LoginInputSchema> = {
  definition: loginToolDefinition,
  schema: LoginInputSchema,
  handler: handleLogin,
};

const statusTool: RegisteredTool<z.ZodObject<Record<string, never>>> = {
  definition: statusToolDefinition,
  schema: z.object({}),
  handler: handleStatus,
};

export const authTools = [loginTool, statusTool];

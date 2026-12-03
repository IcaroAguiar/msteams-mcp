
import { createRequire } from 'module';
import { Server } from '@modelcontextprotocol/sdk/server/index.js';

const require = createRequire(import.meta.url);
const pkg = require('../package.json') as { version: string };
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
  ListResourcesRequestSchema,
  ReadResourceRequestSchema,
} from '@modelcontextprotocol/sdk/types.js';

import {
  hasSessionState,
  isSessionLikelyExpired,
} from './auth/session-store.js';
import {
  getSubstrateTokenStatus,
  extractMessageAuth,
  extractCsaToken,
  getUserProfile,
} from './auth/token-extractor.js';
import { refreshTokensViaBrowser } from './auth/token-refresh.js';
import { withSessionLock } from './auth/session-lock.js';

import { getFavorites } from './api/csa-api.js';

import { getToolDefinitions, invokeTool } from './tools/registry.js';

import { ErrorCode, createError, type McpError } from './types/errors.js';
import * as log from './utils/logger.js';


export class TeamsServer {

  private formatError(error: McpError) {
    return {
      content: [
        {
          type: 'text' as const,
          text: JSON.stringify({
            success: false,
            error: error.message,
            errorCode: error.code,
            retryable: error.retryable,
            retryAfterMs: error.retryAfterMs,
            suggestions: error.suggestions,
          }, null, 2),
        },
      ],
      isError: true,
    };
  }

  private formatSuccess(data: Record<string, unknown>) {
    return {
      content: [
        {
          type: 'text' as const,
          text: JSON.stringify({ success: true, ...data }, null, 2),
        },
      ],
    };
  }


  private static readonly AUTH_TOOL_NAMES = new Set(['teams_login', 'teams_status']);


  async createServer(): Promise<Server> {
    const server = new Server(
      {
        name: 'teams-mcp',
        version: pkg.version,
      },
      {
        capabilities: {
          tools: {},
          resources: {},
        },
      }
    );

    server.setRequestHandler(ListResourcesRequestSchema, async () => {
      return {
        resources: [
          {
            uri: 'teams://me/profile',
            name: 'Current User Profile',
            description: 'The authenticated user\'s Teams profile including email and display name',
            mimeType: 'application/json',
          },
          {
            uri: 'teams://me/favorites',
            name: 'Pinned Conversations',
            description: 'The user\'s favourite/pinned Teams conversations',
            mimeType: 'application/json',
          },
          {
            uri: 'teams://status',
            name: 'Authentication Status',
            description: 'Current authentication status for all Teams APIs',
            mimeType: 'application/json',
          },
        ],
      };
    });

    server.setRequestHandler(ReadResourceRequestSchema, async (request) => withSessionLock(async () => {
      const { uri } = request.params;

      switch (uri) {
        case 'teams://me/profile': {
          const profile = getUserProfile();
          return {
            contents: [
              {
                uri,
                mimeType: 'application/json',
                text: JSON.stringify(profile ?? { error: 'No valid session' }, null, 2),
              },
            ],
          };
        }

        case 'teams://me/favorites': {
          const result = await getFavorites();
          return {
            contents: [
              {
                uri,
                mimeType: 'application/json',
                text: JSON.stringify(
                  result.ok ? result.value.favorites : { error: result.error.message },
                  null,
                  2
                ),
              },
            ],
          };
        }

        case 'teams://status': {
          const tokenStatus = getSubstrateTokenStatus();
          const messageAuth = extractMessageAuth();
          const csaToken = extractCsaToken();

          const status = {
            directApi: {
              available: tokenStatus.hasToken,
              expiresAt: tokenStatus.expiresAt,
              minutesRemaining: tokenStatus.minutesRemaining,
            },
            messaging: {
              available: messageAuth !== null,
            },
            favorites: {
              available: messageAuth !== null && csaToken !== null,
            },
            session: {
              exists: hasSessionState(),
              likelyExpired: isSessionLikelyExpired(),
            },
          };

          return {
            contents: [
              {
                uri,
                mimeType: 'application/json',
                text: JSON.stringify(status, null, 2),
              },
            ],
          };
        }

        default:
          throw new Error(`Unknown resource: ${uri}`);
      }
    }));

    server.setRequestHandler(ListToolsRequestSchema, async () => {
      return { tools: getToolDefinitions() };
    });

    server.setRequestHandler(CallToolRequestSchema, async (request) => withSessionLock(async () => {
      const { name, arguments: args } = request.params;

      try {
        const result = await invokeTool(name, args);

        if (result.success) {
          return this.formatSuccess(result.data);
        }

        const isAuthError = result.error.code === ErrorCode.AUTH_REQUIRED || result.error.code === ErrorCode.AUTH_EXPIRED;
        if (isAuthError && !TeamsServer.AUTH_TOOL_NAMES.has(name)) {
          log.warn('auto-login', `Tool '${name}' returned ${result.error.code}, attempting automatic re-authentication...`);
          const refresh = await refreshTokensViaBrowser();

          if (refresh.ok) {
            log.info('auto-login', 'Re-authentication succeeded, retrying tool...');
            const retryResult = await invokeTool(name, args);
            if (retryResult.success) {
              return this.formatSuccess(retryResult.data);
            }
            log.error('auto-login', `Retry failed after successful re-authentication: ${retryResult.error.message}`);
            return this.formatError(retryResult.error);
          }

          log.error('auto-login', `Automatic re-authentication failed: ${refresh.error.message}`);
          return this.formatError(createError(
            ErrorCode.AUTH_REQUIRED,
            `Teams sign-in could not be renewed automatically (${refresh.error.message}). ` +
              'The Microsoft session needs the user: call teams_login with { "refresh": true }, which opens Teams in the browser for any sign-in prompt, then retry this tool. Existing local data has been preserved.',
            { suggestions: ['Call teams_login with { "refresh": true }, ask the user to finish any sign-in prompt in the browser, then retry the original tool'] }
          ));
        }

        return this.formatError(result.error);
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);

        return this.formatError(createError(
          ErrorCode.UNKNOWN,
          message,
          { retryable: false }
        ));
      }
    }).catch(error => {
      const busy = error instanceof Error && 'code' in error && error.code === 'ELOCKED';
      return this.formatError(createError(busy ? ErrorCode.RATE_LIMITED : ErrorCode.UNKNOWN,
        busy ? 'Another Teams operation is active. Retry after it finishes.' : 'Could not access the local Teams session.',
        { retryable: busy, retryAfterMs: busy ? 1000 : undefined }));
    }));

    return server;
  }
}


export async function createServer(): Promise<Server> {
  const teamsServer = new TeamsServer();
  return teamsServer.createServer();
}

export async function runServer(): Promise<void> {
  const teamsServer = new TeamsServer();
  const server = await teamsServer.createServer();
  const transport = new StdioServerTransport();

  await server.connect(transport);

  process.on('SIGINT', () => process.exit(0));
  process.on('SIGTERM', () => process.exit(0));
}

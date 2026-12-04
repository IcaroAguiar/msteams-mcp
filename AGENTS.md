# Agent Guidelines for Teams MCP

Non-obvious project knowledge for AI agents. This is not a tool reference: tool parameters and usage live in the tool definitions (`src/tools/*.ts`), which are the source of truth and are sent to AI assistants via MCP.

## Repository

- **Repository**: https://github.com/m0nkmaster/msteams-mcp
- **Install**: `npx -y msteams-mcp@latest`, or clone, `npm install && npm run build`, then point your MCP client at `dist/index.js`

## Project Overview

An MCP (Model Context Protocol) server that lets AI assistants interact with Microsoft Teams. Instead of the Microsoft Graph API, it calls Teams' own APIs (Substrate, chatsvc, CSA) using tokens extracted from a browser session. The browser is only used for initial login; all operations are direct API calls.

## Directory Structure

```
src/
├── index.ts              # Entry point, runs the MCP server
├── cli.ts                # Standalone CLI (msteams bin) - full tool parity via in-memory MCP transport
├── cli/                  # CLI plumbing, all driven by the tool definitions
│   ├── resolve.ts        # Command resolution and schema-driven flag parsing
│   ├── render.ts         # Generic response rendering, colour/TTY handling
│   └── help.ts           # Generated command index and per-command help
├── server.ts             # MCP server (TeamsServer class) - delegates to tool registry
├── http.ts               # Streamable HTTP transport (--http): one process, one MCP Server per client session
├── constants.ts          # Shared constants (page sizes, timeouts, thresholds)
├── tools/                # Tool handlers (modular design)
│   ├── index.ts          # Tool context and type definitions
│   ├── registry.ts       # Tool registry - maps names to handlers
│   ├── search-tools.ts   # Search and channel tools
│   ├── message-tools.ts  # Messaging, favourites, save/unsave tools
│   ├── people-tools.ts   # People search and profile tools
│   ├── meeting-tools.ts  # Calendar and meeting tools
│   ├── file-tools.ts     # Shared files and file download tools
│   ├── tag-tools.ts      # Channel tag tools
│   ├── tab-tools.ts      # Conversation tabs and Notes/Loop page text (read-only)
│   ├── assignment-tools.ts # EDU Assignments tools (list, get with attachments, submission actions)
│   └── auth-tools.ts     # Login and status tools
├── auth/                 # Authentication and credential management
│   ├── crypto.ts         # AES-256-GCM encryption for credentials at rest
│   ├── session-store.ts  # Secure session state storage with encryption
│   ├── token-extractor.ts # Extract tokens from Playwright session state
│   ├── msal-cache.ts     # Decode encrypted MSAL entries from the MCP browser snapshot
│   ├── session-lock.ts   # Exclusive session access across local MCP processes
│   ├── token-refresh.ts  # Token refresh orchestrator (HTTP-first, browser fallback)
│   └── token-refresh-http.ts # Browserless token refresh via direct OAuth2 calls
├── api/                  # API client modules (one per API surface)
│   ├── substrate-api.ts  # Search and people APIs (Substrate v2)
│   ├── chatsvc-api.ts    # Barrel file re-exporting all chatsvc sub-modules
│   ├── chatsvc-common.ts # Shared utilities (date formatting)
│   ├── chatsvc-messaging.ts # Send, edit, delete, threads, 1:1/group chat
│   ├── chatsvc-conversations.ts # Recent conversation list with last-message preview
│   ├── chatsvc-activity.ts  # Activity feed (mentions, reactions, replies)
│   ├── chatsvc-reactions.ts # Add/remove emoji reactions
│   ├── chatsvc-virtual.ts   # Saved messages, followed threads, save/unsave
│   ├── chatsvc-readstatus.ts # Consumption horizons, mark as read, unread
│   ├── csa-api.ts        # Favorites API (CSA)
│   ├── calendar-api.ts   # Calendar/meetings API
│   ├── transcript-api.ts # Meeting transcripts (Substrate WorkingSetFiles)
│   ├── files-api.ts      # Shared files (Substrate AllFiles)
│   ├── tags-api.ts       # Channel tags (mt/part teams/{groupId}/tags)
│   ├── assignments-api.ts # EDU Assignments (assignments.edu.cloud.microsoft, OneNote EDU)
│   ├── graph-files-api.ts # File downloads via Microsoft Graph (shared files and assignment attachments)
│   ├── tabs-api.ts       # Chat/channel tabs (Graph), a chat's Notes page (chatsvc FileAdd event), Loop page text (Graph format=html)
│   ├── upload-api.ts     # Outgoing attachments: images to AMS (inline), files to OneDrive + share (teams_send_message attachments)
│   ├── attachments-api.ts # Saves message images/files to the private attachments directory (teams_download_attachment)
│   └── profile-api.ts    # Resolve MRIs to profiles (middleTier fetchShortProfile)
├── browser/              # Playwright browser automation (login only)
│   ├── context.ts        # Persistent browser profile management
│   ├── existing-chrome.ts # Opt-in connection to user-approved, running Chrome
│   └── auth.ts           # Authentication detection and manual login handling
├── utils/
│   ├── parsers.ts        # Pure parsing functions (barrel; testable submodules)
│   ├── parsers-*.ts      # Parser submodules (html, markdown, search, people, channels, identifiers, reactions, virtual, loop)
│   ├── http.ts           # HTTP client with retry, timeout, error handling
│   ├── api-config.ts     # API endpoints and header configuration
│   ├── logger.ts         # Prefixed logger used for all production logging
│   └── auth-guards.ts    # Reusable auth check utilities (Result types)
├── types/
│   ├── teams.ts          # Teams data interfaces
│   ├── errors.ts         # Error taxonomy with machine-readable codes
│   ├── result.ts         # Result<T, E> type for explicit error handling
│   └── api-responses.ts  # Typed interfaces for raw API response shapes
├── __fixtures__/
│   └── api-responses.ts  # Mock API responses for testing
```

## Implementation Patterns

- **Result types**: API functions return `Result<T, McpError>` for explicit success/failure handling.
- **Error taxonomy**: Errors use machine-readable codes (`ErrorCode` enum), `retryable` flags, and `suggestions` arrays so LLMs can understand failures and recover.
- **HTTP utilities**: A centralised client (`utils/http.ts`) provides retry with exponential backoff, timeouts, and rate-limit tracking. Use `httpRequest()` for all new API calls.
- **Stateless server**: `TeamsServer` holds no browser; login and refresh open the persistent-profile browser, save the session, and close it. Tool handlers take only their validated input.
- **HTTP mode**: `--http` or `TEAMS_MCP_HTTP_PORT` (host `TEAMS_MCP_HTTP_HOST`, default `127.0.0.1:47830`) serves `/mcp` to every local client from one process. `TEAMS_MCP_TOKEN` sets a bearer token (mandatory beyond loopback); `Host`/`Origin` must be loopback to block DNS rebinding. Tool calls queue in-process in `withSessionLock` (60 s max wait, then the RATE_LIMITED busy response) before the cross-process lockfile, which still refuses other processes at once.
- **Tool registry**: Tools are grouped by category (`search-tools.ts`, `message-tools.ts`, etc.) and wired through `tools/registry.ts`.
- **Auth guards**: `utils/auth-guards.ts` provides reusable, `Result`-returning auth checks plus cached `getTenantId()`, `getRegion()`, and `getTeamsBaseUrl()` helpers.
- **Shared constants**: Magic numbers (page sizes, timeouts, thresholds) live in `constants.ts`.
- **MCP resources**: Passive resources (`teams://me/profile`, `teams://me/favorites`, `teams://status`) provide context discovery without tool calls.
- **Markdown to Teams HTML**: `markdownToTeamsHtml()` in `utils/parsers.ts` converts markdown (bold, italic, code, code blocks, strikethrough, lists, newlines) to the `RichText/Html` Teams expects. Used by `sendMessage()` and `editMessage()`. When messages contain @mentions or links, `parseContentWithMentionsAndLinks()` applies the same conversion to text between inline elements.
- **Auto-login on auth failure**: The `CallToolRequestSchema` handler in `server.ts` retries tool calls that fail with `AUTH_REQUIRED`/`AUTH_EXPIRED`, after one core refresh (`refreshTokensViaBrowser()`: HTTP refresh, then headless browser SSO). Auth tools (`teams_login`, `teams_status`) are excluded to avoid loops. Concurrent failures share the same in-flight refresh, so only one runs at a time.

### Dynamic Configuration from Session

All tenant-specific config is extracted from the user's session localStorage, so the server works across Teams environments (commercial, GCC, GCC-High, DoD):

- **Region & partition**: From `DISCOVER-REGION-GTM` (e.g. region `amer`, partition `02`), via cached `getRegion()`.
- **Teams base URL**: From the `chatServiceAfd` URL in `DISCOVER-REGION-GTM` (e.g. `https://teams.microsoft.com`, or `https://teams.microsoft.us` for government clouds), via cached `getTeamsBaseUrl()`.
- **Service URLs**: Full chatsvc, CSA, and mt/part URLs are in the config and passed to endpoint builders.

**Note**: The Substrate search URL (`substrate.office.com`) and the EDU Assignments URL (`assignments.edu.cloud.microsoft`) are hardcoded, as no config source has been found for them. These may need to become configurable if GCC/GCC-High/DoD users report issues.

## Authentication

### Login flow

`TEAMS_EXISTING_CHROME_DIR` opts into the user's already running Chrome 144+.
Interactive login owns one new Teams tab and captures only that origin and its
applicable cookies. `closeBrowser` disconnects CDP without closing the shared
context; incomplete login leaves its tab open. When HTTP refresh fails with a
non-retryable error (the 24 h refresh token expired), automatic refresh attaches
to this profile and renews in a background tab it creates and closes; Chrome's
connection prompt must be approved. A failed attempt pauses further Chrome
attempts for ten minutes (`teams_login` resets the pause, which lives in process memory). The renewal is gated before the session is written (`guardSessionWrites`): a capture holding any account other than the stored single one is discarded, so nothing is ever rolled back; a stored session with several accounts is not renewed automatically. Switching accounts needs an explicit `teams_login`.
`forceNew` is rejected before deleting any data in this mode.

All operations use direct API calls. A persistent browser profile (`~/.teams-mcp-server/browser-profile/`) stores Microsoft session cookies and MSAL tokens, enabling silent re-authentication.

1. **First login**: Visible browser opens, user authenticates, session state is saved, browser closes.
2. **Token expiry**: Headless browser (persistent profile) refreshes tokens via silent SSO, no interaction.
3. **Session fully expired**: Falls back to a visible browser for manual re-login (with extensions and saved form data available).
4. **All API operations**: Use cached tokens, no browser.

`teams_login` tries headless SSO before showing a visible browser. The exception is `forceNew`, which deletes the whole config directory (browser profile, cookies, MSAL caches, session state, token cache) and goes straight to a visible sign-in. The server supports one account at a time, and a shared profile let a previously signed-in account leak in: Teams kept offering it, and tokens from both accounts sat side by side in the saved session. Long-lived Microsoft session cookies (days/weeks) mean users rarely re-authenticate manually, even though MSAL tokens expire after ~1 hour.

A saved session holds only the tokens the browser itself had acquired, and Teams JS mints some lazily — the CSA (chatsvcagg) token behind favorites is routinely absent right after SSO, including after a `forceNew` sign-in from scratch. `teams_login` therefore tops up: if any core credential (Substrate, Skype Spaces, CSA, messaging cookies) is missing it runs one HTTP refresh before returning, so `teams_status` is accurate immediately after login instead of recovering on some later call. The top-up is skipped when the session is already complete, and a failure is logged but never fails the login.

Microsoft redirects Teams users to new hosts without warning (`teams.cloud.microsoft`, then `teams.chat.microsoft.com`), so every host check reads one list: `TEAMS_HOSTS` in `constants.ts`. A host missing from it makes `getAuthStatus()` report an unknown page on a session that is in fact signed in, and manual login then hangs with the window open until the 5-minute timeout.

The server uses the system browser via Playwright's `launchPersistentContext()` (Edge on Windows, Chrome on macOS/Linux; ~180MB saved vs bundled Chromium). Only one process can use the profile at a time (Chromium lock); the token-refresh module serializes refreshes to prevent concurrent access and session-state overwrites. If no system browser is found, the error suggests installing Chrome or running `npx playwright install chromium`.

### Token refresh

Refresh uses an HTTP-first strategy in `token-refresh-http.ts`:

1. **HTTP (~1s)**: Extract the MSAL refresh token from session state and POST to Azure AD's OAuth2 token endpoint for each required scope (Substrate, Skype Spaces, and chatsvcagg). Optional resources (EDU Assignments and Microsoft Graph) are acquired separately, on demand, so users who never call those tools incur no extra OAuth call. The Teams host client (`5e3ce6c0-…`) can mint both tokens directly; Teams web also caches its own Graph token (`Files.ReadWrite.All`), which is reused while valid. Optional auth can never block the rest of Teams: it uses a single HTTP exchange, never launches a browser or refreshes core credentials, and never returns `AUTH_REQUIRED`/`AUTH_EXPIRED` (which would trigger the server's auto-login). Optional tokens are selected by JWT audience, not MSAL target, because Graph and Assignments grant overlapping permission names. Definitive refusals are remembered for 30 minutes, per resource. Exchange the Skype Spaces token for the `skypetoken_asm` cookie via `authsvc.teams.microsoft.com/v1.0/authz`. Write updated tokens back to session state in MSAL cache format so `token-extractor.ts` finds them. The `Origin: https://teams.microsoft.com` header is required (the Teams client ID is a SPA; without it Azure AD returns AADSTS9002327).
2. **Browser fallback (~8s)**: If HTTP fails (e.g. refresh token expired, Conditional Access), a headless browser uses the persistent profile's session cookies for silent SSO.

Both are seamless (no window, no interaction). If both fail, the user must re-authenticate via `teams_login`. First login always needs a browser (no refresh token yet). Works identically for standard MS login and corporate SSO (ADFS/Okta federation). Test with `npm run cli -- login`.

### Auth per API

Different Teams APIs use different auth mechanisms:

| API | Auth Method | Helper Function |
|-----|-------------|-----------------|
| **Search / Email / People** (Substrate) | JWT Bearer from MSAL (People also needs `cvid`/`logicalId`) | `getValidSubstrateToken()` |
| **Messaging / Threads** (chatsvc) | `skypetoken_asm` cookie | `extractMessageAuth()` |
| **Favorites** (csa/conversationFolders) | CSA token from MSAL + `skypetoken_asm` | `extractCsaToken()` + `extractMessageAuth()` |
| **Calendar** (mt/part/calendarView) | Skype Spaces token + `skypetoken_asm` | `extractSkypeSpacesToken()` |
| **Transcripts** (Substrate WorkingSetFiles) | Substrate JWT + `Prefer` header | `getValidSubstrateToken()` |
| **Files** (Substrate AllFiles) | Substrate JWT + message auth for user MRI | `getValidSubstrateToken()` + `extractMessageAuth()` |
| **Profiles** (mt/part fetchShortProfile) | Skype Spaces token + `skypetoken_asm` | `requireSkypeSpacesAuthWithConfig()` |
| **Tags** (mt/part teams/{groupId}/tags) | Skype Spaces token + `skypetoken_asm` | `requireSkypeSpacesAuth()` |
| **Tabs and Notes** (Graph `/chats/{id}/tabs`, `/teams/{groupId}/channels/{id}/tabs`, `/shares` + `content?format=html`; chatsvc history for the Notes FileAdd event) | Teams client's Graph JWT (`TeamsTab.ReadWrite.All`, `Files.ReadWrite.All`) + `skypetoken_asm` for the history scan | `requireGraphTokenAsync()` + `requireMessageAuthWithConfig()` |
| **File downloads** (Graph drive items; SharePoint URLs resolved via `/shares`) | Teams client's Graph JWT (aud `https://graph.microsoft.com`); the resulting `downloadUrl` is pre-authenticated and gets no header | `requireGraphTokenAsync()` |
| **Image upload** (AMS, `ams` URL from `DISCOVER-REGION-GTM`) | `Authorization: skype_token {skypeToken}` + `X-Ms-Client-Version` (without it AMS answers 400 "platform id") | `extractMessageAuth()` + `getAmsBaseUrl()` |
| **File upload** (Graph `/me/drive`, `Microsoft Teams Chat Files` folder, then `/invite` to chat members) | Teams client's Graph JWT | `requireGraphTokenAsync()` |
| **Assignments** (assignments.edu.cloud.microsoft) | JWT Bearer for the Assignments app (aud `8f348934-…`) + `MS-Int-AppID: assignments-ui` header | `requireAssignmentsTokenAsync()` |

The `extract*`/`getValid*` helpers live in `auth/token-extractor`; the `require*` guards live in `utils/auth-guards`. Notes:
- The CSA API (favorites) needs GET to read; POST is only for modifications.
- The Substrate suggestions API requires `cvid` and `logicalId` correlation IDs in the body.
- Regional APIs (chatsvc, csa, mt/part) resolve their region via `getRegion()`; partitioned endpoints (mt/part Calendar) also use the partition suffix from `DISCOVER-REGION-GTM`.

### Session persistence and encryption

Two layers work together:

1. **Persistent browser profile** (`browser-profile/`): retains Microsoft session cookies, extensions, and autofill across launches; enables silent headless re-auth.
2. **Encrypted session state** (`session-state.json`): Playwright `storageState()` output from which tokens are extracted for browserless API calls.

Session state and token cache files are encrypted at rest with AES-256-GCM using a random key held by the OS credential store (`msteams-mcp` / `session-encryption-v2`), with 0o600 file permissions. Legacy snapshots require signing in again; the browser profile remains separately sensitive.

## MCP Tools

Tool definitions in `src/tools/*.ts` are the source of truth. Their `description` fields are sent to AI assistants via MCP, so keep them comprehensive: what the tool does, key parameters, common gotchas, and related tools. Do not maintain a duplicate tool list here.

**Design philosophy**: a minimal toolset - fewer, more powerful, composable tools rather than convenience wrappers. The AI builds queries using search operators.

For manual testing of all tools, see `docs/MANUAL-TEST-SCRIPT.md`.

## Development

Use a [skill `verify-msteams-mcp`](.agents/skills/verify-msteams-mcp/SKILL.md) para verificar o servidor compilado com um cliente MCP por stdio.

| Regra | O que a aplica |
|---|---|
| Sem novos ciclos nem imports de código compartilhado para funcionalidades ou para camadas acima | `quality/check-imports.mjs` via `npm run lint` |
| Arquivos de produção têm até 500 linhas. Arquivos acima do limite só podem diminuir | `quality/check-file-size.mjs` via `npm run lint` |
| Confirme o login com um token válido e aguarde o login manual se o Teams abrir com tokens expirados | `quality/check-login.mjs` via `npm run lint` |
| Comentários fora das exceções aprovadas só podem diminuir por arquivo | `quality/check-comments.mjs` via `npm run lint` |

```bash
npm run dev           # Run MCP server in development mode
npm run build         # Compile TypeScript
npm run lint          # Run ESLint (lint:fix to auto-fix)
npm start             # Run compiled MCP server
npm test              # Run unit tests
npm run test:watch    # Unit tests in watch mode
npm run test:coverage # Coverage report
npm run typecheck     # Type checking only
```

CI (GitHub Actions) runs lint, typecheck, tests, and build on every push and PR, plus a debounced doc-accuracy review on main commits. See `.github/workflows/`.

### CLI as test harness

`src/cli.ts` is a first-class, installable CLI (`msteams` bin) with full tool parity to the MCP server. It runs the server in-process over the SDK's `InMemoryTransport`, so every call exercises the real MCP protocol layer (tool definitions, input validation, response formatting). This makes it both the integration-test harness and the way to test against live Teams APIs. Use `npm run cli` from a clone (via `tsx`, no build needed) or the installed binary.

Everything user-facing is derived from the tool definitions, so a new tool is
callable, documented and type-coerced with no CLI changes:

- `src/cli/resolve.ts` resolves a typed command to a tool name (exact, then
  `teams_<cmd>`, `teams_get_<cmd>`, `teams_search_<cmd>`, a unique
  `teams_<cmd>*` prefix, then a unique substring match), and parses flags with
  `node:util` `parseArgs` using an options config built from the tool's JSON
  input schema. Types come from the schema, so there is no hand-maintained
  flag or numeric-field table. The first bare value maps to the first required
  string parameter. Unknown flags, bad numbers and missing required parameters
  are usage errors raised before the server is called.
- `src/cli/render.ts` prints any response shape: the first array becomes a
  numbered list with a headline field and labelled fields, everything else
  becomes labelled fields. There is no per-tool printer.
- `src/cli/help.ts` generates the command index (one line per command, first
  sentence of the description) and per-command help (flags, types, required
  markers) from the same definitions. Tool descriptions are written for an LLM,
  so help uses only their first sentence; `firstSentence()` treats a period
  followed by a non-capital (as in "e.g.") as mid-sentence.
- Grouping in the index comes from `toolCategories` in `tools/registry.ts`,
  derived from the same arrays as the registry itself.

Conventions worth keeping: data on stdout and diagnostics on stderr (all of
`utils/logger.ts` writes to stderr, since stdout is the MCP stdio channel),
colour and emoji only when `process.stdout.isTTY` and `NO_COLOR` is unset, and
exit codes 0 success / 1 tool failure / 2 malformed command. `--json` prints the
tool's own payload, not the MCP envelope.

```bash
npm run cli                                     # Command index
npm run cli -- help send_message                # One command in detail
npm run cli -- find_channel --query "support"   # Full tool name
npm run cli -- search "your query"              # Bare value -> --query
npm run cli -- login --force true               # Clear session and re-login
npm run cli -- search "your query" --json       # Tool payload as JSON
npm run cli -- search "your query" --from 25 --size 25  # Pagination
```

### Unit tests

Vitest, focused on pure functions and outcomes over implementation. Tests are colocated with source as `src/**/*.test.ts` and span `api/`, `auth/`, `cli/`, `tools/`, `types/` and `utils/`; `parsers.test.ts` is the largest, covering HTML stripping/entity decoding, deep-link generation, timestamp extraction, search/people/email result parsing, JWT profile extraction, token-status calculation, base64 GUID decoding, and user-ID extraction. Fixtures (`src/__fixtures__/api-responses.ts`) mirror real API shapes.

Run a subset with `npx vitest run src/utils/parsers.test.ts` (one file), `npx vitest run src/auth` (a directory), or `npx vitest run -t "extractObjectId"` (by test name).

### Extending

**New tool**: pick the appropriate `src/tools/*.ts` file (or add a category), define a Zod input schema and the MCP tool definition, implement the handler returning `ToolResult`, export it into the module's `*Tools` array, and register a new category in `tools/registry.ts`. Back it with `Result<T, McpError>` API functions.

**New API endpoint**: add the URL to `utils/api-config.ts`, add a function in the relevant `src/api/*.ts` using `httpRequest()`, and return `Result<T, McpError>`.

### Roadmap

When a roadmap item is completed, remove it entirely from `ROADMAP.md` - do not cross it out or mark it done.

## Troubleshooting

**Session/token expired**: call `teams_login` with `refresh: true`, or `npm run cli -- login --refresh true`, to recheck sign-in without deleting the profile. `forceNew: true` deletes local data and is unavailable in read-only mode.

**Browser won't launch (login)**: ensure Chrome (macOS/Linux) or Edge (Windows) is installed; as a fallback run `npx playwright install chromium`; check for browser processes holding the profile lock.

**Login timeout with MFA**: MCP clients have request timeouts (2-5 min). If SSO/MFA takes longer, the request times out but login continues in the background - completing MFA in the browser saves the session and later calls work. This is rare because headless SSO is tried first and a visible browser only opens when credentials are actually required.

**Search misses thread replies**: Substrate search is full-text and only returns messages matching the terms. A reply that does not contain the search keywords will not appear even if it is a direct reply. Workaround: after finding a message, use `teams_get_thread` with its `conversationId` for full context.

## Reference

### File locations

Session files live in a per-user config directory (consistent regardless of invocation method):

- **macOS/Linux**: `~/.teams-mcp-server/`
- **Windows**: `%APPDATA%\teams-mcp-server\`

Contents: `session-state.json` (encrypted session), `token-cache.json` (encrypted tokens), `browser-profile/` (persistent Chrome/Edge profile), `attachments/` (message attachments saved by `teams_download_attachment`: hashed conversation folder per message, `0700` directories, `0600` files, 100 MB cap per attachment via `MAX_ATTACHMENT_BYTES`). Dev-only: `./debug-output/` (gitignored screenshots/HTML). Reference docs: `docs/API-REFERENCE.md`, `docs/SESSION-DATA-REFERENCE.md`.

### Message deep links

Teams needs different deep-link formats per conversation type:

| Conversation Type | Format |
|-------------------|--------|
| **Channel (top-level)** | `/l/message/{channelId}/{msgTimestamp}` |
| **Channel (thread reply)** | `/l/message/{channelId}/{msgTimestamp}?parentMessageId={parentId}` |
| **1:1 / Group chat** | `/l/message/{chatId}/{msgTimestamp}?context={"contextType":"chat"}` |
| **Meeting chat** | `/l/message/{meetingId}/{msgTimestamp}?context={"contextType":"chat"}` |

Conversation ID patterns: channels `19:xxx@thread.tacv2`; meetings `19:meeting_xxx@thread.v2`; 1:1 `19:guid_guid@unq.gbl.spaces` (GUIDs sorted lexicographically); group chats `19:xxx@thread.v2`. To detect a thread reply, compare the `messageid` in `ClientConversationId` with the message's own `DateTimeReceived` timestamp; if they differ it needs `parentMessageId`.

### API internals

- **Conversation types**: chatsvc returns `threadType` (`topic`, `space`, `meeting`, `chat`) and `productThreadType` (`TeamsStandardChannel`, `TeamsTeam`, `TeamsPrivateChannel`, `Meeting`, `Chat`, `OneOnOne`). See `docs/API-REFERENCE.md`.
- **Virtual conversations**: IDs like `48:saved`, `48:threads`, `48:mentions`, `48:notifications`, `48:notes` aggregate across conversations; messages include `clumpId` for the source.
- **User ID formats**: `extractObjectId()` in `parsers.ts` handles raw GUIDs, MRIs (`8:orgid:...`), tenant-suffixed IDs, base64 GUIDs (little-endian), and Skype IDs.
- **Deleted messages**: returned with empty `content` and a `deletetime` property; filtered out in `getThreadMessages()` to avoid phantom "empty" messages.
- **Message ordering**: chatsvc returns newest-first by default; ascending when `startTime` is given. `getThreadMessages()` defaults to `order: 'desc'` but accepts `'asc'` for chronological reading.

### Known limitations

- **Presence/status**: real-time via WebSocket, not available over HTTP.
- **Assignments**: EDU-tenant feature only (education tenants that use Teams Assignments). List, get, attachments, attachment download, and the submission `submit`/`unsubmit` actions are verified live against an education tenant; the submission "view" action is verified against a captured web session. `submit`/`unsubmit` act on the user's real account (a re-submit records a new submitted date the teacher sees), are not replayed by HTTP retries, and only report success after reading back the expected submission state.

## Dependencies

- `@modelcontextprotocol/sdk`: MCP protocol implementation
- `playwright`: browser automation (login only)
- `zod`: runtime input validation
- `vitest`: unit testing (dev)

## Known pitfalls

- **docs-drift:** when changing session encryption, browser ownership or recovery behavior, update the authentication, troubleshooting and directory sections in the same PR. Compare documented recovery with the current auth-tool contracts and tests; reviewing prose does not require signing in or changing real sessions.
- A path/script existence check cannot detect the semantic omissions in historical heads `8038cee8ace05a880490ff04c272ae04fc8ae46a` and `e41eb412fdd19be6cb728ac8b14011f0bbc6d6e9`. This is a judgment pitfall, not a newly enforced mechanical check.

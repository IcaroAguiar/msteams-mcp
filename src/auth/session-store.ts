import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { randomUUID } from 'crypto';
import { encrypt, decrypt } from './crypto.js';
import { SESSION_EXPIRY_HOURS, TEAMS_HOSTS } from '../constants.js';
import * as log from '../utils/logger.js';

export const CONFIG_DIR = process.env.TEAMS_CONFIG_DIR ?? (process.platform === 'win32'
  ? path.join(process.env.APPDATA || path.join(os.homedir(), 'AppData', 'Roaming'), 'teams-mcp-server')
  : path.join(os.homedir(), '.teams-mcp-server'));
if (!path.isAbsolute(CONFIG_DIR)) throw new Error('TEAMS_CONFIG_DIR must be an absolute path.');
const SESSION_STATE_PATH = path.join(CONFIG_DIR, 'session-state.json');
const TOKEN_CACHE_PATH = path.join(CONFIG_DIR, 'token-cache.json');

const SECURE_FILE_MODE = 0o600;

// Restrict even an existing directory because it can contain browser cookies and session credentials.
export function ensureConfigDir(): void {
  fs.mkdirSync(CONFIG_DIR, { recursive: true, mode: 0o700 });
  fs.chmodSync(CONFIG_DIR, 0o700);
}

export interface SessionState {
  cookies: Array<{
    name: string;
    value: string;
    domain?: string;
    path?: string;
    expires?: number;
    httpOnly?: boolean;
    secure?: boolean;
    sameSite?: 'Strict' | 'Lax' | 'None';
  }>;
  origins: Array<{
    origin: string;
    localStorage: Array<{ name: string; value: string }>;
  }>;
}

export interface TokenCache {
  substrateToken: string;
  substrateTokenExpiry: number;
  extractedAt: number;
}

// Encrypt session credentials before writing them to an owner-only file.
function writeSecure(filePath: string, data: unknown): void {
  const json = JSON.stringify(data, null, 2);
  const encrypted = encrypt(json);
  
  const temporary = `${filePath}.${randomUUID()}.tmp`;
  try {
    fs.writeFileSync(temporary, JSON.stringify(encrypted), {
      mode: SECURE_FILE_MODE, encoding: 'utf8', flag: 'wx',
    });
    fs.renameSync(temporary, filePath);
  } finally {
    fs.rmSync(temporary, { force: true });
  }
}

function readSecure<T>(filePath: string): T | null {
  if (!fs.existsSync(filePath)) return null;
  try {
    return JSON.parse(decrypt(JSON.parse(fs.readFileSync(filePath, 'utf8')))) as T;
  } catch (error) {
    log.error('session-store', `Failed to read ${filePath}: ${error instanceof Error ? error.message : error}`);
    return null;
  }
}

export function hasSessionState(): boolean {
  return fs.existsSync(SESSION_STATE_PATH);
}

export function readSessionState(): SessionState | null {
  return readSecure<SessionState>(SESSION_STATE_PATH);
}

export function writeSessionState(state: SessionState): void {
  ensureConfigDir();
  writeSecure(SESSION_STATE_PATH, state);
}

// Reset the browser profile along with the session and token caches so no previous account remains.
export function clearAllLocalData(): void {
  fs.rmSync(CONFIG_DIR, { recursive: true, force: true });
}

function getSessionAge(): number | null {
  if (!hasSessionState()) {
    return null;
  }

  const stats = fs.statSync(SESSION_STATE_PATH);
  const ageMs = Date.now() - stats.mtimeMs;
  return ageMs / (1000 * 60 * 60);
}

export function isSessionLikelyExpired(): boolean {
  const age = getSessionAge();
  if (age === null) return true;
  return age > SESSION_EXPIRY_HOURS;
}

export function readTokenCache(): TokenCache | null {
  return readSecure<TokenCache>(TOKEN_CACHE_PATH);
}

export function writeTokenCache(cache: TokenCache): void {
  ensureConfigDir();
  writeSecure(TOKEN_CACHE_PATH, cache);
}

export function clearTokenCache(): void {
  if (fs.existsSync(TOKEN_CACHE_PATH)) {
    fs.unlinkSync(TOKEN_CACHE_PATH);
  }
}

const TEAMS_ORIGINS = TEAMS_HOSTS.map(host => `https://${host}`);

function hasSubstrateSearchToken(
  localStorage: SessionState['origins'][number]['localStorage'] | undefined
): boolean {
  for (const item of localStorage ?? []) {
    try {
      const entry = JSON.parse(item.value) as { target?: string; secret?: string };
      if (
        entry.target?.includes('SubstrateSearch') &&
        typeof entry.secret === 'string' &&
        entry.secret.startsWith('ey')
      ) {
        return true;
      }
    } catch {
      // ignore non-JSON localStorage values
    }
  }
  return false;
}

export function getTeamsOrigin(state: SessionState): SessionState['origins'][number] | null {
  if (!state.origins) return null;

  const withSubstrate = state.origins.find(o => hasSubstrateSearchToken(o.localStorage));
  if (withSubstrate) return withSubstrate;

  for (const knownOrigin of TEAMS_ORIGINS) {
    const origin = state.origins.find(o => o.origin === knownOrigin);
    if (origin) return origin;
  }

  return state.origins.find(o => TEAMS_HOSTS.some(host => o.origin.includes(host))) ?? null;
}

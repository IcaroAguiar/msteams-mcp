
import type { Page, BrowserContext } from 'playwright';
import { saveSessionState } from './context.js';
import {
  OVERLAY_STEP_PAUSE_MS,
  OVERLAY_COMPLETE_PAUSE_MS,
  TEAMS_HOSTS,
} from '../constants.js';
import { extractSubstrateToken } from '../auth/token-extractor.js';
import * as logger from '../utils/logger.js';

const TEAMS_URL = 'https://teams.microsoft.com';


const PROGRESS_OVERLAY_ID = 'mcp-login-progress-overlay';

type OverlayPhase = 'signed-in' | 'saving' | 'complete' | 'error';

const OVERLAY_CONTENT: Record<OverlayPhase, { message: string; detail: string }> = {
  'signed-in': {
    message: "You're signed in!",
    detail: 'Setting up your connection to Teams...',
  },
  'saving': {
    message: 'Saving your session...',
    detail: "So you won't need to log in again.",
  },
  'complete': {
    message: 'All done!',
    detail: 'This window will close automatically.',
  },
  'error': {
    message: 'Something went wrong',
    detail: 'Please try again or check the console for details.',
  },
};

async function showLoginProgress(
  page: Page,
  phase: OverlayPhase,
  options: { pause?: boolean } = {}
): Promise<void> {
  const content = OVERLAY_CONTENT[phase];
  const isComplete = phase === 'complete';
  const isError = phase === 'error';

  try {
    await page.evaluate(({ id, message, detail, complete, error }) => {
      const existing = document.getElementById(id);
      if (existing) existing.remove();

      const overlay = document.createElement('div');
      overlay.id = id;
      Object.assign(overlay.style, {
        position: 'fixed',
        top: '0',
        left: '0',
        right: '0',
        bottom: '0',
        background: 'rgba(0, 0, 0, 0.7)',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        zIndex: '999999',
        fontFamily: "'Segoe UI', system-ui, sans-serif",
      });

      const modal = document.createElement('div');
      Object.assign(modal.style, {
        background: 'white',
        borderRadius: '12px',
        padding: '40px 48px',
        maxWidth: '420px',
        textAlign: 'center',
        boxShadow: '0 8px 32px rgba(0, 0, 0, 0.3)',
      });

      const icon = document.createElement('div');
      const iconBg = error ? '#c42b1c' : complete ? '#107c10' : '#5b5fc7';
      Object.assign(icon.style, {
        width: '64px',
        height: '64px',
        borderRadius: '50%',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        fontSize: '32px',
        background: iconBg,
        color: 'white',
        margin: '0 auto 24px',
      });
      icon.textContent = error ? '✕' : complete ? '✓' : '⋯';

      const title = document.createElement('h2');
      Object.assign(title.style, {
        margin: '0 0 12px',
        fontSize: '20px',
        fontWeight: '600',
        color: '#242424',
      });
      title.textContent = message;

      const detailEl = document.createElement('p');
      Object.assign(detailEl.style, {
        margin: '0',
        fontSize: '14px',
        color: '#616161',
        lineHeight: '1.5',
      });
      detailEl.textContent = detail;

      modal.appendChild(icon);
      modal.appendChild(title);
      modal.appendChild(detailEl);
      overlay.appendChild(modal);
      document.body.appendChild(overlay);
    }, {
      id: PROGRESS_OVERLAY_ID,
      message: content.message,
      detail: content.detail,
      complete: isComplete,
      error: isError,
    });

    if (options.pause) {
      const pauseMs = isComplete ? OVERLAY_COMPLETE_PAUSE_MS : OVERLAY_STEP_PAUSE_MS;
      await page.waitForTimeout(pauseMs);
    }
  } catch {
    // Overlay is cosmetic - don't fail login if it can't be shown
  }
}


const LOGIN_URL_PATTERNS = [
  'login.microsoftonline.com',
  'login.live.com',
  'login.microsoft.com',
];

interface AuthStatus {
  isAuthenticated: boolean;
  isOnLoginPage: boolean;
  currentUrl: string;
}

function isLoginUrl(url: string): boolean {
  return LOGIN_URL_PATTERNS.some(pattern => url.includes(pattern));
}

export async function getAuthStatus(page: Page): Promise<AuthStatus> {
  const currentUrl = page.url();
  const onLoginPage = isLoginUrl(currentUrl);

  if (onLoginPage) {
    return {
      isAuthenticated: false,
      isOnLoginPage: true,
      currentUrl,
    };
  }

  // On a Teams domain, a live MSAL token is the proof of sign-in: it is what
  // every API call needs and what the saved session is for. Teams' own DOM
  // markers are not a usable signal — new Teams renders none of the `data-tid`
  // elements earlier versions exposed, so waiting for them left a completed
  // login undetected and the browser window open until the manual-login
  // timeout.
  if (isTeamsUrl(currentUrl)) {
    return {
      isAuthenticated: await checkBrowserTokenExpiry(page) > 0,
      isOnLoginPage: false,
      currentUrl,
    };
  }

  return {
    isAuthenticated: false,
    isOnLoginPage: false,
    currentUrl,
  };
}

const LOGIN_REDIRECT_TIMEOUT_MS = 5000;

export function isTeamsUrl(url: string): boolean {
  return TEAMS_HOSTS.some(host => url.includes(host));
}

async function navigateToTeams(page: Page): Promise<AuthStatus> {
  await page.goto(TEAMS_URL, { waitUntil: 'domcontentloaded' });

  const redirectDetected = await page.waitForURL(url => isLoginUrl(url.href), {
    timeout: LOGIN_REDIRECT_TIMEOUT_MS,
    waitUntil: 'commit',
  }).then(() => true, () => false);

  const currentUrl = page.url();
  
  if (redirectDetected || isLoginUrl(currentUrl)) {
    return {
      isAuthenticated: false,
      isOnLoginPage: true,
      currentUrl,
    };
  }

  if (!isTeamsUrl(currentUrl)) {
    return {
      isAuthenticated: false,
      isOnLoginPage: false,
      currentUrl,
    };
  }

  return {
    isAuthenticated: true,
    isOnLoginPage: false,
    currentUrl,
  };
}

const MANUAL_LOGIN_TIMEOUT_MS = 5 * 60 * 1000;

async function waitForManualLogin(
  page: Page,
  context: BrowserContext,
  onProgress?: (message: string) => void,
  showOverlay: boolean = true
): Promise<void> {
  const startTime = Date.now();
  const log = onProgress ?? console.log;

  log('Waiting for manual login...');

  while (Date.now() - startTime < MANUAL_LOGIN_TIMEOUT_MS) {
    const status = await getAuthStatus(page);

    if (status.isAuthenticated) {
      log('Authentication successful!');

      if (showOverlay) {
        await showLoginProgress(page, 'signed-in', { pause: true });
        await showLoginProgress(page, 'saving');
      }

      const tokensReady = await waitForTokenRefresh(page, context, onProgress);
      if (!tokensReady) {
        await saveSessionState(context);
      }
      log('Session state saved.');

      if (showOverlay) {
        await showLoginProgress(page, 'complete', { pause: true });
      }

      return;
    }

    await page.waitForTimeout(2000);
  }

  if (showOverlay) {
    await showLoginProgress(page, 'error', { pause: true });
  }

  throw new Error('Authentication timeout: user did not complete login within the allowed time');
}


const TOKEN_REFRESH_WAIT_TIMEOUT_MS = 20000;

const TOKEN_REFRESH_POLL_INTERVAL_MS = 1000;

async function checkBrowserTokenExpiry(page: Page): Promise<number> {
  try {
    const plaintextExpiry = await page.evaluate(() => {
      const now = Date.now();
      let bestExpiry = -1;

      for (let i = 0; i < localStorage.length; i++) {
        const value = localStorage.getItem(localStorage.key(i)!);
        if (!value) continue;

        try {
          const entry = JSON.parse(value);
          const target = entry.target as string | undefined;
          if (!target?.includes('SubstrateSearch')) continue;

          const secret = entry.secret as string | undefined;
          if (!secret?.startsWith('ey')) continue;

          const b64 = secret.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
          const payload = JSON.parse(atob(b64));
          if (typeof payload.exp !== 'number') continue;

          const expiryMs = payload.exp * 1000;
          if (expiryMs <= now) continue;

          const minsRemaining = Math.round((expiryMs - now) / 60000);
          if (minsRemaining > bestExpiry) {
            bestExpiry = minsRemaining;
          }
        } catch {
          continue;
        }
      }

      return bestExpiry;
    });
    if (plaintextExpiry > 0) return plaintextExpiry;
    const origin = await page.evaluate(() => ({
      origin: location.origin,
      localStorage: Object.keys(localStorage).filter(name => name.startsWith('msal.'))
        .map(name => ({ name, value: localStorage.getItem(name)! })),
    }));
    const token = extractSubstrateToken({
      cookies: await page.context().cookies(origin.origin),
      origins: [origin],
    });
    return token ? Math.round((token.expiry.getTime() - Date.now()) / 60000) : -1;
  } catch {
    return -1;
  }
}

async function waitForTokenRefresh(
  page: Page,
  context: BrowserContext,
  onProgress?: (message: string) => void,
): Promise<boolean> {
  const log = onProgress ?? ((msg: string) => logger.debug('auth', msg));
  
  log('Waiting for MSAL to refresh tokens...');
  const startTime = Date.now();
  
  while (Date.now() - startTime < TOKEN_REFRESH_WAIT_TIMEOUT_MS) {
    const minsRemaining = await checkBrowserTokenExpiry(page);
    
    if (minsRemaining > 0) {
      await saveSessionState(context);
      log(`Token refresh detected (${minsRemaining} mins valid).`);
      return true;
    }
    
    await page.waitForTimeout(TOKEN_REFRESH_POLL_INTERVAL_MS);
  }
  
  log('Token refresh timed out.');
  return false;
}

export async function ensureAuthenticated(
  page: Page,
  context: BrowserContext,
  onProgress?: (message: string) => void,
  showOverlay: boolean = true,
  headless: boolean = false
): Promise<void> {
  const log = onProgress ?? console.log;

  log('Navigating to Teams...');
  const status = await navigateToTeams(page);

  if (status.isAuthenticated) {
    log('Teams loaded — checking session tokens.');
    const tokenValid = await checkBrowserTokenExpiry(page) > 0;
    
    if (tokenValid) {
      await saveSessionState(context);
      log('Session state saved.');
      return;
    }
    
    if (headless) {
      log('Tokens expired, waiting for MSAL to refresh...');
      const refreshed = await waitForTokenRefresh(page, context, onProgress);
      
      if (refreshed) {
        return;
      }
      
      throw new Error('Headless SSO failed: MSAL token refresh timed out');
    }
    
    // No redirect to login does not mean signed in: Teams can render with the
    // Microsoft SSO session gone and only a dead SPA refresh token in its cache.
    // Keep the window open until a live token appears (silently or by sign-in).
    log('Tokens expired. Sign in in the browser window if prompted.');
    await waitForManualLogin(page, context, onProgress, showOverlay);
    return;
  }

  if (headless) {
    const reason = status.isOnLoginPage 
      ? 'Login page detected - user credentials required'
      : `Unexpected page state: ${status.currentUrl}`;
    throw new Error(`Headless SSO failed: ${reason}`);
  }

  log(status.isOnLoginPage
    ? 'Login required. Please complete authentication in the browser window.'
    : 'Unexpected page state. Waiting for authentication...');
  await waitForManualLogin(page, context, onProgress, showOverlay);
}

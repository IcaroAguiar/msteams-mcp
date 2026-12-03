
import { chromium, type Browser, type BrowserContext, type Page } from 'playwright';
import * as fs from 'fs';
import * as path from 'path';
import {
  ensureConfigDir,
  CONFIG_DIR,
  writeSessionState,
  type SessionState,
} from '../auth/session-store.js';
import { clearRegionCache } from '../utils/auth-guards.js';
import * as log from '../utils/logger.js';
import { captureTeamsPage, connectExistingChrome, existingChromeRequested } from './existing-chrome.js';

type BrowserSession = {
  context: BrowserContext;
  page: Page;
};
export type BrowserManager = BrowserSession & (
  { kind: 'owned' } | { kind: 'attached'; browser: Browser }
);
const attachedPages = new WeakMap<BrowserContext, Page>();
const sessionGates = new WeakMap<BrowserContext, (state: SessionState) => void>();

export function guardSessionWrites(context: BrowserContext, gate: (state: SessionState) => void): void {
  sessionGates.set(context, gate);
}

const BROWSER_PROFILE_DIR = path.join(CONFIG_DIR, 'browser-profile');

const SINGLETON_LOCK_PATH = path.join(BROWSER_PROFILE_DIR, 'SingletonLock');

function isProcessRunning(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    return !(error instanceof Error && 'code' in error && error.code === 'ESRCH');
  }
}

function cleanupStaleSingletonLock(): boolean {
  if (!fs.existsSync(SINGLETON_LOCK_PATH)) {
    return false;
  }

  try {
    const linkTarget = fs.readlinkSync(SINGLETON_LOCK_PATH);
    const pidMatch = linkTarget.match(/-(\d+)$/);
    
    if (pidMatch) {
      const pid = parseInt(pidMatch[1], 10);
      
      if (isProcessRunning(pid)) {
        return false;
      }
      
      log.info('browser', `Removing stale SingletonLock (PID ${pid} not running)`);
      fs.unlinkSync(SINGLETON_LOCK_PATH);
      return true;
    }
  } catch {
    return false;
  }

  return false;
}

function getBrowserChannel(): 'msedge' | 'chrome' {
  return process.platform === 'win32' ? 'msedge' : 'chrome';
}

export async function createBrowserContext(
  { headless = true }: { headless?: boolean } = {}
): Promise<BrowserManager> {
  ensureConfigDir();

  if (existingChromeRequested()) {
    const manager = await connectExistingChrome({ background: headless });
    attachedPages.set(manager.context, manager.page);
    return manager;
  }

  const channel = getBrowserChannel();

  cleanupStaleSingletonLock();

  const launchBrowser = async (): Promise<BrowserManager> => {
    const context = await chromium.launchPersistentContext(BROWSER_PROFILE_DIR, {
      headless,
      channel,
      viewport: { width: 1280, height: 800 },
      acceptDownloads: false,
    });

    const page = context.pages()[0] ?? await context.newPage();

    return { kind: 'owned', context, page };
  };

  try {
    return await launchBrowser();
  } catch (error) {
    const errorMessage = error instanceof Error ? error.message : String(error);
    
    if (errorMessage.includes('ProcessSingleton') || errorMessage.includes('SingletonLock')) {
      throw new Error('The Teams login profile is in use. Close its login window before retrying.');
    }

    const browserName = channel === 'msedge' ? 'Microsoft Edge' : 'Google Chrome';
    const installHint = channel === 'msedge'
      ? 'Edge should be pre-installed on Windows. Try updating Windows or reinstalling Edge.'
      : 'Install Chrome from https://www.google.com/chrome/ or run: npx playwright install chromium';

    throw new Error(
      `Could not launch ${browserName}. ${installHint}\n\n` +
      `Original error: ${errorMessage}`
    );
  }
}

export async function saveSessionState(context: BrowserContext): Promise<void> {
  const attachedPage = attachedPages.get(context);
  const state = attachedPage ? await captureTeamsPage(attachedPage) : await context.storageState();
  sessionGates.get(context)?.(state);
  writeSessionState(state);
  clearRegionCache();
}

export async function closeBrowser(
  manager: BrowserManager,
  saveSession: boolean = true
): Promise<void> {
  try {
    if (saveSession) {
      await saveSessionState(manager.context);
      if (manager.kind === 'attached') await manager.page.close().catch(() => {
        log.warn('browser', 'The Teams login tab could not be closed; Chrome remains open.');
      });
    }
  } finally {
    if (manager.kind === 'attached') {
      attachedPages.delete(manager.context);
      // CDP close disconnects Playwright; closing the default context would close the user's Chrome.
      await manager.browser.close();
    } else {
      await manager.context.close();
    }
  }
}

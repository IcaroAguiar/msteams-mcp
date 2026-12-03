
type LogLevel = 'error' | 'warn' | 'info' | 'debug';

const LEVEL_PRIORITY: Record<LogLevel, number> = {
  error: 0,
  warn: 1,
  info: 2,
  debug: 3,
};

function getConfiguredLevel(): LogLevel {
  const env = process.env.LOG_LEVEL?.toLowerCase();
  if (env && env in LEVEL_PRIORITY) return env as LogLevel;
  return 'info';
}

let currentLevel = getConfiguredLevel();

function shouldLog(level: LogLevel): boolean {
  return LEVEL_PRIORITY[level] <= LEVEL_PRIORITY[currentLevel];
}

export function setLogLevel(level: LogLevel): void {
  currentLevel = level;
}

export function error(context: string, message: string): void {
  if (shouldLog('error')) {
    console.error(`[${context}] ${message}`);
  }
}

export function warn(context: string, message: string): void {
  if (shouldLog('warn')) {
    console.warn(`[${context}] ${message}`);
  }
}

export function info(context: string, message: string): void {
  if (shouldLog('info')) {
    console.error(`[${context}] ${message}`);
  }
}

export function debug(context: string, message: string): void {
  if (shouldLog('debug')) {
    console.error(`[${context}] ${message}`);
  }
}

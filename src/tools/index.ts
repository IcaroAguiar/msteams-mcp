
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { z } from 'zod';
import type { McpError } from '../types/errors.js';

export type ToolResult = 
  | { success: true; data: Record<string, unknown> }
  | { success: false; error: McpError };

import type { Result } from '../types/result.js';

export function handleApiResult<T>(
  result: Result<T>,
  transform: (value: T) => Record<string, unknown>
): ToolResult {
  if (!result.ok) {
    return { success: false, error: result.error };
  }
  return { success: true, data: transform(result.value) };
}

export interface RegisteredTool<TInput extends z.ZodType = z.ZodType> {
  definition: Tool;
  schema: TInput;
  handler: (input: z.infer<TInput>) => Promise<ToolResult>;
}

export * from './search-tools.js';
export * from './message-tools.js';
export * from './people-tools.js';
export * from './auth-tools.js';
export * from './meeting-tools.js';
export * from './file-tools.js';
export * from './tag-tools.js';
export * from './tab-tools.js';
export * from './assignment-tools.js';
export * from './registry.js';

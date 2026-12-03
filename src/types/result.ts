
import type { McpError } from './errors.js';

export interface Ok<T> {
  ok: true;
  value: T;
}

export interface Err<E = McpError> {
  ok: false;
  error: E;
}

export type Result<T, E = McpError> = Ok<T> | Err<E>;

export function ok<T>(value: T): Ok<T> {
  return { ok: true, value };
}

export function err<E = McpError>(error: E): Err<E> {
  return { ok: false, error };
}

#!/usr/bin/env node

import { runServer } from './server.js';
import { runHttpServer } from './http.js';

const httpPort = process.env.TEAMS_MCP_HTTP_PORT;
const start = process.argv.includes('--http') || httpPort
  ? runHttpServer({
      host: process.env.TEAMS_MCP_HTTP_HOST ?? '127.0.0.1',
      port: Number(httpPort ?? 47830),
      token: process.env.TEAMS_MCP_TOKEN || undefined,
    })
  : runServer();

start.catch((error) => {
  console.error('Fatal error:', error);
  process.exit(1);
});

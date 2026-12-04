#!/usr/bin/env node
import { existsSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { isAbsolute, join, relative } from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const root = fileURLToPath(new URL('../../../../', import.meta.url));
const { version } = createRequire(import.meta.url)('../../../../package.json');
const entry = join(root, 'dist', 'index.js');
const features = ['catalogo', 'busca', 'sessao', 'favoritos', 'envio'];
const requested = process.argv.slice(2);
const selected = new Set(requested.length ? requested : features);

if ([...selected].some(feature => !features.includes(feature)) || !existsSync(entry)) {
  console.error('Compile com npm run build e informe apenas catalogo, busca, sessao, favoritos ou envio.');
  process.exit(2);
}

const platformConfig = process.platform === 'win32'
  ? join(process.env.APPDATA || join(homedir(), 'AppData', 'Roaming'), 'teams-mcp-server')
  : join(homedir(), '.teams-mcp-server');
const localConfig = process.env.TEAMS_CONFIG_DIR ?? platformConfig;
if (!isAbsolute(localConfig)) {
  console.error('TEAMS_CONFIG_DIR precisa ser um caminho absoluto.');
  process.exit(2);
}

const evidenceRoot = join(root, 'debug-output');
mkdirSync(evidenceRoot, { recursive: true });
const evidence = mkdtempSync(join(evidenceRoot, 'verify-msteams-mcp-'));
const disposableConfig = join(evidence, 'sessao-temporaria');
const hasLocalSession = existsSync(join(localConfig, 'session-state.json'));
const transport = new StdioClientTransport({
  command: process.execPath,
  args: [entry],
  cwd: root,
  env: {
    TEAMS_CONFIG_DIR: hasLocalSession ? localConfig : disposableConfig,
    TEAMS_READ_ONLY: '1',
  },
  stderr: 'ignore',
});
const client = new Client({ name: 'verify-msteams-mcp', version: '1.0.0' });
const timeout = { timeout: 45_000 };
const lines = [];
let phase = 'initialize';

function record(line) {
  lines.push(line);
  console.log(line);
}

function check(condition, message) {
  if (!condition) {
    record('Falhou — ' + message);
    throw new Error('check');
  }
}

async function payload(name, args = {}) {
  const result = await client.callTool({ name, arguments: args }, undefined, timeout);
  check(result.content?.[0]?.type === 'text', name + ' deve devolver texto JSON');
  return { data: JSON.parse(result.content[0].text), isError: result.isError === true };
}

async function read(uri) {
  const { contents } = await client.readResource({ uri }, timeout);
  const [content] = contents;
  check(contents.length === 1 && content.uri === uri &&
    content.mimeType === 'application/json' && typeof content.text === 'string',
  uri + ' deve devolver um conteúdo JSON com a URI pedida');
  return JSON.parse(content.text);
}

async function doctor() {
  const server = client.getServerVersion();
  const capabilities = client.getServerCapabilities();
  check(server?.name === 'teams-mcp' && server.version === version &&
    capabilities?.tools && capabilities?.resources, 'identidade, versão e capacidades no initialize');
  return status();
}

async function status() {
  const { data, isError } = await payload('teams_status');
  check(!isError && data?.success === true && data.version === version &&
    data.session?.exists === hasLocalSession && typeof data.session?.likelyExpired === 'boolean' &&
    typeof data.directApi?.available === 'boolean' && typeof data.messaging?.available === 'boolean' &&
    typeof data.favorites?.available === 'boolean', 'contrato de teams_status');
  return data;
}

async function catalogo() {
  const { tools } = await client.listTools({}, timeout);
  const { resources } = await client.listResources({}, timeout);
  const search = tools.find(tool => tool.name === 'teams_search');
  check(search?.inputSchema.required?.includes('query') &&
    search.inputSchema.properties?.query?.type === 'string' &&
    tools.some(tool => tool.name === 'teams_status') &&
    !tools.some(tool => tool.name === 'teams_send_message'), 'catálogo de ferramentas em modo somente leitura');
  check(['teams://status', 'teams://me/profile', 'teams://me/favorites']
    .every(uri => resources.some(resource => resource.uri === uri)), 'catálogo de recursos');
  record('catalogo — tools/list e resources/list retornaram os contratos esperados');
}

async function busca(report) {
  if (!report.directApi.available || report.session.likelyExpired) {
    record('busca — unverified: login ausente (teams_status sem sessão de busca válida)');
    return;
  }
  if (!(report.directApi.minutesRemaining > 15)) {
    record('busca — unverified: token de busca perto de expirar; a chamada renovaria a sessão');
    return;
  }
  const { data, isError } = await payload('teams_search', { query: 'is:Messages', size: 1, maxResults: 1 });
  check(!isError && data?.success === true && Array.isArray(data.results) &&
    data.resultCount === data.results.length && data.results.length <= 1 &&
    data.pagination?.returned === data.results.length, 'teams_search deve devolver resultados paginados');
  record('busca — teams_search retornou ' + data.resultCount + ' resultado(s) na página de um');
}

async function sessao(report) {
  const resource = await read('teams://status');
  check(resource?.session?.exists === report.session.exists &&
    resource?.directApi?.available === report.directApi.available &&
    typeof resource?.session?.likelyExpired === 'boolean' &&
    typeof resource?.messaging?.available === 'boolean' &&
    typeof resource?.favorites?.available === 'boolean', 'teams://status deve refletir a sessão e o estado da busca');
  record('sessao — teams_status e teams://status confirmaram o estado da sessão');

  const profile = await read('teams://me/profile');
  if (profile?.error === 'No valid session' && !report.directApi.available && !report.messaging.available) {
    record('sessao/perfil — unverified: login ausente (teams://me/profile)');
    return;
  }
  check(typeof profile?.id === 'string' && profile.id.length > 0 &&
    typeof profile.displayName === 'string' && profile.displayName.length > 0 &&
    profile.mri === '8:orgid:' + profile.id, 'teams://me/profile deve devolver um perfil com ID e nome');
  record('sessao/perfil — teams://me/profile retornou ID, MRI e nome válidos');
}

async function favoritos(report) {
  if (!report.messaging.available || !report.favorites.available) {
    record('favoritos — unverified: login ausente (teams_status sem credenciais de mensagens e favoritos válidas)');
    return;
  }

  const items = await read('teams://me/favorites');
  if (typeof items?.error === 'string' && items.error.startsWith('HTTP 401:')) {
    record('favoritos — unverified: login ausente (teams://me/favorites recebeu HTTP 401)');
    return;
  }
  check(Array.isArray(items) && items.every(item =>
    typeof item?.conversationId === 'string' && item.conversationId.length > 0),
  'teams://me/favorites deve devolver uma lista de conversas');
  record('favoritos — teams://me/favorites retornou ' + items.length + ' conversa(s)');
}

async function envio() {
  const { data, isError } = await payload('teams_send_message');
  check(isError && data?.success === false && data.errorCode === 'ACCESS_DENIED',
    'teams_send_message deve responder ACCESS_DENIED em modo somente leitura');
  record('envio — tools/call teams_send_message {} retornou ACCESS_DENIED');
  record('envio/persistência — verified-unreachable (envio real exige modo de escrita; a renovação pode ocorrer em falha de autenticação)');
}

try {
  await client.connect(transport, timeout);
  phase = 'doctor';
  const report = await doctor();
  record('Doctor — teams-mcp ' + version + ' via stdio, build da worktree');
  record('Doctor — busca ' + (report.directApi.available ? 'disponível' : 'indisponível') +
    ', mensagens ' + (report.messaging.available ? 'disponíveis' : 'indisponíveis') +
    ', favoritos ' + (report.favorites.available ? 'disponíveis' : 'indisponíveis'));
  if (!report.directApi.available && !report.messaging.available) {
    record('Doctor — unverified: login ausente');
  }

  const drive = { catalogo, busca, sessao, favoritos, envio };
  for (const feature of selected) {
    phase = feature;
    await drive[feature](report);
  }
  record('Resultado — passou');
} catch (error) {
  if (error?.message !== 'check') {
    record('Erro — ' + (error?.name ?? 'desconhecido') + (error?.code === undefined ? '' : ', código ' + error.code));
  }
  record('Resultado — falhou em ' + phase);
  if (phase !== 'initialize' && phase !== 'doctor') {
    try {
      await doctor();
      record('Doctor após falha — servidor e teams_status responderam');
    } catch {
      record('Doctor após falha — não confirmou servidor e teams_status');
    }
  }
  process.exitCode = 1;
} finally {
  await transport.close();
  rmSync(disposableConfig, { recursive: true, force: true });
  record('Cleanup — processo MCP encerrado e sessão temporária removida se criada');
  const log = join(evidence, 'resultado.txt');
  writeFileSync(log, lines.join('\n') + '\n', { mode: 0o600 });
  console.log('Evidência — ' + relative(process.cwd(), log));
}

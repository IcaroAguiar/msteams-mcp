# Ler conversas favoritas

O cliente MCP abre a lista de conversas que a conta marcou como favoritas no Teams.

## Triggers

- `src/server.ts`
- `src/api/csa-api.ts`
- `src/api/chatsvc-messaging.ts`
- `src/utils/auth-guards.ts`
- `src/utils/api-config.ts`
- `src/utils/http.ts`

## Sub-features

- Ler a lista atual pelo recurso `teams://me/favorites`.

## How to get to it (user POV)

Abra `teams://me/favorites` na lista de recursos do cliente MCP.

## Driving it with the MCP client

Após compilar, rode `.agents/skills/verify-msteams-mcp/bin/verify.mjs favoritos`. Com credenciais disponíveis para mensagens e favoritos, o cliente espera uma lista JSON concluída e exige um `conversationId` em cada item. A evidência registra a contagem. Sem as credenciais ou com HTTP 401 do Teams, registra `unverified: login ausente`.

## Gotchas

Uma conta sem conversas favoritas pode retornar uma lista vazia. Erros do recurso fora do caso de sessão inválida reprovam o fluxo, mesmo com resposta MCP bem-sucedida. Esta receita prova a entrada por recurso. A ferramenta `teams_get_favorites` segue a recuperação automática de sessão das ferramentas e fica fora da receita.

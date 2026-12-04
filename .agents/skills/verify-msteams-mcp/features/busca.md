# Buscar mensagens

Um cliente MCP chama `teams_search` para encontrar mensagens. É o fluxo central do produto e usa a API de busca do Substrate, um serviço diferente do de favoritos.

## Triggers

- `src/tools/search-tools.ts`
- `src/api/substrate-api.ts`
- `src/server.ts`
- `src/auth/`

## Sub-features

- Buscar com uma consulta fixa e página de um resultado.
- Ler o contrato da resposta: contagem, paginação e lista de resultados.

## How to get to it (user POV)

Em um cliente MCP conectado por stdio, peça uma busca de mensagens no Teams.

## Driving it with the MCP client

Após compilar, rode `.agents/skills/verify-msteams-mcp/bin/verify.mjs busca`. O helper chama `teams_search` com `{ "query": "is:Messages", "size": 1, "maxResults": 1 }` e exige `success`, `resultCount` igual ao tamanho de `results`, no máximo um resultado e `pagination.returned` numérico. Uma lista vazia também passa. A evidência registra só a contagem, sem conteúdo, IDs ou nomes.

## Gotchas

`teams_search` é uma chamada de ferramenta: se a API responder com erro de autenticação, o servidor tenta renovar a sessão pelo navegador. Por isso o helper só busca quando o Doctor informa busca disponível e sessão não expirada; caso contrário registra `unverified: login ausente`.

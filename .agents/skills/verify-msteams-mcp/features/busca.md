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

Após compilar, rode `.agents/skills/verify-msteams-mcp/bin/verify.mjs busca`. O helper chama `teams_search` com `{ "query": "is:Messages", "size": 1, "maxResults": 1 }` e exige `success`, `resultCount` igual ao tamanho de `results`, no máximo um resultado e `pagination.returned` igual ao tamanho de `results`. Uma lista vazia também passa. A evidência registra só a contagem, sem conteúdo, IDs ou nomes.

## Gotchas

`teams_search` é uma chamada de ferramenta, e o servidor renova a sessão em dois casos: o token de busca com menos de 10 minutos de validade, antes da chamada, e um erro de autenticação da API, depois dela. O helper só busca quando o Doctor informa sessão não expirada e mais de 15 minutos no token (`directApi.minutesRemaining`); caso contrário registra `unverified`. Um erro de autenticação com token ainda válido (sessão revogada) continua disparando a renovação em segundo plano, sem janela, como faria qualquer cliente. Ela atualiza o snapshot da sessão e preserva os dados locais.

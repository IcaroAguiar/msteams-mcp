# Descobrir ferramentas e recursos

Um cliente MCP consulta o catálogo para saber quais operações o servidor oferece e como montar cada chamada.

## Triggers

- `src/index.ts`
- `src/server.ts`
- `src/tools/registry.ts`
- `src/tools/search-tools.ts`
- `package.json`

## Sub-features

- Descobrir ferramentas com `tools/list`.
- Descobrir recursos com `resources/list`.

## How to get to it (user POV)

Em um cliente MCP conectado por stdio, abra o catálogo de ferramentas ou de recursos do servidor.

## Driving it with the MCP client

Após compilar, rode `.agents/skills/verify-msteams-mcp/bin/verify.mjs catalogo`. A prova exige `teams_status`, o parâmetro obrigatório `query` do tipo string em `teams_search`, a ausência de `teams_send_message` em modo somente leitura e as URIs `teams://status`, `teams://me/profile` e `teams://me/favorites`.

## Gotchas

A descoberta funciona sem sessão. O esquema de busca no catálogo prova que o cliente consegue descobrir a ferramenta. A busca autenticada fica fora deste fluxo.

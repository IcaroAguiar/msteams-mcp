# Bloquear envio em modo somente leitura

Em modo somente leitura, o servidor recusa uma chamada direta de envio, mesmo quando o cliente tenta acionar a ferramenta pelo nome.

## Triggers

- `src/server.ts`
- `src/tools/registry.ts`
- `src/tools/message-tools.ts`
- `src/types/errors.ts`

## Sub-features

- Recusar o envio com um código de autorização explícito.
- Persistir uma mensagem enviada no Teams. `verified-unreachable` nesta execução.

## How to get to it (user POV)

O MCP expõe `teams_send_message` no modo de escrita. Em modo somente leitura, o cliente só consegue testar a recusa enviando uma chamada direta pelo protocolo.

## Driving it with the MCP client

Após compilar, rode `.agents/skills/verify-msteams-mcp/bin/verify.mjs envio`. O cliente faz `tools/call` para `teams_send_message` com `{}`. A resposta precisa conter `isError: true`, `success: false` e `errorCode: "ACCESS_DENIED"`. A chamada usa argumentos sem conteúdo obrigatório para que uma falha no bloqueio ainda esbarre na validação de entrada.

## Gotchas

Um envio real exige o modo de escrita. O destino `48:notes` limita a entrega à própria conta, mas a chamada ainda pode renovar automaticamente a sessão em caso de erro de autenticação. A verificação mantém o modo somente leitura e registra a persistência como `verified-unreachable`. A tentativa documentada acima comprova a recusa do servidor.

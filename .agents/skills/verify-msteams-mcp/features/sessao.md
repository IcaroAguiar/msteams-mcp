# Consultar sessão e perfil

O servidor informa quais APIs têm credenciais disponíveis e expõe o perfil da conta lido da sessão local.

## Triggers

- `src/server.ts`
- `src/tools/auth-tools.ts`
- `src/auth/token-extractor.ts`
- `src/auth/session-store.ts`
- `src/auth/session-lock.ts`
- `src/utils/parsers-people.ts`

## Sub-features

- Consultar o status da conta por ferramenta ou recurso.
- Ler o perfil da sessão local por recurso.

## How to get to it (user POV)

No cliente MCP, chame `teams_status` ou abra `teams://status`. Abra `teams://me/profile` para ler o perfil.

## Driving it with the MCP client

Após compilar, rode `.agents/skills/verify-msteams-mcp/bin/verify.mjs sessao`. O Doctor valida a versão e o status. O fluxo confere se as duas entradas concordam sobre a presença da sessão e a disponibilidade da busca. O perfil precisa trazer ID, nome e MRI correspondente ao ID. Sem perfil e sem credenciais válidas, o relatório registra `unverified: login ausente`.

## Gotchas

As chamadas são separadas. Evite executá-las durante renovação ou troca de conta em outro cliente. A leitura do perfil prova o conteúdo da sessão local e pode funcionar mesmo com credenciais expiradas.
